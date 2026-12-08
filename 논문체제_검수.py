import os
import re
import json
import subprocess
import tempfile
from difflib import SequenceMatcher
import pandas as pd
import pdfplumber
import pymupdf
from openpyxl.styles import PatternFill, Font, Alignment

SUPPORTED_EXTENSIONS = (".pdf", ".doc", ".docx", ".hwp", ".hwpx")

# 서두부 OCR 대상 페이지 수 (스캔본에서 본문 시작 위치까지 찾기 위해 넉넉하게 설정)
OCR_FRONT_PAGES = 15
# 스캔본 인준서에서 인주(빨간 도장) 픽셀이 이 개수 이상이면 날인으로 판정 (50 DPI 렌더링 기준)
RED_SEAL_MIN_PIXELS = 30

# 각 구성 항목의 '제목 줄' 패턴 (공백·괄호 제거 후 줄 전체가 일치해야 함)
# 목차에 나열된 항목("참고문헌 ····· 45")은 점선·쪽번호가 붙어 있어 일치하지 않는다.
HEADING_PATTERNS = {
    "국문초록": re.compile(r"^(국문초록|초록)$"),
    "목차": re.compile(r"^(목차|차례)$"),
    "본문_시작": re.compile(r"^(제1장.*|[IⅠ]\.?서론)$"),
    "참고문헌": re.compile(r"^참고문헌$"),
    "영문초록": re.compile(r"^ABSTRACT$", re.IGNORECASE),
}
TOC_LEADER = re.compile(r"[·•…ㆍ]|\.{2,}|\d+$")


def _normalize_line(line):
    return re.sub(r"[\s<>\[\]〈〉「」《》【】]", "", line)


def _is_toc_page(text):
    """점선 리더(····)가 붙은 줄이 3개 이상이면 목차(차례) 페이지로 판단"""
    leader = re.compile(r"[·•…ㆍ]{3,}|\.{4,}")
    return sum(1 for line in text.splitlines() if leader.search(line)) >= 3


def _has_heading(text, key):
    pattern = HEADING_PATTERNS[key]
    for line in text.splitlines():
        norm = _normalize_line(line)
        if not norm or len(norm) > 30 or TOC_LEADER.search(norm):
            continue
        if pattern.match(norm):
            return True
    return False


class ThesisValidator:
    def __init__(self, target_dir="./Sample", output_excel="검수결과_리포트.xlsx"):
        self.target_dir = target_dir
        self.output_excel = output_excel

    def _ocr_page_with_windows(self, file_path, page_index):
        """이미지 기반 PDF 페이지를 렌더링하여 Windows 내장 한국어 OCR로 텍스트 추출"""
        tmp_png = None
        try:
            with pymupdf.open(file_path) as doc:
                pix = doc[page_index].get_pixmap(dpi=200)
                fd, tmp_png = tempfile.mkstemp(suffix=".png")
                os.close(fd)
                pix.save(tmp_png)

            ps_script = f"""
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
Add-Type -AssemblyName System.Runtime.WindowsRuntime
$null = [Windows.Graphics.Imaging.BitmapDecoder, Windows.Graphics.Imaging, ContentType = WindowsRuntime]
$null = [Windows.Media.Ocr.OcrEngine, Windows.Foundation, ContentType = WindowsRuntime]
$null = [Windows.Globalization.Language, Windows.Foundation, ContentType = WindowsRuntime]

function Await($WinRtTask, $ResultType) {{
    $asTask = ([System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object {{
        $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 -and $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation`1'
    }})[0].MakeGenericMethod($ResultType)
    $netTask = $asTask.Invoke($null, @($WinRtTask))
    $netTask.Wait(-1) | Out-Null
    return $netTask.Result
}}

$engine = [Windows.Media.Ocr.OcrEngine]::TryCreateFromLanguage((New-Object Windows.Globalization.Language("ko")))
if ($null -eq $engine) {{ exit 1 }}

$fs = [System.IO.File]::OpenRead("{tmp_png.replace(chr(92), '/')}")
$stream = [System.IO.WindowsRuntimeStreamExtensions]::AsRandomAccessStream($fs)
$decoder = Await ([Windows.Graphics.Imaging.BitmapDecoder]::CreateAsync($stream)) ([Windows.Graphics.Imaging.BitmapDecoder])
$bitmap = Await ($decoder.GetSoftwareBitmapAsync()) ([Windows.Graphics.Imaging.SoftwareBitmap])
$result = Await ($engine.RecognizeAsync($bitmap)) ([Windows.Media.Ocr.OcrResult])
$fs.Dispose()

$items = @()
foreach ($line in $result.Lines) {{
    $minY = ($line.Words | ForEach-Object {{ $_.BoundingRect.Y }} | Measure-Object -Minimum).Minimum
    $minX = ($line.Words | ForEach-Object {{ $_.BoundingRect.X }} | Measure-Object -Minimum).Minimum
    $items += [PSCustomObject]@{{ y = $minY; x = $minX; text = $line.Text }}
}}
$items | ConvertTo-Json -Compress
"""
            proc = subprocess.run(
                ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-Command", ps_script],
                capture_output=True,
                text=True,
                encoding="utf-8",
                timeout=30
            )
            if proc.returncode != 0 or not proc.stdout.strip():
                return ""

            data = json.loads(proc.stdout.strip())
            if isinstance(data, dict):
                data = [data]

            # Y좌표 기준 정렬 후 같은 행(15px 이내)끼리 X좌표 순으로 병합
            data.sort(key=lambda item: (item["y"], item["x"]))
            rows = []
            for item in data:
                if rows and abs(item["y"] - rows[-1][0]["y"]) <= 15:
                    rows[-1].append(item)
                else:
                    rows.append([item])

            lines = []
            for row in rows:
                row.sort(key=lambda item: item["x"])
                lines.append(" ".join(item["text"] for item in row))
            return "\n".join(lines)
        except Exception:
            return ""
        finally:
            if tmp_png and os.path.exists(tmp_png):
                try:
                    os.remove(tmp_png)
                except OSError:
                    pass

    def _convert_to_pdf(self, file_path):
        """MS Word(.doc/.docx) 또는 아래한글(.hwp/.hwpx) 파일을 임시 PDF로 변환"""
        abs_src = os.path.abspath(file_path)
        ext = os.path.splitext(abs_src)[1].lower()
        fd, tmp_pdf = tempfile.mkstemp(suffix=".pdf")
        os.close(fd)
        abs_dst = os.path.abspath(tmp_pdf)

        if ext in (".doc", ".docx"):
            ps_script = f"""
$word = $null
$doc = $null
try {{
    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    $word.DisplayAlerts = 0
    $doc = $word.Documents.Open("{abs_src}", $false, $true)
    $doc.SaveAs2("{abs_dst}", 17)
}} finally {{
    if ($doc -ne $null) {{ try {{ $doc.Close($false) }} catch {{}} }}
    if ($word -ne $null) {{ try {{ $word.Quit() }} catch {{}} }}
}}
"""
        elif ext in (".hwp", ".hwpx"):
            ps_script = f"""
$hwp = $null
try {{
    $hwp = New-Object -ComObject HWPFrame.HwpObject
    try {{ $hwp.XHwpWindows.Item(0).Visible = $true }} catch {{}}
    try {{ $hwp.SetMessageBoxMode(0x00010000) }} catch {{}}
    $hwp.Open("{abs_src}", "", "forceopen:true")
    $hwp.SaveAs("{abs_dst}", "PDF", "")
}} finally {{
    if ($hwp -ne $null) {{ try {{ $hwp.Quit() }} catch {{}} }}
}}
"""
        else:
            raise ValueError(f"지원하지 않는 파일 형식입니다: {ext}")

        try:
            proc = subprocess.run(
                ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-Command", ps_script],
                capture_output=True,
                text=True,
                encoding="utf-8",
                timeout=120
            )
        except subprocess.TimeoutExpired:
            if os.path.exists(abs_dst):
                try:
                    os.remove(abs_dst)
                except OSError:
                    pass
            raise RuntimeError(f"{ext} → PDF 변환 시간 초과: 한컴오피스/워드에서 '접근 허용' 또는 확인 팝업이 떠 있는지 확인해 주세요.")
        if proc.returncode != 0 or not os.path.exists(abs_dst) or os.path.getsize(abs_dst) == 0:
            if os.path.exists(abs_dst):
                try:
                    os.remove(abs_dst)
                except OSError:
                    pass
            raise RuntimeError(f"{ext} → PDF 변환 실패: {proc.stderr.strip() or '변환된 파일이 비어 있습니다.'}")
        return abs_dst

    def _has_red_seal(self, file_path, page_index):
        """스캔본 페이지를 렌더링해 인주(빨간 도장) 색 픽셀이 있는지 확인"""
        try:
            with pymupdf.open(file_path) as doc:
                pix = doc[page_index].get_pixmap(dpi=50, colorspace=pymupdf.csRGB, alpha=False)
            s = pix.samples
            red = 0
            for i in range(0, len(s), 3):
                r, g, b = s[i], s[i + 1], s[i + 2]
                if r > 140 and r - g > 60 and r - b > 60:
                    red += 1
                    if red >= RED_SEAL_MIN_PIXELS:
                        return True
            return False
        except Exception:
            return False

    @staticmethod
    def _check_advisor(injun_text):
        """인준서 양식: '심사위원장-심사위원-심사위원(지도교수)' 순, 지도교수는 마지막란"""
        lines = [re.sub(r"\s", "", l) for l in injun_text.splitlines() if l.strip()]
        member_idx = [i for i, l in enumerate(lines) if "심사위원" in l or "위원장" in l]
        advisor_idx = [i for i, l in enumerate(lines) if "지도교수" in l]
        if not advisor_idx:
            return "반려(지도교수 표기 없음)", "인준서에 지도교수 표기 누락 (마지막 심사위원란에 '지도교수' 표기 필요)"
        if any("위원장" in lines[i] for i in advisor_idx):
            return "반려(위원장 겸임)", "지도교수가 심사위원장란에 표기됨 (지도교수는 심사위원장이 될 수 없음)"
        if member_idx and advisor_idx[-1] < member_idx[-1]:
            return "반려(마지막란 아님)", "지도교수가 인준서 마지막 심사위원란에 위치하지 않음"
        return "정상", None

    @staticmethod
    def _check_injun_identity(injun_text, cover_text):
        """인준서의 학생 성명·인준일을 표지와 대조"""
        reasons = []
        clean = re.sub(r"\s", "", injun_text)
        cover = re.sub(r"\s", "", cover_text)
        if not cover:
            return reasons
        m = re.search(r"이논문을(.+?)의(석사|박사)", clean)
        if m and m.group(1) not in cover:
            reasons.append(f"인준서 성명({m.group(1)})이 표지 성명과 다름")
        injun_date = re.search(r"(\d{4})년(\d{1,2})월", clean)
        cover_date = re.search(r"(\d{4})년(\d{1,2})월", cover)
        # 인준일은 학위수여년월(2월 또는 8월)로 표기해야 함
        if injun_date and int(injun_date.group(2)) not in (2, 8):
            reasons.append(
                f"인준일({injun_date.group(1)}년 {injun_date.group(2)}월)이 학위수여년월(2월/8월)이 아님"
            )
        if injun_date and cover_date and injun_date.groups() != cover_date.groups():
            reasons.append(
                f"인준일({injun_date.group(1)}년 {injun_date.group(2)}월)이 표지 학위수여년월"
                f"({cover_date.group(1)}년 {cover_date.group(2)}월)과 다름"
            )
        return reasons

    def check_thesis(self, file_path):
        filename = os.path.basename(file_path)
        result = {
            "파일명": filename,
            "대학원구분": "특수대학원",
            "검수결과": "통과",
            "구성순서_오류": "정상",
            "인준서_지도교수위치": "정상",
            "인준서_서명날인": "정상",
            "인준서_성명일자": "정상",
            "페이지번호_오류": "정상",
            "상세_반려사유": [],
            "학생_안내문구": ""
        }

        converted_pdf = None
        try:
            ext = os.path.splitext(file_path)[1].lower()
            target_pdf = file_path
            if ext in (".doc", ".docx", ".hwp", ".hwpx"):
                converted_pdf = self._convert_to_pdf(file_path)
                target_pdf = converted_pdf

            with pdfplumber.open(target_pdf) as pdf:
                total_pages = len(pdf.pages)
                pages_text = []
                pages_footer = []
                scanned_pages = set()  # 텍스트 없이 이미지로만 된 페이지 번호

                for idx, page in enumerate(pdf.pages):
                    text = page.extract_text() or ""
                    if len(text.strip()) < 20 and len(page.images) > 0:
                        scanned_pages.add(idx + 1)
                        # 서두부 스캔 페이지(인준서 스캔본 등)는 OCR 수행
                        if idx < OCR_FRONT_PAGES:
                            ocr_text = self._ocr_page_with_windows(target_pdf, idx)
                            if ocr_text:
                                text = ocr_text
                    pages_text.append((idx + 1, text))
                    
                    # 하단 10% 영역의 페이지 번호 텍스트 추출
                    h = page.height
                    w = page.width
                    footer_crop = page.crop((0, h * 0.90, w, h))
                    footer_text = footer_crop.extract_text() or ""
                    footer_num = re.sub(r'[^a-zA-Z0-9]', '', footer_text.strip())
                    pages_footer.append((idx + 1, footer_num.lower()))

                # 0. 논문 표지(서두부) 기준 대학원 구분 자동 판별
                cover_text = "".join(t for _, t in pages_text[:3]).replace(" ", "").replace("\n", "")
                if "일반대학원" in cover_text or "경영전문대학원" in cover_text:
                    result["대학원구분"] = "일반(전문)대학원"
                else:
                    result["대학원구분"] = "특수대학원"

                # 1. 필수 구성 항목 위치 식별
                sections = {
                    "인준서": None,
                    "국문초록": None,
                    "목차": None,
                    "본문_시작": None,
                    "참고문헌": None,
                    "영문초록": None
                }

                def find_sections(page_items):
                    for p_num, text in page_items:
                        clean_t = text.replace(" ", "")
                        if not sections["인준서"] and ("인준" in clean_t and ("심사위원" in clean_t or "위원장" in clean_t or "지도교수" in clean_t or "논문으로인준" in clean_t)):
                            sections["인준서"] = p_num
                            continue
                        # 제목 줄 기준으로 판별 (목차 페이지에 나열된 항목명은 제외)
                        toc_page = _is_toc_page(text)
                        for key in HEADING_PATTERNS:
                            if toc_page and key != "목차":
                                continue
                            if not sections[key] and _has_heading(text, key):
                                sections[key] = p_num

                find_sections(pages_text)

                # 스캔본: 참고문헌·영문초록이 서두부 OCR 범위 밖에 있으면 뒤쪽 스캔 페이지부터 OCR로 탐색
                late_keys = ["참고문헌", "영문초록"]
                if any(sections[k] is None for k in late_keys):
                    back_pages = sorted((p for p in scanned_pages if p > OCR_FRONT_PAGES), reverse=True)
                    for p_num in back_pages[:40]:  # 처리 시간 제한: 뒤쪽 최대 40페이지
                        ocr_text = self._ocr_page_with_windows(target_pdf, p_num - 1)
                        for key in late_keys:
                            if sections[key] is None and ocr_text and _has_heading(ocr_text, key):
                                sections[key] = p_num
                        if all(sections[k] is not None for k in late_keys):
                            break

                # 2. 순서 유효성 검증
                # 기대 순서: 인준서 < 국문초록 < 목차 < 본문 < 참고문헌 < 영문초록
                order_keys = ["인준서", "국문초록", "목차", "본문_시작", "참고문헌", "영문초록"]
                prev_page = 0
                for k in order_keys:
                    p = sections.get(k)
                    if p is None:
                        result["구성순서_오류"] = "항목누락"
                        result["상세_반려사유"].append(f"필수 구성 항목인 [{k}] 미검출")
                    elif p < prev_page:
                        result["구성순서_오류"] = "순서역전"
                        result["상세_반려사유"].append(f"구성 순서 오류: [{k}]({p}p)가 이전 항목보다 앞섬")
                    else:
                        prev_page = p

                # 3. 인준서 지도교수 배치 및 서명/날인 여부 확인
                if sections["인준서"]:
                    injun_p = sections["인준서"]
                    injun_text = pages_text[injun_p - 1][1]

                    advisor_status, advisor_reason = self._check_advisor(injun_text)
                    result["인준서_지도교수위치"] = advisor_status
                    if advisor_reason:
                        result["상세_반려사유"].append(advisor_reason)

                    cover_text = "\n".join(t for p, t in pages_text[:injun_p - 1])
                    identity_reasons = self._check_injun_identity(injun_text, cover_text)
                    if identity_reasons:
                        result["인준서_성명일자"] = "반려(표지와 불일치)"
                        result["상세_반려사유"].extend(identity_reasons)

                    injun_page = pdf.pages[injun_p - 1]
                    if injun_p in scanned_pages:
                        # 스캔본은 페이지 전체가 이미지이므로 이미지 유무가 아니라 인주(빨간 도장) 색으로 판정
                        has_seal_or_sig = self._has_red_seal(target_pdf, injun_p - 1)
                    else:
                        has_seal_or_sig = (
                            len(injun_page.images) > 0
                            or len(injun_page.curves) > 5
                            or len(injun_page.annots or []) > 0
                        )
                    if not has_seal_or_sig:
                        result["인준서_서명날인"] = "반려(서명누락)"
                        result["상세_반려사유"].append("인준서 서명 또는 날인 누락 (심사위원 서명/도장 미확인)")

                # 4. 페이지 번호 체계 검증
                # 초록~목차 구간: 로마자 소문자 검사
                start_p = sections["국문초록"] or 3
                end_p = sections["본문_시작"] or (start_p + 2)
                for p_num, f_num in pages_footer[start_p - 1: end_p - 1]:
                    if f_num and not re.match(r'^[ivxlcdm]+$', f_num):
                        if re.match(r'^\d+$', f_num):
                            result["페이지번호_오류"] = "로마자누락"
                            result["상세_반려사유"].append(f"{p_num}페이지 서두부에 아라비아 숫자 사용 (로마자 표기 필요)")
                            break

        except Exception as e:
            result["검수결과"] = "검사오류"
            result["상세_반려사유"].append(f"파일 판독 에러: {str(e)}")
        finally:
            if converted_pdf and os.path.exists(converted_pdf):
                try:
                    os.remove(converted_pdf)
                except OSError:
                    pass

        # 최종 판정 및 안내문구 합성
        if result["상세_반려사유"]:
            result["검수결과"] = "반려"
            reasons = "\n".join([f"- {r}" for r in result["상세_반려사유"]])
            result["학생_안내문구"] = f"[학위논문 체제 보완 요청]\n제출하신 논문에서 아래 규정 위반 항목이 발견되어 반려 처리됩니다.\n{reasons}\n체제 지침을 확인 후 재제출 바랍니다."
        else:
            result["학생_안내문구"] = "모든 필수 체제 규격 통과"

        result["상세_반려사유"] = " | ".join(result["상세_반려사유"])
        return result

    def run_batch_and_export(self):
        records = []
        if not os.path.exists(self.target_dir):
            print(f"디렉토리를 찾을 수 없습니다: {self.target_dir}")
            return

        files = [f for f in os.listdir(self.target_dir) if f.lower().endswith(SUPPORTED_EXTENSIONS)]
        print(f"총 {len(files)}개의 논문 파일 검수를 시작합니다...")

        for f in files:
            full_path = os.path.join(self.target_dir, f)
            res = self.check_thesis(full_path)
            records.append(res)

        self.export_excel(records)

    def export_excel(self, records):
        """검수 결과 목록을 엑셀로 저장하고 서식 적용 (재검수 없이 저장만 수행)"""
        df = pd.DataFrame(records)
        df.to_excel(self.output_excel, index=False)

        # 엑셀 서식 적용 (반려 셀 붉은색 하이라이트)
        from openpyxl import load_workbook
        wb = load_workbook(self.output_excel)
        ws = wb.active

        red_fill = PatternFill(start_color="FFCCCC", end_color="FFCCCC", fill_type="solid")
        green_fill = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")

        headers = {cell.value: cell.column_letter for cell in ws[1] if cell.value}
        result_col = headers.get("검수결과", "C")
        guide_col = headers.get("학생_안내문구", "H")

        for row in range(2, len(records) + 2):
            cell = ws[f"{result_col}{row}"]  # 검수결과 컬럼
            if cell.value == "반려":
                cell.fill = red_fill
            elif cell.value == "통과":
                cell.fill = green_fill
            ws[f"{guide_col}{row}"].alignment = Alignment(wrap_text=True)

        wb.save(self.output_excel)
        print(f"검수 완료! 결과 파일 저장: {self.output_excel}")

if __name__ == "__main__":
    validator = ThesisValidator(target_dir="./Sample")
    validator.run_batch_and_export()
