"""
ARM 센서 로그(.log) -> Excel 변환 스크립트

사용법 (둘 다 지원):
  1) 드래그 앤 드롭
     로그 파일(들) 또는 폴더를 run.bat 위로 끌어다 놓으면 자동 실행됨.

  2) 더블클릭 (인자 없이 실행)
     이 스크립트(또는 run.bat)가 있는 폴더 + 'logs' 하위 폴더에서
     .log 파일을 자동으로 찾아서 전부 처리함.

  3) 명령줄에서 직접 지정
     python log_to_excel.py <log_file1.log> [<log_file2.log> ...]
     python log_to_excel.py <folder_path>

동작:
  - 로그 파일을 1개만 넣으면 결과 엑셀에 시트 1개(시료1)만 생성됨.
  - 로그 파일을 여러 개 한번에 넣으면(또는 폴더를 넘기면) 결과 엑셀 하나에
    시료1, 시료2, 시료3 ... 순서로 시트가 한번에 다 쌓임.
  - 파일 순서는 파일명 기준 자연어 정렬을 따름 (2 -> 10 순서가 되도록 처리).
    캡처 시각이 파일명에 들어있는 로그(COM8_2026-06-30_15-30-24_ARM.log 등)는
    자동으로 시간순 정렬됨.
  - 결과 엑셀 파일명은 첫 번째 로그 파일명과 동일하게 자동 생성됨
    (예: COM8_2026-06-30_15-30-24_ARM.log -> COM8_2026-06-30_15-30-24_ARM.xlsx).
    같은 이름의 결과 파일이 이미 있으면 기존 파일을 덮어쓰지 않고 _2, _3 ... 을 붙여 새로 저장됨.
  - 결과 파일은 실행 위치(또는 스크립트 폴더)의 'output' 하위 폴더에 저장됨.
  - 시트 이름은 "시료1", "시료2" ... 형식.
  - 첫 번째 시트로 "요약" 시트가 자동 생성됨: Ch0~Ch15 각각의 raw/bse/diff에 대해
    전체 시료 평균, 최대값(평균 대비 +%), 최소값(평균 대비 -%)을 보여줌.
    모두 수식(AVERAGE/MAX/MIN)으로 연결되어 있어 시료 시트 데이터가 바뀌면 자동 재계산됨.

옵션:
  --prefix TEXT   시트 이름 접두어 (기본값: "시료")
  --start N       시작 번호 (기본값: 1)
"""

import re
import sys
import os
import glob

# Windows 콘솔 코드페이지(CP949 등)에서도 한글 출력이 깨지지 않도록 강제 설정
if sys.platform == "win32":
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
        sys.stderr.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.utils import get_column_letter

NUM_CHANNELS = 16
COLS_PER_CH = ["raw", "bse", "diff"]

LINE_RE = re.compile(r"CH\[(\d+)\]\s*:\s*raw\[(-?\d+)\],\s*base\[(-?\d+)\],\s*diff\[(-?\d+)\]")


def app_dir():
    """exe로 빌드되었을 때도 실행 파일이 있는 실제 폴더를 반환"""
    if getattr(sys, "frozen", False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))


def natural_key(path):
    name = os.path.basename(path)
    return [int(t) if t.isdigit() else t.lower() for t in re.split(r"(\d+)", name)]


def collect_log_files(args):
    files = []
    for a in args:
        if os.path.isdir(a):
            files.extend(glob.glob(os.path.join(a, "*.log")))
            files.extend(glob.glob(os.path.join(a, "**", "*.log"), recursive=True))
        elif os.path.isfile(a):
            files.append(a)
        else:
            matched = glob.glob(a)
            if matched:
                files.extend(matched)
            else:
                print(f"경고: 찾을 수 없는 경로라 건너뜀 -> {a}")
    files = sorted(set(files), key=natural_key)
    return files


def auto_discover_log_files():
    """인자가 없을 때: 실행 폴더와 ./logs 폴더에서 .log 파일 자동 탐색"""
    base = app_dir()
    candidates = []
    candidates.extend(glob.glob(os.path.join(base, "*.log")))
    logs_dir = os.path.join(base, "logs")
    if os.path.isdir(logs_dir):
        candidates.extend(glob.glob(os.path.join(logs_dir, "*.log")))
    return sorted(set(candidates), key=natural_key)


VALID_MIN = -100000   # 정상 센서값 하한 (32bit 오버플로우 -2147483648 과 명확히 구분)
VALID_MAX =  100000   # 정상 센서값 상한


def parse_log_file(path):
    frames = []
    current = {}
    skipped = 0

    def flush_current():
        nonlocal current, skipped
        if current:
            # 한 채널이라도 이상값이 있으면 frame 전체를 버림
            has_outlier = any(
                not (VALID_MIN <= v <= VALID_MAX)
                for (r, b, d) in current.values()
                for v in (r, b, d)
            )
            if has_outlier:
                skipped += 1
            else:
                frame = [current.get(ch) for ch in range(NUM_CHANNELS)]
                frames.append(frame)
            current = {}

    with open(path, "r", encoding="utf-8", errors="replace") as f:
        for line in f:
            m = LINE_RE.search(line)
            if m:
                ch = int(m.group(1))
                raw = int(m.group(2))
                base = int(m.group(3))
                diff = int(m.group(4))
                if ch in current:
                    flush_current()
                current[ch] = (raw, base, diff)
                if ch == NUM_CHANNELS - 1:
                    flush_current()
            elif "====" in line:
                flush_current()
    flush_current()
    if skipped:
        print(f"    ※ 이상값 감지로 {skipped}개 frame 제외됨")
    return frames


def sanitize_sheet_name(name):
    invalid = set('[]:*?/\\')
    cleaned = "".join(c for c in str(name) if c not in invalid)
    cleaned = cleaned.strip()
    if not cleaned:
        cleaned = "Sheet"
    return cleaned[:31]


def unique_sheet_name(wb, base_name):
    if base_name not in wb.sheetnames:
        return base_name
    i = 2
    while f"{base_name}_{i}" in wb.sheetnames:
        i += 1
    return f"{base_name}_{i}"


def build_header(ws):
    thin = Side(style="thin", color="000000")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    ch_fill = PatternFill("solid", fgColor="D9E1F2")
    sub_fill = PatternFill("solid", fgColor="F2F2F2")
    bold = Font(bold=True)
    center = Alignment(horizontal="center", vertical="center")

    ws.cell(row=1, column=1, value="").border = border
    ws.cell(row=2, column=1, value="frame").font = bold
    ws.cell(row=2, column=1).alignment = center
    ws.cell(row=2, column=1).border = border

    col = 2
    for ch in range(NUM_CHANNELS):
        start_col = col
        end_col = col + len(COLS_PER_CH) - 1
        ws.merge_cells(start_row=1, start_column=start_col, end_row=1, end_column=end_col)
        cell = ws.cell(row=1, column=start_col, value=f"Ch{ch}")
        cell.font = bold
        cell.alignment = center
        cell.fill = ch_fill
        for c in range(start_col, end_col + 1):
            ws.cell(row=1, column=c).border = border
            ws.cell(row=1, column=c).fill = ch_fill

        for i, label in enumerate(COLS_PER_CH):
            cell = ws.cell(row=2, column=start_col + i, value=label)
            cell.font = bold
            cell.alignment = center
            cell.fill = sub_fill
            cell.border = border

        col = end_col + 1

    ws.freeze_panes = "B3"


def write_frames(ws, frames):
    thin = Side(style="thin", color="000000")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center")

    for f_idx, frame in enumerate(frames, start=1):
        row = f_idx + 2
        c = ws.cell(row=row, column=1, value=f"frame{f_idx}")
        c.border = border
        c.alignment = center

        col = 2
        for ch in range(NUM_CHANNELS):
            data = frame[ch]
            if data is not None:
                raw, base, diff = data
            else:
                raw, base, diff = None, None, None
            for val in (raw, base, diff):
                cell = ws.cell(row=row, column=col, value=val)
                cell.border = border
                cell.alignment = center
                col += 1


def unique_file_path(path):
    """동일한 이름의 파일이 이미 있으면 _2, _3 ... 을 붙여 새 경로를 반환 (기존 파일 보호)"""
    if not os.path.exists(path):
        return path
    base, ext = os.path.splitext(path)
    i = 2
    while True:
        candidate = f"{base}_{i}{ext}"
        if not os.path.exists(candidate):
            return candidate
        i += 1


def col_letter_for_channel(ch, sub_idx):
    """시료 시트에서 Ch{ch}의 sub_idx(0=raw,1=bse,2=diff) 열 문자를 반환"""
    col_num = 2 + ch * len(COLS_PER_CH) + sub_idx
    return get_column_letter(col_num)


def build_summary_sheet(wb, sheet_names):
    """
    첫 시트로 삽입되는 요약 표.
    Ch0~Ch15 각각에 대해 raw/bse/diff 의 (전체시료평균, 최대값, 최대값차이%, 최소값, 최소값차이%)
    -> 16행 x (1 + 3*5)열 = 16행 x 16열 표.
    각 시료 시트의 채널별 평균은 AVERAGE 수식으로 계산하고,
    요약 시트의 값들도 모두 수식으로 연결해 데이터가 바뀌면 자동 갱신되도록 함.
    """
    ws = wb.create_sheet(title="요약", index=0)

    thin = Side(style="thin", color="000000")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    bold = Font(bold=True)
    title_font = Font(bold=True, size=14)
    center = Alignment(horizontal="center", vertical="center")
    header_fill = PatternFill("solid", fgColor="D9E1F2")
    sub_fill = PatternFill("solid", fgColor="F2F2F2")
    max_fill = PatternFill("solid", fgColor="FFE5E5")
    min_fill = PatternFill("solid", fgColor="E5F0FF")

    ws.cell(row=1, column=1, value="시료별 채널 편차 요약").font = title_font
    ws.cell(row=2, column=1, value=f"총 시료 수: {len(sheet_names)}개  (각 값은 시료 시트의 frame 평균을 기준으로 계산됨)").font = Font(italic=True, size=9)

    header_row = 4
    sub_row = 5
    data_start_row = 6

    # 헤더: A열 = Ch, 그 뒤로 raw/bse/diff 각각 5열(전체평균, 최대값, 최대값차이%, 최소값, 최소값차이%)
    ws.cell(row=header_row, column=1, value="Channel").font = bold
    ws.cell(row=header_row, column=1).alignment = center
    ws.cell(row=header_row, column=1).border = border
    ws.merge_cells(start_row=header_row, start_column=1, end_row=sub_row, end_column=1)

    metric_labels = ["전체평균", "최대값", "최대차이%", "최소값", "최소차이%"]
    col = 2
    for metric in COLS_PER_CH:
        start_col = col
        end_col = col + len(metric_labels) - 1
        ws.merge_cells(start_row=header_row, start_column=start_col, end_row=header_row, end_column=end_col)
        cell = ws.cell(row=header_row, column=start_col, value=metric)
        cell.font = bold
        cell.alignment = center
        cell.fill = header_fill
        for c in range(start_col, end_col + 1):
            ws.cell(row=header_row, column=c).border = border
            ws.cell(row=header_row, column=c).fill = header_fill

        for i, label in enumerate(metric_labels):
            cell = ws.cell(row=sub_row, column=start_col + i, value=label)
            cell.font = bold
            cell.alignment = center
            cell.border = border
            if label == "최대값" or label == "최대차이%":
                cell.fill = max_fill
            elif label == "최소값" or label == "최소차이%":
                cell.fill = min_fill
            else:
                cell.fill = sub_fill
        col = end_col + 1

    # 시료 시트별 채널 평균을 임시로 보관할 영역 (요약 시트 오른쪽 멀리, 화면 밖)
    # AGGREGATE 영역: 각 시료의 채널별 raw/bse/diff 평균값을 수식으로 끌어와 임시 배치 후
    # 그 범위에 대해 AVERAGE/MAX/MIN을 계산함.
    helper_start_col = 2 + len(COLS_PER_CH) * len(metric_labels) + 2  # 본문 표 오른쪽으로 여백 두고 시작
    helper_header_row = header_row

    ws.cell(row=helper_header_row, column=helper_start_col,
            value="(아래는 계산용 보조 영역입니다. 지우지 마세요)").font = Font(italic=True, size=8, color="808080")

    # 보조 영역 레이아웃: 행 = 채널(16) x 항목(3) = 48행, 열 = 시료 개수
    helper_row_start = helper_header_row + 1
    for ch in range(NUM_CHANNELS):
        for m_idx, metric in enumerate(COLS_PER_CH):
            r = helper_row_start + ch * len(COLS_PER_CH) + m_idx
            ws.cell(row=r, column=helper_start_col - 1, value=f"Ch{ch}-{metric}").font = Font(size=8, color="808080")
            for s_idx, sheet_name in enumerate(sheet_names):
                c = helper_start_col + s_idx
                col_letter = col_letter_for_channel(ch, m_idx)
                formula = f"=AVERAGE('{sheet_name}'!{col_letter}3:{col_letter}1048576)"
                cell = ws.cell(row=r, column=c, value=formula)
                cell.font = Font(size=8, color="808080")

    # 본문 표: 각 채널/항목에 대해 helper 범위를 참조하여 전체평균/최대/최소/편차% 계산
    last_sample_col_letter = get_column_letter(helper_start_col + len(sheet_names) - 1)
    first_sample_col_letter = get_column_letter(helper_start_col)

    for ch in range(NUM_CHANNELS):
        row = data_start_row + ch
        ws.cell(row=row, column=1, value=f"Ch{ch}").font = bold
        ws.cell(row=row, column=1).alignment = center
        ws.cell(row=row, column=1).border = border

        col = 2
        for m_idx, metric in enumerate(COLS_PER_CH):
            helper_row = helper_row_start + ch * len(COLS_PER_CH) + m_idx
            rng = f"${first_sample_col_letter}${helper_row}:${last_sample_col_letter}${helper_row}"

            avg_col = col
            max_col_ = col + 1
            maxpct_col = col + 2
            min_col_ = col + 3
            minpct_col = col + 4

            avg_cell = ws.cell(row=row, column=avg_col, value=f"=AVERAGE({rng})")
            max_cell = ws.cell(row=row, column=max_col_, value=f"=MAX({rng})")
            avg_ref = f"{get_column_letter(avg_col)}{row}"
            max_ref = f"{get_column_letter(max_col_)}{row}"
            min_ref = f"{get_column_letter(min_col_)}{row}"
            maxpct_cell = ws.cell(row=row, column=maxpct_col,
                                   value=f"=IF({avg_ref}=0,0,({max_ref}-{avg_ref})/{avg_ref})")
            min_cell = ws.cell(row=row, column=min_col_, value=f"=MIN({rng})")
            minpct_cell = ws.cell(row=row, column=minpct_col,
                                   value=f"=IF({avg_ref}=0,0,({min_ref}-{avg_ref})/{avg_ref})")

            for cell in (avg_cell, max_cell, min_cell):
                cell.number_format = "0.00"
                cell.alignment = center
                cell.border = border
            for cell in (maxpct_cell, minpct_cell):
                cell.number_format = "+0.00%;-0.00%;0.00%"
                cell.alignment = center
                cell.border = border
            max_cell.fill = max_fill
            maxpct_cell.fill = max_fill
            min_cell.fill = min_fill
            minpct_cell.fill = min_fill

            col += len(metric_labels)

    for col_idx in range(1, 2 + len(COLS_PER_CH) * len(metric_labels)):
        ws.column_dimensions[get_column_letter(col_idx)].width = 11
    ws.column_dimensions["A"].width = 9
    ws.freeze_panes = "B6"
    ws.sheet_view.showGridLines = False


def autosize_columns(ws, max_col):
    for col_idx in range(1, max_col + 1):
        letter = get_column_letter(col_idx)
        ws.column_dimensions[letter].width = 9
    ws.column_dimensions["A"].width = 10


def main():
    args = sys.argv[1:]
    prefix = "시료"
    start_num = 1

    clean_args = []
    i = 0
    while i < len(args):
        if args[i] == "--prefix" and i + 1 < len(args):
            prefix = args[i + 1]
            i += 2
        elif args[i] == "--start" and i + 1 < len(args):
            start_num = int(args[i + 1])
            i += 2
        else:
            clean_args.append(args[i])
            i += 1

    if clean_args:
        log_files = collect_log_files(clean_args)
    else:
        print("인자가 없어 같은 폴더(및 logs 하위 폴더)에서 .log 파일을 자동으로 찾습니다...")
        log_files = auto_discover_log_files()

    if not log_files:
        print("처리할 .log 파일을 찾지 못했습니다.")
        print("사용법: log 파일(들) 또는 폴더를 run.bat 위로 드래그 앤 드롭하세요.")
        input("엔터를 누르면 종료합니다...")
        sys.exit(1)

    out_dir = os.path.join(app_dir(), "output")
    os.makedirs(out_dir, exist_ok=True)
    first_name = os.path.splitext(os.path.basename(log_files[0]))[0]
    output_path = os.path.join(out_dir, f"{first_name}.xlsx")
    output_path = unique_file_path(output_path)

    wb = Workbook()
    wb.remove(wb.active)

    print(f"총 {len(log_files)}개 로그 파일을 처리합니다. 시작 번호: {start_num}")

    n = start_num
    success_count = 0
    created_sheet_names = []
    for path in log_files:
        frames = parse_log_file(path)
        if not frames:
            print(f"  [건너뜀] 데이터 없음: {os.path.basename(path)}")
            continue

        base_name = sanitize_sheet_name(f"{prefix}{n}")
        sheet_name = unique_sheet_name(wb, base_name)
        ws = wb.create_sheet(title=sheet_name)
        build_header(ws)
        write_frames(ws, frames)
        autosize_columns(ws, max_col=1 + NUM_CHANNELS * len(COLS_PER_CH))

        print(f"  [{sheet_name}] {len(frames)} frame <- {os.path.basename(path)}")
        created_sheet_names.append(sheet_name)
        n += 1
        success_count += 1

    if success_count == 0:
        print("처리된 데이터가 없어 파일을 생성하지 않았습니다.")
        input("엔터를 누르면 종료합니다...")
        sys.exit(1)

    build_summary_sheet(wb, created_sheet_names)
    wb.active = 0

    wb.save(output_path)
    print(f"완료: 시트 {success_count}개 생성 -> {output_path}")
    input("엔터를 누르면 종료합니다...")


if __name__ == "__main__":
    main()
