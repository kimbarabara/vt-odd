import openpyxl
import openpyxl.styles as styles
import random
import sys
import os
from pathlib import Path


# ── 데이터 추출 ──────────────────────────────────────────────

def get_matched_sheets(wb, days):
    """입력된 day 번호와 일치하는 시트 이름 찾기"""
    available = wb.sheetnames
    matched, missing = [], []
    for d in days:
        if str(d) in available:
            matched.append(str(d))
        else:
            missing.append(str(d))
    return matched, missing


def extract_words(wb, sheet_names):
    """B열(영단어), C열(뜻) 추출 — 1행 헤더 스킵"""
    words = []
    for name in sheet_names:
        ws = wb[name]
        for row in ws.iter_rows(min_row=2, values_only=True):
            eng = row[1] if len(row) > 1 else None  # B열
            kor = row[2] if len(row) > 2 else None  # C열
            if eng and kor:
                words.append((str(eng).strip(), str(kor).strip()))
    return words


def deduplicate(words):
    """영단어 기준 중복 제거 (먼저 등장한 것 유지)"""
    seen, result = set(), []
    for eng, kor in words:
        key = eng.lower()
        if key not in seen:
            seen.add(key)
            result.append((eng, kor))
    return result


# ── 파일명 생성 ──────────────────────────────────────────────

def build_filename(file_infos):
    """VT_파일A(Day1,2)_파일B(Day1,2).xlsx"""
    parts = []
    for path, days in file_infos:
        stem = Path(path).stem
        day_str = ",".join(str(d) for d in days)
        parts.append(f"{stem}(Day{day_str})")
    return "VT_" + "_".join(parts) + ".xlsx"


# ── 엑셀 출력 ────────────────────────────────────────────────

def write_output(words, output_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "테스트"

    # 열 너비
    ws.column_dimensions["A"].width = 8
    ws.column_dimensions["B"].width = 22
    ws.column_dimensions["C"].width = 30

    # 스타일 정의
    header_font   = styles.Font(bold=True, size=11)
    divider_font  = styles.Font(bold=True, size=10, color="FFFFFF")
    divider_fill  = styles.PatternFill("solid", fgColor="4472C4")
    center_align  = styles.Alignment(horizontal="center", vertical="center")

    def add_header():
        ws.append(["번호", "영단어", "뜻"])
        for cell in ws[ws.max_row]:
            cell.font = header_font
            cell.alignment = center_align

    def add_divider(label):
        ws.append(["", label, ""])
        row = ws.max_row
        ws.merge_cells(f"A{row}:C{row}")
        cell = ws.cell(row=row, column=1)
        cell.value = label
        cell.font = divider_font
        cell.fill = divider_fill
        cell.alignment = center_align

    add_header()

    sections = [
        ("── 1차 테스트 ──", words[:20],  1),
        ("── 2차 테스트 ──", words[20:], 21),
    ]

    for label, chunk, start in sections:
        add_divider(label)
        for i, (eng, kor) in enumerate(chunk, start):
            ws.append([i, eng, kor])
            row = ws.max_row
            ws.cell(row=row, column=1).alignment = center_align

    wb.save(output_path)


# ── 메인 ─────────────────────────────────────────────────────

def main():
    print("=" * 40)
    print("   VT-ODD  단어 시험지 생성기")
    print("=" * 40)
    print()

    file_infos = []

    for i in range(1, 3):
        prompt = f"파일 {i} 경로 (없으면 엔터): "
        path = input(prompt).strip().strip('"').strip("'")
        if not path:
            break

        if not os.path.exists(path):
            print(f"  ✗ 파일 없음: {path}")
            sys.exit(1)

        days_raw = input(f"파일 {i}  Day 번호 (쉼표 구분, 예: 1,2,3): ").strip()
        days = [d.strip() for d in days_raw.split(",") if d.strip()]
        if not days:
            print("  ✗ Day 번호를 입력해주세요.")
            sys.exit(1)

        file_infos.append((path, days))
        print()

    if not file_infos:
        print("파일을 최소 1개 입력해주세요.")
        sys.exit(1)

    # ── 추출
    all_words = []
    for path, days in file_infos:
        wb = openpyxl.load_workbook(path, data_only=True)
        matched, missing = get_matched_sheets(wb, days)

        if missing:
            print(f"  ⚠  {Path(path).name}: Day {', '.join(missing)} 시트 없음 — 건너뜁니다.")
        if not matched:
            print(f"  ✗ {Path(path).name}: 유효한 시트가 없습니다.")
            continue

        words = extract_words(wb, matched)
        print(f"  ✓ {Path(path).name}  Day {', '.join(matched)} → {len(words)}개 추출")
        all_words.extend(words)

    if not all_words:
        print("\n추출된 단어가 없습니다. 종료합니다.")
        sys.exit(1)

    # ── 중복 제거
    unique = deduplicate(all_words)
    print(f"\n중복 제거 후: {len(unique)}개")

    # ── 랜덤 샘플
    if len(unique) < 40:
        print(f"  ⚠  단어가 40개 미만({len(unique)}개)입니다. 있는 만큼 출력합니다.")
        sampled = unique[:]
    else:
        sampled = random.sample(unique, 40)

    random.shuffle(sampled)

    # ── 저장
    output_name = build_filename(file_infos)
    output_dir  = os.path.dirname(os.path.abspath(file_infos[0][0]))
    output_path = os.path.join(output_dir, output_name)

    write_output(sampled, output_path)
    print(f"\n✓ 저장 완료: {output_path}")


if __name__ == "__main__":
    main()
