"""
folder_report.py
폴더별 파일 현황(HWP, PDF, XLSX, 기타)을 분석해서 엑셀 리포트로 저장합니다.

사용법:
  python folder_report.py <폴더경로>
  python folder_report.py                # 실행 후 경로 입력
"""

import sys
import os
from pathlib import Path
from collections import defaultdict
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side


def classify_file(suffix: str) -> str:
    s = suffix.lower()
    if s in [".hwp", ".hwpx"]:
        return "HWP"
    elif s == ".pdf":
        return "PDF"
    elif s in [".xlsx", ".xls", ".xlsm", ".xlsb"]:
        return "XLSX"
    elif s in [".docx", ".doc"]:
        return "DOCX"
    elif s in [".pptx", ".ppt"]:
        return "PPTX"
    else:
        return "기타"


def scan_folder(root: Path) -> list:
    results = []
    root_depth = len(root.parts)

    # 최상위 폴더 자체도 포함
    all_dirs = [root] + sorted([d for d in root.rglob("*") if d.is_dir()])

    for folder in all_dirs:
        counts = defaultdict(int)
        size_bytes = 0

        # 해당 폴더의 직접 자식 파일만 (하위 폴더 제외)
        for f in folder.iterdir():
            if f.is_file():
                cat = classify_file(f.suffix)
                counts[cat] += 1
                try:
                    size_bytes += f.stat().st_size
                except Exception:
                    pass

        total = sum(counts.values())
        if total == 0:
            continue  # 파일 없는 폴더 제외

        depth = len(folder.parts) - root_depth
        try:
            rel = str(folder.relative_to(root))
        except Exception:
            rel = str(folder)

        results.append({
            "depth": depth,
            "rel_path": rel if rel != "." else "(최상위)",
            "folder_name": folder.name if depth > 0 else str(root),
            "HWP": counts["HWP"],
            "PDF": counts["PDF"],
            "XLSX": counts["XLSX"],
            "DOCX": counts["DOCX"],
            "PPTX": counts["PPTX"],
            "기타": counts["기타"],
            "합계": total,
            "용량(MB)": round(size_bytes / 1024 / 1024, 2),
        })

    return results


def make_excel(results: list, output_path: Path, root: Path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "파일 현황"

    # 색상 정의
    header_fill = PatternFill("solid", start_color="1F4E79")
    total_fill = PatternFill("solid", start_color="BDD7EE")
    depth0_fill = PatternFill("solid", start_color="D6E4F0")
    depth1_fill = PatternFill("solid", start_color="EBF5FB")
    hwp_fill = PatternFill("solid", start_color="FCE4D6")   # HWP 강조
    zero_font = Font(color="BBBBBB")

    thin = Side(style="thin", color="CCCCCC")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    # 헤더
    headers = ["폴더 경로", "HWP", "PDF", "XLSX", "DOCX", "PPTX", "기타", "합계", "용량(MB)"]
    col_keys = ["rel_path", "HWP", "PDF", "XLSX", "DOCX", "PPTX", "기타", "합계", "용량(MB)"]

    for col_idx, h in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col_idx, value=h)
        cell.font = Font(bold=True, color="FFFFFF", name="Arial")
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border

    ws.row_dimensions[1].height = 22

    # 합계용
    totals = defaultdict(int)
    total_size = 0.0

    # 데이터 행
    for row_idx, row in enumerate(results, 2):
        depth = row["depth"]

        for col_idx, key in enumerate(col_keys, 1):
            val = row[key]
            cell = ws.cell(row=row_idx, column=col_idx, value=val)
            cell.font = Font(name="Arial", size=10)
            cell.border = border
            cell.alignment = Alignment(vertical="center")

            # 폴더 경로 들여쓰기
            if key == "rel_path":
                indent = "  " * depth
                cell.value = indent + str(val)
                cell.alignment = Alignment(vertical="center", wrap_text=False)
                if depth == 0:
                    cell.font = Font(name="Arial", size=10, bold=True)
                    cell.fill = depth0_fill
                elif depth == 1:
                    cell.fill = depth1_fill
            else:
                # 숫자 0은 회색
                if isinstance(val, (int, float)) and val == 0:
                    cell.font = Font(name="Arial", size=10, color="BBBBBB")
                cell.alignment = Alignment(horizontal="center", vertical="center")

            # HWP 컬럼 강조
            if key == "HWP" and isinstance(val, int) and val > 0:
                cell.fill = hwp_fill

        # 합계 집계
        for k in ["HWP", "PDF", "XLSX", "DOCX", "PPTX", "기타", "합계"]:
            totals[k] += row[k]
        total_size += row["용량(MB)"]

    # 합계 행
    total_row = ws.max_row + 1
    ws.cell(row=total_row, column=1, value="✅ 전체 합계").font = Font(bold=True, name="Arial")
    ws.cell(row=total_row, column=1).fill = total_fill
    ws.cell(row=total_row, column=1).border = border

    for col_idx, key in enumerate(col_keys[1:], 2):
        if key == "용량(MB)":
            val = round(total_size, 2)
        else:
            val = totals[key]
        cell = ws.cell(row=total_row, column=col_idx, value=val)
        cell.font = Font(bold=True, name="Arial")
        cell.fill = total_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border

    # 열 너비
    ws.column_dimensions["A"].width = 55
    for col_letter in ["B", "C", "D", "E", "F", "G", "H", "I"]:
        ws.column_dimensions[col_letter].width = 10

    # 제목 행 고정
    ws.freeze_panes = "B2"

    # 메타 시트
    ws2 = wb.create_sheet("요약")
    ws2["A1"] = "분석 대상 폴더"
    ws2["B1"] = str(root)
    ws2["A2"] = "총 파일 수"
    ws2["B2"] = totals["합계"]
    ws2["A3"] = "HWP 파일"
    ws2["B3"] = totals["HWP"]
    ws2["A4"] = "PDF 파일"
    ws2["B4"] = totals["PDF"]
    ws2["A5"] = "XLSX 파일"
    ws2["B5"] = totals["XLSX"]
    ws2["A6"] = "총 용량(MB)"
    ws2["B6"] = round(total_size, 2)

    for r in range(1, 7):
        ws2.cell(row=r, column=1).font = Font(bold=True, name="Arial")

    wb.save(str(output_path))


def main():
    if len(sys.argv) > 1:
        folder_str = sys.argv[1]
    else:
        folder_str = input("분석할 폴더 경로를 입력하세요: ").strip().strip('"')

    root = Path(folder_str)
    if not root.exists() or not root.is_dir():
        print(f"[오류] 폴더가 존재하지 않습니다: {root}")
        sys.exit(1)

    print(f"📂 분석 중: {root}")
    print("  (파일 수에 따라 시간이 걸릴 수 있습니다...)\n")

    results = scan_folder(root)

    if not results:
        print("파일이 없습니다.")
        sys.exit(0)

    output_path = root / "folder_report.xlsx"
    make_excel(results, output_path, root)

    total = sum(r["합계"] for r in results)
    hwp_total = sum(r["HWP"] for r in results)
    pdf_total = sum(r["PDF"] for r in results)
    xlsx_total = sum(r["XLSX"] for r in results)

    print(f"✅ 분석 완료!")
    print(f"   총 파일: {total}개")
    print(f"   HWP: {hwp_total}개  /  PDF: {pdf_total}개  /  XLSX: {xlsx_total}개")
    print(f"\n📄 결과 저장: {output_path}")


if __name__ == "__main__":
    main()
