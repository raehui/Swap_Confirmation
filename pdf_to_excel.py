"""간단 테스트용: 기안지 PDF -> 엑셀(결과.xlsx) 열에 입력

사용법:
    python pdf_to_excel.py 파일1.pdf 파일2.pdf ...      (결과.xlsx에 행 추가)
    python pdf_to_excel.py 폴더경로                       (폴더 안 PDF 전부)
    -o 다른이름.xlsx 로 저장 파일 지정 가능
필요: pip install pdfplumber openpyxl
"""
import re
import sys
from datetime import date
from pathlib import Path

import pdfplumber
from openpyxl import Workbook, load_workbook

COLUMNS = ["파일명", "펀드코드", "문서번호", "명목금액", "증권사", "스왑 스프레드", "settle date"]


def pdf_text(path):
    with pdfplumber.open(path) as pdf:
        return "\n".join(page.extract_text() or "" for page in pdf.pages)


def after(text, keyword, length=200):
    """keyword 뒤의 글자 일부를 돌려준다 (없으면 빈 문자열)."""
    i = text.find(keyword)
    return text[i + len(keyword): i + len(keyword) + length] if i >= 0 else ""


def first_line(s):
    return s.strip().lstrip(":").strip().split("\n")[0]


def parse_dates(s):
    found = []
    for y, m, d in re.findall(r"(\d{4})\s*[년.\-/]\s*(\d{1,2})\s*[월.\-/]\s*(\d{1,2})", s):
        found.append(date(int(y), int(m), int(d)))
    return found


def extract(path):
    text = pdf_text(path)

    doc_no = re.search(r"문서번호\s*:?\s*(\S+)", text)
    doc_no = doc_no.group(1) if doc_no else ""

    codes = re.findall(r"#(\w+)", after(text, "제 목", 100).split("\n")[0])

    amount_line = first_line(after(text, "명목금액"))
    amounts = [int(a.replace(",", "")) for a in re.findall(r"(\d{1,3}(?:,\d{3})+|\d{5,})", amount_line)]

    issuer = first_line(after(text, "발행사")).split()
    issuer = issuer[0].replace("(주)", "") if issuer else ""

    spreads = []
    spread_line = first_line(after(text, "스프레드"))
    for num, unit in re.findall(r"(\d+(?:\.\d+)?)\s*(%|bp)", spread_line):
        v = float(num) / 100
        spreads.append(v / 100 if unit == "bp" else v)  # 40bp -> 0.004, 0.10% -> 0.001

    # '매입일(Settlement' 처럼 줄이 나뉘는 경우가 있어 뒤쪽 몇 줄을 같이 본다
    settle_part = after(text, "매입일", 120)
    settles = parse_dates("\n".join(settle_part.split("\n")[:3]))

    n = max(len(codes), len(amounts), 1)  # 펀드 개수만큼 행 생성
    pick = lambda lst, i: (lst[i] if i < len(lst) else lst[0]) if lst else None
    rows = []
    for i in range(n):
        rows.append([Path(path).name, pick(codes, i), doc_no, pick(amounts, i),
                     issuer, pick(spreads, i), pick(settles, i)])
    return rows


def save_rows(rows, out):
    """rows를 엑셀 파일 out에 이어서 추가 저장 (파일 없으면 머리글부터 새로 만듦)."""
    out = Path(out)
    if out.exists():
        wb = load_workbook(out)
        ws = wb.active
    else:
        wb = Workbook()
        ws = wb.active
        ws.append(COLUMNS)
    for row in rows:
        ws.append(row)
        r = ws.max_row
        ws.cell(r, 4).number_format = "#,##0"
        ws.cell(r, 6).number_format = "0.00%"
        ws.cell(r, 7).number_format = "yyyy-mm-dd"
    for col, w in zip("ABCDEFG", [34, 10, 22, 18, 14, 12, 12]):
        ws.column_dimensions[col].width = w
    wb.save(out)  # 엑셀에서 파일이 열려 있으면 PermissionError


def main():
    args = sys.argv[1:]
    out = Path("결과.xlsx")
    if "-o" in args:
        k = args.index("-o")
        out = Path(args[k + 1])
        del args[k:k + 2]
    if not args:
        print(__doc__)
        return

    pdfs = []
    for a in args:
        p = Path(a)
        pdfs += sorted(p.glob("*.pdf")) if p.is_dir() else [p]

    all_rows = []
    for pdf in pdfs:
        try:
            rows = extract(pdf)
        except Exception as e:
            print(f"[오류] {pdf.name}: {e}")
            continue
        for row in rows:
            print(f"[입력] {row}")
        all_rows += rows

    save_rows(all_rows, out)
    print(f"\n저장: {out.resolve()}")


if __name__ == "__main__":
    main()
