"""Word(.docx) 문서에서 본문 문단과 표를 텍스트로 추출한다.

표는 셀을 파이프(|)로 이어 한 줄에 한 행씩 내보낸다. .hwp 추출 결과와
나란히 놓고 두 문서를 대조할 때 쓰기 좋은 형태다.

    python docx_text.py 문서.docx
    python docx_text.py 문서.docx -o 결과.txt
    python docx_text.py 문서.docx --no-tables
"""

import argparse
import sys

import docx


def extract(path, tables=True):
    """.docx 파일의 본문과 표를 문자열로 돌려준다."""
    document = docx.Document(path)

    lines = [p.text.strip() for p in document.paragraphs if p.text.strip()]

    if tables:
        for index, table in enumerate(document.tables, start=1):
            lines.append("")
            lines.append("--- TABLE {} ---".format(index))
            for row in table.rows:
                cells = (cell.text.strip().replace("\n", " ") for cell in row.cells)
                lines.append(" | ".join(cells))

    return "\n".join(lines)


def main():
    parser = argparse.ArgumentParser(
        description="Word(.docx) 문서에서 본문과 표를 추출한다."
    )
    parser.add_argument("path", help="입력 .docx 파일")
    parser.add_argument("-o", "--out", help="출력 파일 (생략하면 표준출력)")
    parser.add_argument(
        "--no-tables", action="store_true", help="표를 건너뛴다"
    )
    args = parser.parse_args()

    text = extract(args.path, tables=not args.no_tables)

    if args.out:
        with open(args.out, "w", encoding="utf-8") as fp:
            fp.write(text)
    else:
        sys.stdout.buffer.write(text.encode("utf-8"))


if __name__ == "__main__":
    main()
