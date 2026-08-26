"""HWP 5.x(.hwp) 문서에서 본문 텍스트를 추출한다.

한컴오피스 없이 동작한다. HWP 5.x 파일은 OLE 복합 문서이고 본문은
BodyText/SectionN 스트림에 레코드로 들어 있다. 파일 헤더의 압축 플래그가
켜져 있으면 각 스트림은 raw deflate로 압축되어 있다.

    python hwp_text.py 문서.hwp
    python hwp_text.py 문서.hwp -o 결과.txt
    python hwp_text.py 문서.hwp --no-section-header
"""

import argparse
import re
import struct
import sys
import zlib

import olefile

# 레코드 헤더 32비트에 tag(10) / level(10) / size(12)가 채워져 있고,
# size가 0xFFF이면 뒤따르는 4바이트가 실제 크기다.
TAG_PARA_TEXT = 67

# 본문에서 16바이트(UTF-16 기준 8자)를 차지하는 확장 제어 문자.
# 표, 그림, 각주 등이 여기 해당하며 자리만 공백으로 남긴다.
EXTENDED_CONTROLS = frozenset({1, 2, 3, 11, 12, 14, 15, 16, 17, 18, 21, 22, 23})


def iter_records(data):
    """레코드 스트림을 (tag, level, payload)로 순회한다."""
    offset, end = 0, len(data)
    while offset + 4 <= end:
        header = struct.unpack_from("<I", data, offset)[0]
        offset += 4
        tag = header & 0x3FF
        level = (header >> 10) & 0x3FF
        size = (header >> 20) & 0xFFF
        if size == 0xFFF:
            size = struct.unpack_from("<I", data, offset)[0]
            offset += 4
        yield tag, level, data[offset:offset + size]
        offset += size


def decode_paragraph(payload):
    """PARA_TEXT 레코드의 UTF-16LE 본문을 평문으로 바꾼다."""
    out = []
    offset, end = 0, len(payload)
    while offset + 2 <= end:
        code = struct.unpack_from("<H", payload, offset)[0]
        if code in EXTENDED_CONTROLS:
            out.append(" ")
            offset += 16
        elif code in (10, 13):
            out.append("\n")
            offset += 2
        elif code == 9:
            out.append("\t")
            offset += 2
        elif code < 32:
            offset += 2
        else:
            out.append(chr(code))
            offset += 2
    return "".join(out)


def _section_index(entry):
    digits = re.sub(r"\D", "", entry[1])
    return int(digits) if digits else 0


def extract(path, section_headers=True):
    """.hwp 파일의 본문을 문자열로 돌려준다."""
    ole = olefile.OleFileIO(path)
    try:
        compressed = bool(ole.openstream("FileHeader").read()[36] & 1)
        sections = sorted(
            (e for e in ole.listdir() if e and e[0] == "BodyText"),
            key=_section_index,
        )
        chunks = []
        for entry in sections:
            raw = ole.openstream("/".join(entry)).read()
            if compressed:
                raw = zlib.decompress(raw, -15)
            if section_headers:
                chunks.append("===== {} =====".format("/".join(entry)))
            for tag, _level, payload in iter_records(raw):
                if tag == TAG_PARA_TEXT:
                    chunks.append(decode_paragraph(payload))
        return "\n".join(chunks)
    finally:
        ole.close()


def main():
    parser = argparse.ArgumentParser(
        description="HWP 5.x 문서에서 본문 텍스트를 추출한다."
    )
    parser.add_argument("path", help="입력 .hwp 파일")
    parser.add_argument("-o", "--out", help="출력 파일 (생략하면 표준출력)")
    parser.add_argument(
        "--no-section-header",
        action="store_true",
        help="구역 구분선(===== BodyText/SectionN =====)을 넣지 않는다",
    )
    args = parser.parse_args()

    text = extract(args.path, section_headers=not args.no_section_header)

    if args.out:
        with open(args.out, "w", encoding="utf-8") as fp:
            fp.write(text)
    else:
        # 콘솔 코드페이지가 UTF-8이 아니어도 깨지지 않도록 직접 인코딩한다.
        sys.stdout.buffer.write(text.encode("utf-8"))


if __name__ == "__main__":
    main()
