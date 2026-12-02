"""Read HWP 5 paragraph text without modifying the source document."""

import argparse
import struct
import sys
import zlib
from pathlib import Path

import olefile


def extract(path: Path) -> str:
    paragraphs = []
    with olefile.OleFileIO(path) as document:
        header = document.openstream("FileHeader").read()
        flags = struct.unpack_from("<I", header, 36)[0]
        if flags & 2 or flags & 4:
            raise ValueError("Encrypted/distribution HWP is not supported")
        sections = sorted(
            (entry for entry in document.listdir() if entry[0] == "BodyText"),
            key=lambda entry: int(entry[-1].removeprefix("Section")),
        )
        for section in sections:
            data = document.openstream(section).read()
            if flags & 1:
                data = zlib.decompress(data, -15)
            offset = 0
            while offset + 4 <= len(data):
                record = struct.unpack_from("<I", data, offset)[0]
                offset += 4
                tag, size = record & 0x3FF, record >> 20
                if size == 0xFFF:
                    size = struct.unpack_from("<I", data, offset)[0]
                    offset += 4
                payload = data[offset:offset + size]
                offset += size
                if tag != 67:
                    continue
                units = struct.unpack(f"<{len(payload) // 2}H", payload)
                text, position = [], 0
                extended = {1, 2, 3, 11, 12, 14, 15, 16, 17, 18, 21, 22, 23}
                while position < len(units):
                    code = units[position]
                    if code in extended or code in {4, 5, 6, 7, 8, 9, 19, 20}:
                        if code == 9:
                            text.append("\t")
                        position += 8
                    else:
                        if code in {10, 13}:
                            text.append("\n")
                        elif code >= 32:
                            text.append(chr(code))
                        position += 1
                paragraphs.append("".join(text))
    return "\n".join(paragraphs)


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    parser = argparse.ArgumentParser()
    parser.add_argument("source", type=Path)
    args = parser.parse_args()
    print(extract(args.source))
