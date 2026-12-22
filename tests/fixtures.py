# -*- coding: utf-8 -*-
"""测试用最小样例构造器（纯标准库）。"""
from __future__ import annotations


def make_pdf_bytes() -> bytes:
    """构造一个 2 页最小 PDF：
    - Info：Author/Title/Producer/Creator
    - 第 1 页：Helvetica 字面量 ASCII 文本
    - 第 2 页：ASCII 文本 + Type0(Identity-H) ToUnicode 十六进制中文文本 + bfrange 映射
    - 含 1 个嵌入字体（SimSun）与 1 个未嵌入字体（Helvetica）
    """
    cmap = (
        b"/CIDInit /ProcSet findresource begin\n"
        b"12 dict begin\nbegincmap\n"
        b"1 begincodespacerange\n<0000> <FFFF>\nendcodespacerange\n"
        b"2 beginbfchar\n<0001> <4E2D>\n<0002> <6587>\nendbfchar\n"
        b"1 beginbfrange\n<0003> <0005> <0041>\nendbfrange\n"
        b"endcmap\nend\nend\n"
    )
    s1 = b"BT /F1 12 Tf 72 720 Td (Hello Tender) Tj ET"
    s2 = (b"BT /F1 12 Tf 72 720 Td (Second page text) Tj "
          b"/F2 12 Tf 72 700 Td <0001000200030004> Tj ET")

    def stream(data: bytes) -> bytes:
        return b"<< /Length %d >>\nstream\n" % len(data) + data + b"\nendstream"

    objs: dict[int, bytes] = {
        1: b"<< /Type /Catalog /Pages 2 0 R >>",
        2: b"<< /Type /Pages /Kids [3 0 R 5 0 R] /Count 2 /MediaBox [0 0 595 842] >>",
        3: b"<< /Type /Page /Parent 2 0 R /Resources << /Font << /F1 7 0 R /F2 8 0 R >> >> /Contents 4 0 R >>",
        4: stream(s1),
        5: b"<< /Type /Page /Parent 2 0 R /Resources << /Font << /F1 7 0 R /F2 8 0 R >> >> /Contents 6 0 R >>",
        6: stream(s2),
        7: b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>",
        8: (b"<< /Type /Font /Subtype /Type0 /BaseFont /ABCDEF+SimSun /Encoding /Identity-H "
            b"/DescendantFonts [11 0 R] /ToUnicode 9 0 R >>"),
        9: stream(cmap),
        10: (b"<< /Author (ZhongJian Group) /Title (Secret Doc) /Producer (TestGen) "
             b"/Creator (VendorAdmin) >>"),
        11: (b"<< /Type /Font /Subtype /CIDFontType2 /BaseFont /ABCDEF+SimSun "
             b"/FontDescriptor 12 0 R >>"),
        12: b"<< /Type /FontDescriptor /FontName /ABCDEF+SimSun /FontFile2 13 0 R >>",
        13: stream(b"\x00\x01\x02\x03"),
    }
    out = bytearray(b"%PDF-1.4\n")
    for n in range(1, 14):
        out += b"%d 0 obj\n" % n + objs[n] + b"\nendobj\n"
    out += b"trailer\n<< /Size 14 /Root 1 0 R /Info 10 0 R >>\n%%EOF\n"
    return bytes(out)


def make_jpeg_with_exif(artist: str = "Zhang Wei", make: str = "Canon") -> bytes:
    """构造带 APP1 EXIF（IFD0: Make + Artist）的最小 JPEG。"""
    # TIFF (little endian)
    # 0..8   header: 'II', 42, offset IFD0 = 8
    # 8..    IFD0: count=2, entries 12 bytes each, next IFD=4 bytes
    # 由字符串数据跟在 IFD 之后
    entries = []
    extra = b""
    ifd_offset = 8
    ifd_size = 2 + 12 * 2 + 4
    data_start = ifd_offset + ifd_size

    def ascii_entry(tag: int, s: str) -> bytes:
        nonlocal extra
        raw = s.encode("ascii") + b"\x00"
        off = data_start + len(extra)
        extra += raw
        if len(raw) <= 4:
            val = raw.ljust(4, b"\x00")
        else:
            val = off.to_bytes(4, "little")
        return tag.to_bytes(2, "little") + (2).to_bytes(2, "little") + \
            len(raw).to_bytes(4, "little") + val

    entries.append(ascii_entry(0x010F, make))
    entries.append(ascii_entry(0x013B, artist))
    tiff = b"II" + (42).to_bytes(2, "little") + (8).to_bytes(4, "little")
    tiff += (2).to_bytes(2, "little") + b"".join(entries) + (0).to_bytes(4, "little") + extra

    app1 = b"Exif\x00\x00" + tiff
    seg = b"\xff\xe1" + (len(app1) + 2).to_bytes(2, "big") + app1
    return b"\xff\xd8" + seg + b"\xff\xd9"
