#!/usr/bin/env python3
"""将 SDK 字体目录中的 OTTO (CFF) 字体离线转换为 TrueType。

背景：x2t 的 PdfWriter 在「Editor.bin + pdf.bin 打印合并」路径上无法从
CFF/OTTO 二进制提取字形轮廓（字体子集会写入空轮廓），凡 payload 引用了
OTTO 字体（如 Noto Sans KR 家族），打印 PDF 里对应字形一律变成黑点/空白。
见 issue #47 的遗留问题与 x2t-assets.ts 的 loadCatalogFontsForPdfPayload。

修复方式：把 /fonts/{id} 的 OTTO 字体（前 32 字节 XOR 去混淆后 sfnt magic
为 "OTTO"）用 fontTools + cu2qu 转成 TrueType（CFF 三次曲线 → 二次曲线）。
运行时 loader 检测到 OTTO 时自动改用该转换版（x2t-assets.ts）。

注意：repo 里 vendored 的产物为 **brotli 压缩**内容存放在 .ttf 路径下（与
x2t.wasm 同一约定，fetchMaybeBrotliAsset 按 magic 透明解压）。本脚本生成的是
明文 TTF，生成后需执行一次 brotli 压缩（node -e "...zlib.brotliCompressSync..."
或使用任意 brotli CLI，quality 11），否则产物体积约大一倍且不影响正确性。

用法：
  python scripts/convert-otto-catalog-fonts.py [--repo PATH] [--port 3000]

需要 dev server（默认 3000 端口）或任何静态服务器提供 /packages/.../fonts/{id}。
依赖：fontTools（pip install fonttools）。
"""

import argparse
import io
import os
import sys
import time
import urllib.request

sys.stdout.reconfigure(encoding="utf8")

from fontTools.ttLib import TTFont, newTable
from fontTools.pens.cu2quPen import Cu2QuPen
from fontTools.pens.ttGlyphPen import TTGlyphPen

FONT_OBFUSCATION_KEY = bytes([160, 102, 214, 32, 20, 150, 71, 250, 149, 105, 184, 80, 176, 65, 73, 72])


def deobfuscate(data: bytes) -> bytes:
    head = bytearray(data[:32])
    for i in range(min(32, len(head))):
        head[i] ^= FONT_OBFUSCATION_KEY[i % len(FONT_OBFUSCATION_KEY)]
    return bytes(head) + data[32:]


def convert_otf_to_ttf(otf: TTFont) -> TTFont:
    glyph_order = otf.getGlyphOrder()
    glyph_set = otf.getGlyphSet()
    glyf = newTable("glyf")
    glyf.glyphOrder = glyph_order
    glyf.glyphs = {}
    for gname in glyph_order:
        pen = TTGlyphPen(glyph_set)
        cu2qu = Cu2QuPen(pen, 1.0, reverse_direction=True)
        glyph_set[gname].draw(cu2qu)
        glyph = pen.glyph()
        if not hasattr(glyph, "xMin"):
            glyph.xMin = glyph.xMax = glyph.yMin = glyph.yMax = 0
        glyf.glyphs[gname] = glyph

    ttf = TTFont()
    ttf.recalcBBoxes = False
    ttf.setGlyphOrder(glyph_order)
    ttf["glyf"] = glyf
    ttf["loca"] = newTable("loca")
    for tag in ("name", "cmap", "head", "hhea", "hmtx", "OS/2", "post"):
        ttf[tag] = otf[tag]
    for tag in ("cvt ", "fpgm", "prep", "gasp"):
        if tag in otf:
            ttf[tag] = otf[tag]
    maxp = newTable("maxp")
    maxp.tableVersion = 0x00010000
    maxp.numGlyphs = len(glyph_order)
    maxp.maxZones = 1
    maxp.maxTwilightPoints = 0
    maxp.maxStorage = 0
    maxp.maxFunctionDefs = 0
    maxp.maxInstructionDefs = 0
    maxp.maxStackElements = 0
    maxp.maxSizeOfInstructions = 0
    maxp.maxPoints = 0
    maxp.maxContours = 0
    maxp.maxCompositePoints = 0
    maxp.maxCompositeContours = 0
    maxp.maxComponentElements = 0
    maxp.maxComponentDepth = 0
    ttf["maxp"] = maxp
    return ttf


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--repo", default=os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
    parser.add_argument("--port", type=int, default=3000)
    args = parser.parse_args()

    onlyoffice_root = os.path.join(
        args.repo, "public/packages/onlyoffice/9.4.0-develop"
    )
    fonts_dir = os.path.join(onlyoffice_root, "fonts")
    out_dir = os.path.join(onlyoffice_root, "x2t-fonts/otto-ttf")
    os.makedirs(out_dir, exist_ok=True)

    ids = sorted(
        (f for f in os.listdir(fonts_dir) if f.isdigit()),
        key=lambda value: int(value),
    )
    todo = []
    for fid in ids:
        out_path = os.path.join(out_dir, f"{fid}.ttf")
        if os.path.exists(out_path):
            print(f"{fid}: converted file exists, skip")
            continue
        with open(os.path.join(fonts_dir, fid), "rb") as handle:
            magic = deobfuscate(handle.read(32))[:4]
        if magic == b"OTTO":
            todo.append(fid)
        else:
            print(f"{fid}: magic={magic!r}, not OTTO, skip")
    if not todo:
        print("nothing to convert")
        return

    base = f"http://127.0.0.1:{args.port}/packages/onlyoffice/9.4.0-develop/fonts"
    for fid in todo:
        started = time.time()
        data = urllib.request.urlopen(f"{base}/{fid}").read()
        otf = TTFont(io.BytesIO(deobfuscate(data)))
        family = otf["name"].getDebugName(1)
        ttf = convert_otf_to_ttf(otf)
        out_path = os.path.join(out_dir, f"{fid}.ttf")
        ttf.save(out_path)
        print(
            f"{fid} \"{family}\" → {os.path.getsize(out_path)} bytes "
            f"in {time.time() - started:.0f}s"
        )


if __name__ == "__main__":
    main()
