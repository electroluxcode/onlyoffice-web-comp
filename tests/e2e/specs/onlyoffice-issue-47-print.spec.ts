import path from "node:path";
import zlib from "node:zlib";
import { expect, test, type Frame, type Page } from "playwright/test";

/**
 * Issue #47 回归：开启打印后部分文档乱码、部分文档无法打印。
 *
 * 根因：Word 打印走 x2t「Editor.bin + pdf.bin（打印渲染器流）合并」路径。
 * 流按 sdkjs 渲染时实际使用的字体内部名引用字体（宋体等会落到 SDK 字体目录
 * 的 Droid Sans Fallback / WenQuanYi Zen Hei Mono 等），并携带这些字体的字形
 * 索引。此前 x2t 字体目录只有 Carlito/Arial/DroidSansFallback 清单字体：
 * 字形索引错位导致打印 PDF 乱码（全角逗号渲染成别的字形），字形索引越界
 * 甚至令 wasm 崩溃（PdfWriter / ft_alloc OOB），表现为「未知错误」无法打印。
 *
 * 修复：合并前解析打印 payload 引用的字体名，经 AllFonts.js 的
 * name→file+face 映射从 /fonts/{id} 拉取（前 32 字节 XOR 去混淆，TTC 按
 * faceIndex 重建独立 face）注入 x2t 字体目录（x2t-assets.ts）。
 *
 * 遗留问题修复（,、。黑点）：x2t 打印合并无法从 OTTO (CFF) 字体提取字形
 * 轮廓（Noto Sans KR 家族），子集里写空轮廓 → pdfium 渲染成黑点。loader
 * 检测 OTTO 自动改用 scripts/convert-otto-catalog-fonts.py 离线转换的
 * TrueType 版本。此处断言：标点符号的 CID 在嵌入字体里必须有真实轮廓。
 */

const fixture = (name: string) =>
  path.join(process.cwd(), "tests/e2e/files/issue-47", name);

const CJK_PUNCT = new Set([0x3001, 0x3002, 0xff0c, 0xff1a, 0xff1b, 0xff01, 0xff1f]);

type FontTable = { offset: number; length: number };

function parseSfntTables(bytes: Uint8Array): Record<string, FontTable> | null {
  try {
    const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    if (bytes.length < 12) return null;
    const numTables = view.getUint16(4);
    const tables: Record<string, FontTable> = {};
    for (let i = 0; i < numTables; i++) {
      const base = 12 + i * 16;
      if (base + 16 > bytes.length) return null;
      const tag = String.fromCharCode(
        bytes[base],
        bytes[base + 1],
        bytes[base + 2],
        bytes[base + 3],
      );
      tables[tag] = {
        offset: view.getUint32(base + 8),
        length: view.getUint32(base + 12),
      };
    }
    return tables;
  } catch {
    return null;
  }
}

/** 解析嵌入 TrueType 的 glyf：返回每字形是否非空（loca 有数据段）。 */
function glyphNotEmpty(bytes: Uint8Array, glyphIndex: number): boolean {
  const tables = parseSfntTables(bytes);
  if (!tables || !tables.head || !tables.loca) return false;
  try {
    const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    const indexToLocFormat = view.getInt16(tables.head.offset + 50);
    const loca = tables.loca;
    const longFormat = indexToLocFormat === 1;
    const readOffset = (i: number) =>
      longFormat
        ? view.getUint32(loca.offset + i * 4)
        : view.getUint16(loca.offset + i * 2) * 2;
    const byteStride = longFormat ? 4 : 2;
    if (glyphIndex < 0 || (glyphIndex + 1) * byteStride + loca.offset > bytes.length) {
      return false;
    }
    const start = readOffset(glyphIndex);
    const end = readOffset(glyphIndex + 1);
    return end > start;
  } catch {
    return false;
  }
}

function inflateStream(body: string): string | null {
  const marker = body.indexOf("stream");
  const lineEnd = body.indexOf("\n", marker);
  const start = lineEnd + 1;
  const end = body.indexOf("endstream", start);
  const raw = Buffer.from(body.slice(start, end).replace(/\r?\n$/, ""), "binary");
  try {
    return zlib.inflateSync(raw).toString("latin1");
  } catch {
    return null;
  }
}

function parseToUnicode(text: string): Map<number, number> {
  const map = new Map<number, number>();
  for (const match of text.matchAll(/<([0-9a-fA-F]{1,4})>\s*<([0-9a-fA-F]{1,8})>/g)) {
    const cid = parseInt(match[1], 16);
    const valueHex = match[2];
    // 值为 UTF-16BE；单元素即码点，多元素取首段（CJK 标点均为单元素）
    const code = parseInt(valueHex.slice(0, 4), 16);
    map.set(cid, code);
  }
  return map;
}

type EmbeddedFont = {
  name: string;
  cidToUnicode: Map<number, number>;
  /** CIDToGIDMap：CID → 嵌入字体字形索引（缺省 Identity）。 */
  cidToGid: Map<number, number>;
  fontFile: Uint8Array | null;
};

function extractEmbeddedFonts(pdfBytes: Buffer): EmbeddedFont[] {
  const pdf = pdfBytes.toString("binary");
  const objects = new Map<string, string>();
  for (const match of pdf.matchAll(/(\d+) 0 obj([\s\S]*?)endobj/g)) {
    objects.set(match[1], match[2]);
  }
  const fonts: EmbeddedFont[] = [];
  for (const [num, body] of objects) {
    if (!/\/Type\s*\/Font/.test(body) || !/\/ToUnicode/.test(body)) continue;
    const baseFont = /\/BaseFont\s*\/([A-Za-z0-9+#]+)/.exec(body)?.[1]?.replace(/#20/g, " ") ?? `obj${num}`;
    const toUnicodeRef = /\/ToUnicode\s*(\d+)\s+0\s+R/.exec(body)?.[1];
    const descendantRef = /\/DescendantFonts\s*\[\s*(\d+)\s+0\s+R/.exec(body)?.[1];
    if (!toUnicodeRef || !descendantRef) continue;

    const toUnicodeBody = objects.get(toUnicodeRef) ?? "";
    if (!toUnicodeBody.includes("stream")) continue;
    const inflated = inflateStream(toUnicodeBody);
    if (!inflated) continue;
    const cidToUnicode = parseToUnicode(inflated);

    const descendant = objects.get(descendantRef) ?? "";

    // /CIDToGIDMap：缺省 Identity（CID 即字形索引），流形式则逐 CID 映射 u16。
    // 注意：该键在 DescendantFonts（CIDFont）字典里，不在 Type0 字典里。
    const cidToGid = new Map<number, number>();
    const cidToGidRef = /\/CIDToGIDMap\s*(\d+)\s+0\s+R/.exec(descendant)?.[1];
    const cidToGidIdentity = !cidToGidRef;
    if (!cidToGidIdentity && cidToGidRef) {
      const mapBody = objects.get(cidToGidRef) ?? "";
      if (mapBody.includes("stream")) {
        const inflatedMap = inflateStream(mapBody);
        if (inflatedMap) {
          const raw = Buffer.from(inflatedMap, "binary");
          for (let i = 0; i + 1 < raw.length; i += 2) {
            cidToGid.set(i / 2, raw.readUInt16BE(i));
          }
        }
      }
    }

    const descriptorRef = /\/FontDescriptor\s*(\d+)\s+0\s+R/.exec(descendant)?.[1];
    const descriptor = descriptorRef ? (objects.get(descriptorRef) ?? "") : descendant;
    const fontFileRef = /\/FontFile2\s*(\d+)\s+0\s+R/.exec(descriptor)?.[1];
    let fontFile: Uint8Array | null = null;
    if (fontFileRef) {
      const fontFileBody = objects.get(fontFileRef) ?? "";
      if (fontFileBody.includes("stream")) {
        const inflatedFontFile = inflateStream(fontFileBody);
        if (inflatedFontFile) {
          fontFile = new Uint8Array(Buffer.from(inflatedFontFile, "binary"));
        }
      }
    }
    fonts.push({ name: baseFont, cidToUnicode, cidToGid, fontFile });
  }
  return fonts;
}

const waitForEditorFrame = async (page: Page) => {
  await expect
    .poll(
      () =>
        page.frames().some((frame) =>
          frame.url().includes("/web-apps/apps/documenteditor/main/"),
        ),
      { timeout: 90_000 },
    )
    .toBe(true);
  const frame = page
    .frames()
    .find((item) => item.url().includes("/web-apps/apps/documenteditor/main/"));
  if (!frame) throw new Error("The Word editor iframe did not load");
  await expect(frame.locator("#id_viewer_overlay")).toBeVisible({
    timeout: 90_000,
  });
  return frame;
};

const triggerEditorPrint = async (frame: Frame) => {
  await expect
    .poll(
      () =>
        frame.evaluate(() => {
          const leftMenu = window.DE?.getController?.("LeftMenu");
          return typeof leftMenu?.api?.asc_Print === "function";
        }),
      { timeout: 60_000 },
    )
    .toBe(true);

  const triggered = await frame.evaluate(() => {
    const leftMenu = window.DE?.getController?.("LeftMenu");
    if (
      typeof leftMenu?.clickMenuFileItem === "function" &&
      typeof leftMenu?.api?.asc_Print === "function"
    ) {
      leftMenu.clickMenuFileItem(null, "print");
      return true;
    }
    return false;
  });
  expect(triggered).toBe(true);
};

for (const fileName of ["5.docx", "default.docx"]) {
  test(`9.4 Word prints issue-47 fixtures (${fileName}) without x2t crash or garbled output`, async ({
    page,
  }) => {
    test.setTimeout(180_000);

    const exportErrors: string[] = [];
    page.on("console", (message) => {
      if (
        message.type() === "error" &&
        /downloadAs failed|x2t conversion produced no output|RuntimeError|memory access out of bounds/.test(
          message.text(),
        )
      ) {
        exportErrors.push(message.text());
      }
    });

    await page.goto("/docs/demos/single", { waitUntil: "domcontentloaded" });
    const fileChooser = page.waitForEvent("filechooser");
    await page.getByRole("button", { name: "上传" }).click();
    await (await fileChooser).setFiles(fixture(fileName));

    const editorFrame = await waitForEditorFrame(page);
    await page.waitForTimeout(3_000);

    await triggerEditorPrint(editorFrame);

    const printFrame = editorFrame.locator("#id-print-frame");
    await expect(printFrame).toBeAttached({ timeout: 120_000 });
    await expect
      .poll(() => printFrame.getAttribute("src"), { timeout: 120_000 })
      .toMatch(/^blob:/);

    // 打印 PDF 必须是真实 PDF 且字体可解析（此前 5.docx 崩溃无输出；
    // default.docx 输出里 CJK 被替换字体按错位字形渲染）。
    const src = await printFrame.getAttribute("src");
    expect(src).toMatch(/^blob:/);
    expect(exportErrors).toEqual([]);

    // CJK 标点（，、。等）绝不能渲染为空轮廓（黑点）：
    // 每个嵌入字体的 ToUnicode 里出现的标点 CID，在 FontFile2 中必须有字形数据。
    const pdfBase64 = await page.evaluate(async (url: string) => {
      const response = await fetch(url);
      const buffer = await response.arrayBuffer();
      let binary = "";
      const bytes = new Uint8Array(buffer);
      for (let i = 0; i < bytes.length; i += 0x8000) {
        binary += String.fromCharCode.apply(
          null,
          bytes.subarray(i, i + 0x8000) as unknown as number[],
        );
      }
      return btoa(binary);
    }, src as string);
    const pdfBytes = Buffer.from(pdfBase64, "base64");
    const fonts = extractEmbeddedFonts(pdfBytes);
    expect(fonts.length).toBeGreaterThan(0);

    const emptyPunct: string[] = [];
    let punctChecked = 0;
    for (const font of fonts) {
      for (const [cid, code] of font.cidToUnicode) {
        if (!CJK_PUNCT.has(code)) continue;
        punctChecked += 1;
        if (!font.fontFile) {
          emptyPunct.push(`${font.name}: no FontFile2 for U+${code.toString(16).toUpperCase()}`);
          continue;
        }
        // CID → GID 经 CIDToGIDMap（缺省 Identity），轮廓查 GID
        const gid = font.cidToGid.get(cid) ?? cid;
        if (!glyphNotEmpty(font.fontFile, gid)) {
          emptyPunct.push(
            `${font.name}: CID ${cid} → GID ${gid} (U+${code.toString(16).toUpperCase()}) has an empty outline`,
          );
        }
      }
    }
    // 至少应有一个标点被校验到（否则文档没有 CJK 标点，断言无意义）
    expect(punctChecked).toBeGreaterThan(0);
    expect(emptyPunct).toEqual([]);
  });
}
