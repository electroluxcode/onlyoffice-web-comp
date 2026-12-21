import {
  resolveSiteUrl,
  STATIC_RESOURCE,
  X2T_PDF_FONT_MANIFEST,
} from "../../const";

const WASM_MAGIC = [0x00, 0x61, 0x73, 0x6d] as const;

let brotliStreamSupported: boolean | null = null;

function isWasmBinary(data: Uint8Array) {
  return (
    data.length >= WASM_MAGIC.length &&
    WASM_MAGIC.every((byte, index) => data[index] === byte)
  );
}

function isJavaScriptSource(data: Uint8Array) {
  const head = new TextDecoder().decode(
    data.slice(0, Math.min(data.length, 128)),
  );
  return /^\s*(\/\/|\/\*|var |function|\(function)/.test(head);
}

/** sfnt 字体 magic：TrueType / OTTO (CFF) / TrueType 集合。 */
const SFNT_MAGICS = [
  [0x00, 0x01, 0x00, 0x00],
  [0x4f, 0x54, 0x54, 0x4f],
  [0x74, 0x74, 0x63, 0x66],
] as const;

function isSfntFont(data: Uint8Array) {
  return SFNT_MAGICS.some((magic) =>
    magic.every((byte, index) => data[index] === byte),
  );
}

function isAlreadyDecompressed(data: Uint8Array) {
  return isWasmBinary(data) || isJavaScriptSource(data) || isSfntFont(data);
}

function canDecompressBrotliInBrowser() {
  if (brotliStreamSupported !== null) {
    return brotliStreamSupported;
  }

  if (!("DecompressionStream" in globalThis)) {
    brotliStreamSupported = false;
    return false;
  }

  try {
    new DecompressionStream("br" as CompressionFormat);
    brotliStreamSupported = true;
  } catch {
    brotliStreamSupported = false;
  }

  return brotliStreamSupported;
}

function toArrayBuffer(data: Uint8Array) {
  return data.buffer.slice(
    data.byteOffset,
    data.byteOffset + data.byteLength,
  ) as ArrayBuffer;
}

async function decompressWithStream(buffer: ArrayBuffer) {
  const stream = new Blob([buffer])
    .stream()
    .pipeThrough(new DecompressionStream("br" as CompressionFormat));

  return new Response(stream).arrayBuffer();
}

function decompressWithVendoredBrotli(buffer: ArrayBuffer) {
  return import("../vendor/brotli-dec").then(({ brotliDecompress }) =>
    toArrayBuffer(brotliDecompress(new Uint8Array(buffer))),
  );
}

async function decompressBrotli(buffer: ArrayBuffer) {
  if (canDecompressBrotliInBrowser()) {
    try {
      return await decompressWithStream(buffer);
    } catch {
      /**
       * @description Safari 等环境可能构造成功但运行失败，此时继续走内置 JS 解码。
       */
    }
  }

  return decompressWithVendoredBrotli(buffer);
}

/**
 * @description 拉取 Brotli 预压缩的 x2t 静态资源并解压，不依赖服务端 Content-Encoding: br。
 */
export async function fetchMaybeBrotliAsset(
  url: string,
  fetchImpl: typeof fetch = fetch,
) {
  const response = await fetchImpl(url);
  if (!response.ok) {
    throw new Error(`Failed to fetch ${url}: ${response.status}`);
  }

  const buffer = await response.arrayBuffer();
  const bytes = new Uint8Array(buffer);

  if (isAlreadyDecompressed(bytes)) {
    return buffer;
  }

  return decompressBrotli(buffer);
}

/**
 * @description 拉取并解码为 JS 源码（供 Worker 内 executeEmscriptenScript 执行）。
 */
export async function fetchMaybeBrotliScript(
  url: string,
  fetchImpl: typeof fetch = fetch,
) {
  const buffer = await fetchMaybeBrotliAsset(url, fetchImpl);
  return new TextDecoder().decode(buffer);
}


let cachedFonts: Record<string, Uint8Array> | null = null;
let cachedFontsRoot = "";
let loadingPromise: Promise<Record<string, Uint8Array>> | null = null;
let loadingFontsRoot = "";

async function fetchPdfFontFile(origin: string, root: string, file: string) {
  const url = resolveSiteUrl(
    origin,
    `${root}/${file}`,
  );
  const response = await fetch(url);
  if (!response.ok) {
    console.warn("[x2t-assets] font fetch failed:", url, response.status);
    return null;
  }
  const bytes = new Uint8Array(await response.arrayBuffer());
  return bytes.byteLength ? bytes : null;
}

/**
 * @description 加载 PDF 导出字体，结果缓存在内存中。
 */
export async function loadX2tPdfFonts(
  origin: string,
  root = STATIC_RESOURCE.x2t.pdfFonts.root,
): Promise<Record<string, Uint8Array>> {
  if (cachedFonts && cachedFontsRoot === root) {
    return cachedFonts;
  }
  if (loadingPromise && loadingFontsRoot === root) {
    return loadingPromise;
  }
  loadingFontsRoot = root;

  loadingPromise = (async () => {
    const fonts: Record<string, Uint8Array> = {};

    for (const entry of X2T_PDF_FONT_MANIFEST) {
      const bytes = await fetchPdfFontFile(origin, root, entry.file);
      if (!bytes) {
        continue;
      }
      for (const alias of entry.aliases) {
        fonts[alias] = bytes;
      }
    }

    if (!fonts["Carlito.ttf"]?.byteLength) {
      console.warn(
        "[x2t-assets] Carlito regular missing under",
        root,
      );
      return {};
    }

    cachedFonts = fonts;
    cachedFontsRoot = root;
    return cachedFonts;
  })();

  try {
    return await loadingPromise;
  } finally {
    loadingPromise = null;
  }
}

// ── SDK 字体目录（AllFonts.js + /fonts/{id}）────────────────────
//
// 打印走 x2t 的「Editor.bin + pdf.bin 合并」路径时，pdf.bin（sdkjs 打印
// 渲染器流）按渲染时实际使用的字体内部名引用字体（如宋体会命中 SDK 目录
// 的 "Droid Sans Fallback" / "WenQuanYi Zen Hei Mono" 等），并携带该字体
// 的字形索引。x2t 依据 /working/fonts 中字体文件的内部 name 表匹配字体，
// 缺失时回退到其它字体：字形索引错位会导致打印 PDF 乱码（如全角逗号渲染
// 成别的字形），字形索引越界时甚至会触发 wasm 崩溃导致无法打印。
//
// 因此合并前必须把 payload 引用到的字体按 AllFonts.js 的 name→file 映射
// 从 /fonts/{id} 拉取（首个 32 字节经 XOR 去混淆），TTC 按 faceIndex 拆分
// 后一并写入字体目录。

/** Document Server 字体混淆密钥（AllFonts.js 自定义预览加载逻辑同款）。 */
const FONT_OBFUSCATION_KEY = [
  160, 102, 214, 32, 20, 150, 71, 250, 149, 105, 184, 80, 176, 65, 73, 72,
] as const;

const TTC_MAGIC = "ttcf";

type FontCatalogEntry = {
  name: string;
  fileName: string;
  faceIndex: number;
};

let catalogEntriesPromise: Promise<FontCatalogEntry[] | null> | null = null;
const catalogFontBinaries = new Map<string, Promise<Uint8Array | null>>();

/**
 * @description 拉取并解析 AllFonts.js 的 __fonts_files / __fonts_infos 索引。
 * infos 的第 2 列是 __fonts_files 数组下标，第 3 列是集合文件（TTC）内的 face 索引。
 */
export function loadFontCatalog(
  catalogUrl: string,
  fetchImpl: typeof fetch = fetch,
): Promise<FontCatalogEntry[] | null> {
  catalogEntriesPromise ??= (async () => {
    try {
      const response = await fetchImpl(catalogUrl);
      if (!response.ok) {
        throw new Error(`status ${response.status}`);
      }
      const source = await response.text();
      const filesStart = source.indexOf('window["__fonts_files"]');
      const filesEnd = source.indexOf("];", filesStart);
      const filesEq = source.indexOf("=", filesStart);
      const filesSection = source.slice(
        source.indexOf("[", filesEq) + 1,
        filesEnd,
      );
      const files = Array.from(
        filesSection.matchAll(/"([^"]+)"/g),
        (match) => match[1],
      );

      const infosStart = source.indexOf('window["__fonts_infos"]');
      const infosSection = source.slice(
        infosStart,
        source.indexOf("];", infosStart),
      );
      const entries: FontCatalogEntry[] = [];
      const entryPattern =
        /\[\s*"((?:[^"\\]|\\.)*)"\s*,\s*(-?\d+)\s*,\s*(-?\d+)\s*(?:,\s*-?\d+\s*){2,}\]/g;
      for (const match of infosSection.matchAll(entryPattern)) {
        const fileId = Number(match[2]);
        const fileName = files[fileId];
        if (fileId < 0 || !fileName) {
          continue;
        }
        entries.push({
          name: JSON.parse(`"${match[1]}"`) as string,
          fileName,
          faceIndex: Math.max(0, Number(match[3])),
        });
      }
      if (!entries.length) {
        throw new Error("no entries parsed");
      }
      return entries;
    } catch (error) {
      console.warn("[x2t-assets] AllFonts.js catalog load failed:", error);
      catalogEntriesPromise = null;
      return null;
    }
  })();
  return catalogEntriesPromise;
}

/**
 * @description 从打印 payload 中提取 UTF-16LE 编码的候选字体名。
 */
export function extractPdfPayloadFontNames(pdfBin: Uint8Array): string[] {
  const names = new Set<string>();
  let run = "";
  for (let offset = 0; offset + 1 < pdfBin.length; offset += 2) {
    const low = pdfBin[offset];
    const high = pdfBin[offset + 1];
    const isAscii = high === 0 && low >= 0x20 && low <= 0x7e;
    if (isAscii) {
      run += String.fromCharCode(low);
      continue;
    }
    if (run.length >= 4) {
      names.add(run);
    }
    run = "";
  }
  if (run.length >= 4) {
    names.add(run);
  }
  return Array.from(names);
}

/**
 * @description 候选名与目录名的匹配：允许固定宽度缓冲带来的少量尾部杂字符。
 */
function matchesCatalogName(candidate: string, name: string) {
  if (candidate === name) {
    return true;
  }
  if (candidate.length > name.length) {
    return (
      candidate.startsWith(name) && candidate.length - name.length <= 4
    );
  }
  return name.startsWith(candidate) && candidate.length >= 8;
}

/**
 * @description TTC 内成员的表数据可位于文件任意位置（多 face 共享表池），
 * 裸区间切片会得到缺表的坏字体；这里按表记录逐张拷贝，重建独立 TTF。
 */
function buildFaceFromTtc(bytes: Uint8Array, faceIndex: number) {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const faceCount = view.getUint32(8, false);
  if (faceCount === 0) {
    return null;
  }
  const member = view.getUint32(
    12 + Math.min(faceIndex, faceCount - 1) * 4,
    false,
  );
  if (!(member > 0 && member + 12 <= bytes.length)) {
    return null;
  }

  const numTables = view.getUint16(member + 4, false);
  const headerSize = 12 + numTables * 16;
  const recordBase = member + 12;

  const records: Array<{
    tag: Uint8Array;
    checksum: number;
    offset: number;
    length: number;
  }> = [];
  for (let table = 0; table < numTables; table++) {
    const base = recordBase + table * 16;
    records.push({
      tag: bytes.slice(base, base + 4),
      checksum: view.getUint32(base + 4, false),
      offset: view.getUint32(base + 8, false),
      length: view.getUint32(base + 12, false),
    });
  }
  if (
    records.some(
      (record) =>
        record.offset + record.length > bytes.length || record.length === 0,
    )
  ) {
    return null;
  }

  let dataCursor = headerSize;
  const dataTable: Array<{ bytes: Uint8Array; offset: number }> = [];
  for (const record of records) {
    const aligned = (dataCursor + 3) & ~3;
    dataTable.push({ bytes: bytes.subarray(record.offset, record.offset + record.length), offset: aligned });
    dataCursor = aligned + record.length;
  }

  const output = new Uint8Array(dataCursor);
  const outputView = new DataView(output.buffer);
  output.set(bytes.subarray(member, member + 4), 0);
  outputView.setUint16(4, numTables, false);
  // searchRange / entrySelector / rangeShift 供解析器参考，宽松实现即可
  let searchRange = 1;
  let entrySelector = 0;
  while (searchRange * 2 <= numTables) {
    searchRange *= 2;
    entrySelector += 1;
  }
  outputView.setUint16(6, searchRange * 16, false);
  outputView.setUint16(8, entrySelector, false);
  outputView.setUint16(10, numTables * 16 - searchRange * 16, false);

  records.forEach((record, index) => {
    const base = 12 + index * 16;
    output.set(record.tag, base);
    outputView.setUint32(base + 4, record.checksum, false);
    outputView.setUint32(base + 8, dataTable[index].offset, false);
    outputView.setUint32(base + 12, record.length, false);
    output.set(dataTable[index].bytes, dataTable[index].offset);
  });
  return output;
}

/**
 * @description 还原 /fonts/{id} 的真实字体二进制（前 32 字节 XOR 去混淆），
 * 并按 faceIndex 从 TTC 中重建独立 face。
 */
function prepareCatalogFont(bytes: Uint8Array, faceIndex: number) {
  const deobfuscated = bytes.slice();
  for (let index = 0; index < Math.min(32, deobfuscated.length); index++) {
    deobfuscated[index] ^=
      FONT_OBFUSCATION_KEY[index % FONT_OBFUSCATION_KEY.length];
  }
  const magic = String.fromCharCode(
    deobfuscated[0],
    deobfuscated[1],
    deobfuscated[2],
    deobfuscated[3],
  );
  return magic === TTC_MAGIC
    ? buildFaceFromTtc(deobfuscated, faceIndex)
    : deobfuscated;
}

async function loadCatalogFontBinary(
  fontsRoot: string,
  fileName: string,
  fetchImpl: typeof fetch,
): Promise<Uint8Array | null> {
  let pending = catalogFontBinaries.get(fileName);
  if (!pending) {
    pending = (async () => {
      const url = resolveSiteUrl("", `${fontsRoot}/${fileName}`);
      const response = await fetchImpl(url);
      if (!response.ok) {
        console.warn("[x2t-assets] catalog font fetch failed:", url, response.status);
        return null;
      }
      const bytes = new Uint8Array(await response.arrayBuffer());
      return bytes.byteLength ? bytes : null;
    })();
    catalogFontBinaries.set(fileName, pending);
  }
  return pending;
}

/** OTTO (CFF) sfnt magic：x2t 打印合并无法从 CFF 提取字形轮廓。 */
const OTTO_MAGIC = [0x4f, 0x54, 0x54, 0x4f] as const;

function isOttoFont(bytes: Uint8Array) {
  return (
    bytes.length >= 4 &&
    OTTO_MAGIC.every((byte, index) => bytes[index] === byte)
  );
}

const convertedOttoFontBinaries = new Map<string, Promise<Uint8Array | null>>();

/**
 * @description 拉取离线转换的 TrueType 版目录字体
 * （scripts/convert-otto-catalog-fonts.py 生成，{id}.ttf；磁盘上为 brotli
 * 内容，与 x2t.wasm 同一约定，经 fetchMaybeBrotliAsset 透明解压）。
 */
function loadConvertedOttoFont(
  convertedRoot: string,
  fileName: string,
  fetchImpl: typeof fetch,
): Promise<Uint8Array | null> {
  const cacheKey = `${convertedRoot}/${fileName}`;
  let pending = convertedOttoFontBinaries.get(cacheKey);
  if (!pending) {
    pending = (async () => {
      const url = resolveSiteUrl("", `${convertedRoot}/${fileName}.ttf`);
      try {
        const buffer = await fetchMaybeBrotliAsset(url, fetchImpl);
        return buffer.byteLength ? new Uint8Array(buffer) : null;
      } catch (error) {
        console.warn("[x2t-assets] converted OTTO font fetch failed:", url, error);
        return null;
      }
    })();
    convertedOttoFontBinaries.set(cacheKey, pending);
  }
  return pending;
}

/**
 * @description 依据打印 payload 引用的字体名加载 SDK 目录字体。
 * @returns key 仅作去重占位；x2t 按字体文件内部 name 表匹配，key 不参与匹配。
 */
export async function loadCatalogFontsForPdfPayload(
  pdfBin: Uint8Array,
  sdkFonts: { root: string; catalog: string; convertedRoot: string },
  fetchImpl: typeof fetch = fetch,
): Promise<Record<string, Uint8Array>> {
  const candidates = extractPdfPayloadFontNames(pdfBin);
  if (!candidates.length) {
    return {};
  }

  const entries = await loadFontCatalog(sdkFonts.catalog, fetchImpl);
  if (!entries) {
    return {};
  }

  const fonts: Record<string, Uint8Array> = {};
  const wanted = new Map<string, Set<number>>();
  for (const candidate of candidates) {
    for (const entry of entries) {
      if (!matchesCatalogName(candidate, entry.name)) {
        continue;
      }
      const faces = wanted.get(entry.fileName) ?? new Set<number>();
      faces.add(entry.faceIndex);
      wanted.set(entry.fileName, faces);
    }
  }
  if (!wanted.size) {
    return {};
  }
  console.log(
    "[x2t-assets] loading catalog fonts for print payload:",
    Array.from(wanted.keys()).join(","),
  );

  let faceCounter = 0;
  for (const [fileName, faces] of wanted) {
    const bytes = await loadCatalogFontBinary(sdkFonts.root, fileName, fetchImpl);
    if (!bytes) {
      continue;
    }
    for (const face of faces) {
      const prepared = prepareCatalogFont(bytes, face);
      if (!prepared) {
        continue;
      }
      if (isOttoFont(prepared)) {
        // x2t 打印合并无法从 CFF/OTTO 提取字形轮廓（子集写空轮廓 → 黑点），
        // 改用离线转换的 TrueType 版本。
        const converted = await loadConvertedOttoFont(
          sdkFonts.convertedRoot,
          fileName,
          fetchImpl,
        );
        if (converted) {
          fonts[`sdkfont-${fileName}-${faceCounter++}.ttf`] = converted;
          continue;
        }
        console.warn(
          "[x2t-assets] OTTO font without converted TTF, print output may garble:",
          fileName,
        );
      }
      fonts[`sdkfont-${fileName}-${faceCounter++}.ttf`] = prepared;
    }
  }
  return fonts;
}
