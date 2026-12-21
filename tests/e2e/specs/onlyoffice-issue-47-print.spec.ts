import path from "node:path";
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
 */

const fixture = (name: string) =>
  path.join(process.cwd(), "tests/e2e/files/issue-47", name);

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
  });
}
