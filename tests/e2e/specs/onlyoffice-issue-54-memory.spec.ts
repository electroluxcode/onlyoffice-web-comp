import path from "node:path";
import { expect, test, type Page } from "playwright/test";

type EditorKind = "word" | "cell" | "slide";

const EDITOR_FRAME_URL: Record<EditorKind, string> = {
  word: "/web-apps/apps/documenteditor/main/",
  cell: "/web-apps/apps/spreadsheeteditor/main/",
  slide: "/web-apps/apps/presentationeditor/main/",
};

const READY_SELECTOR: Record<EditorKind, string> = {
  word: "#id_viewer_overlay",
  cell: "#editor_sdk",
  slide: "#editor_sdk",
};

const waitForEditorFrame = async (page: Page, kind: EditorKind) => {
  const urlPart = EDITOR_FRAME_URL[kind];
  await expect
    .poll(
      () => page.frames().some((frame) => frame.url().includes(urlPart)),
      { timeout: 60_000 },
    )
    .toBe(true);

  const frame = page.frames().find((item) => item.url().includes(urlPart));
  if (!frame) {
    throw new Error(`Expected ${kind} editor iframe to load`);
  }

  await expect(frame.locator(READY_SELECTOR[kind])).toBeVisible({
    timeout: 60_000,
  });
  return frame;
};

const uploadFile = async (page: Page, filePath: string, kind: EditorKind) => {
  const fileChooserPromise = page.waitForEvent("filechooser");
  await page.getByRole("button", { name: "上传" }).click();
  await (await fileChooserPromise).setFiles(filePath);
  await waitForEditorFrame(page, kind);
};

const inspectEditorState = (page: Page) =>
  page.evaluate(() => {
    const win = window as unknown as {
      editorManagerFactory?: {
        get: (id: string) => {
          getLogger: () => {
            getEntries: () => Array<{ details?: unknown[] }>;
          };
        };
      };
    };
    const frameCount = document.querySelectorAll(
      'iframe[name="frameEditor"]',
    ).length;
    const preloadCount = document.querySelectorAll(
      "iframe[data-onlyoffice-preload]",
    ).length;
    const entries =
      win.editorManagerFactory
        ?.get("iframe-office-id")
        ?.getLogger()
        ?.getEntries() ?? [];

    let hasOversizedString = false;
    let hasRawSocket = false;
    const visit = (value: unknown, depth: number) => {
      if (depth > 4 || value == null) return;
      if (typeof value === "string") {
        if (value.length > 2048) hasOversizedString = true;
        return;
      }
      if (typeof value !== "object") return;
      const record = value as Record<string, unknown>;
      if ("server" in record && "_clientEmitter" in record) {
        hasRawSocket = true;
        return;
      }
      if (Array.isArray(value)) {
        for (const item of value) visit(item, depth + 1);
      } else {
        for (const item of Object.values(record)) visit(item, depth + 1);
      }
    };
    for (const entry of entries) {
      visit(entry.details, 0);
    }

    return {
      frameCount,
      preloadCount,
      logCount: entries.length,
      hasOversizedString,
      hasRawSocket,
    };
  });

const sampleCdpMetrics = async (
  cdp: Awaited<ReturnType<ReturnType<Page["context"]>["newCDPSession"]>>,
) => {
  await cdp.send("HeapProfiler.collectGarbage");
  await new Promise((resolve) => setTimeout(resolve, 400));
  await cdp.send("HeapProfiler.collectGarbage");
  const { metrics } = await cdp.send("Performance.getMetrics");
  const map = Object.fromEntries(metrics.map((m) => [m.name, m.value]));
  return {
    documents: map.Documents ?? 0,
    jsHeapUsedSize: map.JSHeapUsedSize ?? 0,
  };
};

test("issue-54: repeated uploads reclaim x2t worker, preload iframe, and editor memory", async ({
  page,
}) => {
  test.setTimeout(240_000);

  const cdp = await page.context().newCDPSession(page);
  await cdp.send("Performance.enable");

  await page.goto("/docs/demos/single", { waitUntil: "domcontentloaded" });
  await waitForEditorFrame(page, "word");

  const uploads: Array<{ file: string; kind: EditorKind }> = [
    {
      file: path.join(process.cwd(), "tests/e2e/files/issue-47/default.docx"),
      kind: "word",
    },
    {
      file: path.join(process.cwd(), "public/test.xlsx"),
      kind: "cell",
    },
    {
      file: path.join(process.cwd(), "tests/e2e/files/issue-47/5.docx"),
      kind: "word",
    },
    {
      file: path.join(
        process.cwd(),
        "tests/e2e/files/edge-invalid-bookmark.docx",
      ),
      kind: "word",
    },
    {
      file: path.join(process.cwd(), "tests/e2e/files/issue-47/default.docx"),
      kind: "word",
    },
    {
      file: path.join(process.cwd(), "public/test.xlsx"),
      kind: "cell",
    },
  ];

  let metricsAfter2: { documents: number; jsHeapUsedSize: number } | null =
    null;

  for (let i = 0; i < uploads.length; i += 1) {
    const { file, kind } = uploads[i]!;
    await uploadFile(page, file, kind);

    const state = await inspectEditorState(page);
    expect(state.frameCount).toBe(1);
    expect(state.logCount).toBeLessThanOrEqual(300);
    expect(state.hasOversizedString).toBe(false);
    expect(state.hasRawSocket).toBe(false);

    if (i === 1) {
      await expect
        .poll(() => page.workers().length, { timeout: 15_000 })
        .toBe(0);
      metricsAfter2 = await sampleCdpMetrics(cdp);
    }
  }

  // Wait past X2T_WORKER_IDLE_TERMINATE_MS (5s) and preload cleanup delay.
  await expect
    .poll(() => page.workers().length, { timeout: 15_000 })
    .toBe(0);
  await expect
    .poll(() => inspectEditorState(page).then((s) => s.preloadCount), {
      timeout: 15_000,
    })
    .toBe(0);

  const metricsAfter6 = await sampleCdpMetrics(cdp);
  expect(metricsAfter2).not.toBeNull();
  expect(metricsAfter6.documents).toBeLessThanOrEqual(
    metricsAfter2!.documents + 4,
  );
  expect(metricsAfter6.jsHeapUsedSize).toBeLessThan(
    metricsAfter2!.jsHeapUsedSize + 80 * 1024 * 1024,
  );

  // Confirm x2t worker transparently re-initializes after being terminated.
  await uploadFile(
    page,
    path.join(process.cwd(), "tests/e2e/files/issue-47/default.docx"),
    "word",
  );
  const finalState = await inspectEditorState(page);
  expect(finalState.frameCount).toBe(1);
  expect(finalState.logCount).toBeLessThanOrEqual(300);
});

test("issue-54: closing multi-instance tabs releases EditorManager instances", async ({
  page,
}) => {
  test.setTimeout(120_000);

  await page.goto("/docs/demos/multi", { waitUntil: "domcontentloaded" });
  await waitForEditorFrame(page, "word");

  const getManagerCount = () =>
    page.evaluate(() => {
      const win = window as unknown as {
        editorManagerFactory?: { getAll: () => unknown[] };
      };
      return win.editorManagerFactory?.getAll().length ?? -1;
    });

  const initialCount = await getManagerCount();
  expect(initialCount).toBeGreaterThanOrEqual(1);

  await page.getByTitle("新建 Excel 标签页").click();
  await waitForEditorFrame(page, "cell");

  await page.getByTitle("新建 PPT 标签页").click();
  await waitForEditorFrame(page, "slide");

  await expect.poll(getManagerCount).toBe(initialCount + 2);

  await page.getByRole("button", { name: /^关闭 PPT/ }).click();
  await page.getByRole("button", { name: /^关闭 Excel/ }).click();

  await expect.poll(getManagerCount).toBe(initialCount);
});
