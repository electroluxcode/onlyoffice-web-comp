/**
 * @description x2t 主线程代理，将重型文档转换转交给 Web Worker，避免阻塞界面线程。
 */

import { X2tConvertParams, X2tConvertResult } from "./types";
import { getStaticResource, resolveSiteUrl, type StaticResource } from "../../const";
import type { EditorLogger } from "./logger";

const X2T_WORKER_IDLE_TERMINATE_MS = 5_000;
const X2T_WORKER_MAX_CONVERSIONS = 3;
const X2T_WASM_HEAP_RECYCLE_THRESHOLD_BYTES = 320 * 1024 * 1024;

interface WorkerMeta {
  wasmHeapBytes?: number;
  usedPdfFonts?: boolean;
}

interface WorkerCallResult<T> {
  payload: T;
  meta?: WorkerMeta;
}

interface PendingMessage {
  resolve: (value: WorkerCallResult<any>) => void;
  reject: (error: Error) => void;
  logger?: EditorLogger;
}

interface WorkerResponse {
  id: number;
  type: string;
  payload?: any;
  meta?: WorkerMeta;
  error?: string;
  errorDetails?: unknown;
}

interface QueuedConvertTask {
  params: X2tConvertParams;
  logger?: EditorLogger;
  resolve: (value: X2tConvertResult) => void;
  reject: (error: Error) => void;
}

export class X2tConverter {
  private worker: Worker | null = null;
  private initPromise: Promise<void> | null = null;
  private messageId = 0;
  private pendingMessages = new Map<number, PendingMessage>();
  private taskQueue: QueuedConvertTask[] = [];
  private isProcessing = false;
  private conversionsInWorker = 0;
  private idleTimer: ReturnType<typeof setTimeout> | null = null;
  private resourceKey = "";

  private getWorkerStaticResource(): StaticResource {
    const staticResource = getStaticResource();
    if (typeof window === "undefined") {
      return staticResource;
    }

    const origin = window.location.origin;
    return {
      ...staticResource,
      version: { ...staticResource.version },
      onlyoffice: { ...staticResource.onlyoffice },
      x2t: {
        ...staticResource.x2t,
        root: resolveSiteUrl(origin, staticResource.x2t.root),
        script: resolveSiteUrl(origin, staticResource.x2t.script),
        wasm: resolveSiteUrl(origin, staticResource.x2t.wasm),
        pdfFonts: {
          root: resolveSiteUrl(origin, staticResource.x2t.pdfFonts.root),
          default: resolveSiteUrl(origin, staticResource.x2t.pdfFonts.default),
        },
        sdkFonts: {
          root: resolveSiteUrl(origin, staticResource.x2t.sdkFonts.root),
          catalog: resolveSiteUrl(origin, staticResource.x2t.sdkFonts.catalog),
          convertedRoot: resolveSiteUrl(
            origin,
            staticResource.x2t.sdkFonts.convertedRoot,
          ),
        },
      },
    };
  }

  /**
   * @description 生成递增的 worker 消息 ID。
   */
  private getNextId(): number {
    return ++this.messageId;
  }

  private clearIdleTimer(): void {
    if (this.idleTimer !== null) {
      clearTimeout(this.idleTimer);
      this.idleTimer = null;
    }
  }

  private scheduleIdleTerminate(): void {
    this.clearIdleTimer();
    if (!this.worker) {
      return;
    }
    this.idleTimer = setTimeout(() => {
      this.idleTimer = null;
      this.releaseIfIdle();
    }, X2T_WORKER_IDLE_TERMINATE_MS);
  }

  private logRaw(
    logger: EditorLogger | undefined,
    level: "log" | "error",
    message: string,
    consoleArgs: unknown[],
  ) {
    if (logger) {
      logger.raw(level, "worker", message, consoleArgs);
      return;
    }
    console[level](...consoleArgs);
  }

  /**
   * @description 向 worker 发送请求并等待对应响应。
   */
  private sendMessage<T>(
    type: string,
    payload?: any,
    logger?: EditorLogger,
  ): Promise<WorkerCallResult<T>> {
    return new Promise((resolve, reject) => {
      if (!this.worker) {
        reject(new Error("Worker not initialized"));
        return;
      }

      const id = this.getNextId();
      this.pendingMessages.set(id, { resolve, reject, logger });

      /**
       * @description 转换请求携带的所有克隆 ArrayBuffer 使用 Transferable，减少主线程复制开销。
       */
      if (type === "convert" && payload) {
        const transferables = new Set<Transferable>();
        const collectBuffer = (value: unknown) => {
          if (value instanceof ArrayBuffer) {
            transferables.add(value);
          } else if (
            ArrayBuffer.isView(value) &&
            value.buffer instanceof ArrayBuffer
          ) {
            transferables.add(value.buffer);
          }
        };
        collectBuffer(payload.data);
        collectBuffer(payload.pdfBin);
        for (const map of [payload.media, payload.fonts, payload.themes]) {
          if (map && typeof map === "object") {
            Object.values(map).forEach(collectBuffer);
          }
        }
        this.worker.postMessage(
          { id, type, payload },
          Array.from(transferables),
        );
      } else {
        this.worker.postMessage({ id, type, payload });
      }
    });
  }

  /**
   * @description 处理 worker 返回的响应消息。
   */
  private handleWorkerMessage = (event: MessageEvent<WorkerResponse>) => {
    const { id, type, payload, meta, error, errorDetails } = event.data;

    if (type === "ready") {
      this.logRaw(undefined, "log", "worker ready", [
        "[X2tConverter] Worker ready",
      ]);
      return;
    }

    const pending = this.pendingMessages.get(id);
    if (!pending) return;

    this.pendingMessages.delete(id);

    if (type === "error") {
      const errorMessage = error || "Unknown worker error";
      const details =
        errorDetails && typeof errorDetails === "object"
          ? { message: errorMessage, ...errorDetails }
          : { message: errorMessage };
      if (pending.logger) {
        pending.logger.error("worker", "worker request failed", details);
      } else {
        console.error("[X2tConverter] Worker request failed:", details);
      }
      pending.reject(new Error(errorMessage));
    } else {
      pending.resolve({ payload, meta });
    }
  };

  /**
   * @description 处理 worker 运行错误，让所有等待中的请求失败并销毁损坏的 worker。
   */
  private handleWorkerError = (error: ErrorEvent) => {
    const firstLogger = this.pendingMessages.values().next().value?.logger;
    this.logRaw(firstLogger, "error", "worker error", [
      "[X2tConverter] Worker error:",
      error.message || error,
    ]);

    for (const [id, pending] of this.pendingMessages) {
      pending.reject(new Error(`Worker error: ${error.message}`));
      this.pendingMessages.delete(id);
    }

    this.terminateWorkerOnly(firstLogger);
  };

  /**
   * @description 初始化 x2t worker；重复调用会复用同一个初始化 Promise。
   */
  public init(logger?: EditorLogger): Promise<void> {
    if (this.initPromise) {
      return this.initPromise;
    }

    this.initPromise = new Promise<void>((resolve, reject) => {
      try {
        /**
         * @description 使用 Next.js 可识别的 URL 语法创建 module worker。
         */
        this.worker = new Worker(new URL("./x2t.worker.ts", import.meta.url), {
          type: "module",
        });

        this.worker.onmessage = this.handleWorkerMessage;
        this.worker.onerror = this.handleWorkerError;
        this.conversionsInWorker = 0;

        this.logRaw(logger, "log", "worker created", [
          "[X2tConverter] Worker created",
        ]);
        resolve();
      } catch (err) {
        this.initPromise = null;
        reject(err);
      }
    });

    return this.initPromise;
  }

  /**
   * @description 将文档从一种格式转换为另一种格式（通过 FIFO 队列串行执行，避免 /working 冲突）。
   */
  public convert(
    params: X2tConvertParams,
    logger?: EditorLogger,
  ): Promise<X2tConvertResult> {
    this.clearIdleTimer();
    return new Promise<X2tConvertResult>((resolve, reject) => {
      this.taskQueue.push({ params, logger, resolve, reject });
      void this.processQueue();
    });
  }

  private async processQueue(): Promise<void> {
    if (this.isProcessing) {
      return;
    }

    this.isProcessing = true;
    try {
      while (this.taskQueue.length > 0) {
        const task = this.taskQueue.shift()!;
        const {
          data,
          fileFrom,
          fileTo,
          formatFrom,
          formatTo,
          media,
          pdfBin,
          fonts,
          fontAliases,
          fontExportAliases,
          themes,
          csvEncoding,
          csvDelimiter,
          csvDelimiterChar,
        } = task.params;

        let failed = false;
        let meta: WorkerMeta | undefined;

        try {
          const staticResource = this.getWorkerStaticResource();
          const resourceKey = JSON.stringify(staticResource.x2t);
          if (
            this.worker &&
            this.resourceKey &&
            this.resourceKey !== resourceKey
          ) {
            this.terminateWorkerOnly(task.logger);
          }
          this.resourceKey = resourceKey;

          await this.init(task.logger);

          const cloneMap = (map?: { [key: string]: Uint8Array }) => {
            if (!map) return undefined;
            return Object.fromEntries(
              Object.entries(map).map(([key, value]) => [key, value.slice(0)]),
            );
          };

          /**
           * @description 发送给 worker 前复制数据，避免转移原始调用方持有的 ArrayBuffer。
           */
          const dataClone = data.slice(0);

          const payload = {
            data: dataClone,
            fileFrom,
            fileTo,
            formatFrom,
            formatTo,
            media: cloneMap(media),
            pdfBin: pdfBin?.slice(0),
            fonts: cloneMap(fonts),
            fontAliases,
            fontExportAliases,
            themes: cloneMap(themes),
            csvEncoding,
            csvDelimiter,
            csvDelimiterChar,
            staticResource,
          };
          task.logger?.worker("convert", {
            fileFrom,
            fileTo,
            formatFrom,
            formatTo,
          });
          this.conversionsInWorker += 1;
          const response = await this.sendMessage<X2tConvertResult>(
            "convert",
            payload,
            task.logger,
          );
          meta = response.meta;
          task.resolve(response.payload);
        } catch (error) {
          failed = true;
          task.reject(
            error instanceof Error ? error : new Error(String(error)),
          );
        }

        const shouldRecycle =
          failed ||
          Boolean(meta?.usedPdfFonts) ||
          (meta?.wasmHeapBytes ?? 0) >= X2T_WASM_HEAP_RECYCLE_THRESHOLD_BYTES ||
          this.conversionsInWorker >= X2T_WORKER_MAX_CONVERSIONS;
        if (shouldRecycle && this.worker) {
          this.terminateWorkerOnly(task.logger);
        }
      }
    } finally {
      this.isProcessing = false;
      if (this.worker && this.taskQueue.length === 0) {
        this.scheduleIdleTerminate();
      }
    }
  }

  private terminateWorkerOnly(logger?: EditorLogger): void {
    if (!this.worker) {
      this.initPromise = null;
      this.conversionsInWorker = 0;
      this.resourceKey = "";
      return;
    }

    for (const [id, pending] of this.pendingMessages) {
      pending.reject(new Error("Worker terminated"));
      this.pendingMessages.delete(id);
    }

    this.worker.terminate();
    this.worker = null;
    this.initPromise = null;
    this.conversionsInWorker = 0;
    this.resourceKey = "";
    this.logRaw(logger, "log", "worker terminated", [
      "[X2tConverter] Worker terminated",
    ]);
  }

  /**
   * @description 空闲时主动释放 x2t worker，回收 WASM 堆与字体缓存内存。
   */
  public releaseIfIdle(logger?: EditorLogger): void {
    if (
      !this.isProcessing &&
      this.taskQueue.length === 0 &&
      this.pendingMessages.size === 0
    ) {
      this.clearIdleTimer();
      this.terminateWorkerOnly(logger);
    }
  }

  /**
   * @description 终止 worker 并释放关联资源。
   */
  public terminate(logger?: EditorLogger): void {
    this.clearIdleTimer();
    if (this.taskQueue.length > 0) {
      const queued = this.taskQueue.splice(0);
      for (const task of queued) {
        task.reject(new Error("Worker terminated"));
      }
    }
    this.terminateWorkerOnly(logger);
  }

  /**
   * @description 判断 worker 是否已经初始化。
   */
  public get isInitialized(): boolean {
    return this.worker !== null && this.initPromise !== null;
  }
}

/** @description 浏览器端 Office 格式转换器。 */
export const converter = new X2tConverter();
