export type EditorLogLevel = "log" | "info" | "warn" | "error";

export type EditorLogCategory = "socket" | "download" | "worker" | "operation";

export type EditorLogEntry = {
  id: number;
  time: string;
  level: EditorLogLevel;
  category: EditorLogCategory;
  message: string;
  details: unknown[];
};

type ConsoleMethod = (...args: unknown[]) => void;

const DEFAULT_MAX_LOG_ENTRIES = 300;
const MAX_LOG_STRING_LENGTH = 2048;
const MAX_LOG_ARRAY_ITEMS = 20;
const MAX_LOG_OBJECT_KEYS = 20;
const MAX_LOG_DEPTH = 3;

function sanitizeLogValue(
  value: unknown,
  depth = 0,
  seen = new WeakSet<object>(),
): unknown {
  if (value == null || typeof value === "number" || typeof value === "boolean") {
    return value;
  }
  if (typeof value === "string") {
    return value.length > MAX_LOG_STRING_LENGTH
      ? `${value.slice(0, 256)}... (${value.length} chars)`
      : value;
  }
  if (typeof value === "function") {
    return `[Function ${value.name || "anonymous"}]`;
  }
  if (typeof value !== "object") {
    return String(value);
  }
  const tag = Object.prototype.toString.call(value);
  if (value instanceof ArrayBuffer || tag === "[object ArrayBuffer]") {
    return `[ArrayBuffer ${(value as ArrayBuffer).byteLength} bytes]`;
  }
  if (ArrayBuffer.isView(value)) {
    return `[${value.constructor?.name || "TypedArray"} ${value.byteLength} bytes]`;
  }
  if (
    (typeof Blob !== "undefined" && value instanceof Blob) ||
    tag === "[object Blob]" ||
    tag === "[object File]"
  ) {
    return `[Blob ${(value as Blob).size} bytes]`;
  }
  const record = value as Record<string, unknown>;
  if (
    value instanceof Error ||
    (typeof record.message === "string" &&
      typeof record.name === "string" &&
      typeof record.stack === "string")
  ) {
    return {
      name: String(record.name),
      message: sanitizeLogValue(record.message, depth + 1, seen),
    };
  }
  if (
    record.window === value ||
    (typeof record.nodeType === "number" &&
      typeof record.nodeName === "string") ||
    (typeof window !== "undefined" &&
      (value === window ||
        (typeof Node !== "undefined" && value instanceof Node)))
  ) {
    return "[DOMObject]";
  }
  if (
    value.constructor?.name === "MockSocket" ||
    ("server" in record && "_clientEmitter" in record)
  ) {
    return `[MockSocket ${String(record.id ?? "")}]`;
  }
  if (seen.has(value)) {
    return "[Circular]";
  }
  if (depth >= MAX_LOG_DEPTH) {
    return Array.isArray(value) ? `[Array(${value.length})]` : "[Object]";
  }
  seen.add(value);
  if (Array.isArray(value)) {
    const items: unknown[] = [];
    const limit = Math.min(value.length, MAX_LOG_ARRAY_ITEMS);
    for (let i = 0; i < limit; i += 1) {
      items.push(sanitizeLogValue(value[i], depth + 1, seen));
    }
    if (value.length > MAX_LOG_ARRAY_ITEMS) {
      items.push(`... (${value.length - MAX_LOG_ARRAY_ITEMS} more)`);
    }
    return items;
  }
  const keys = Object.keys(record);
  const result: Record<string, unknown> = {};
  for (const key of keys.slice(0, MAX_LOG_OBJECT_KEYS)) {
    result[key] = sanitizeLogValue(record[key], depth + 1, seen);
  }
  if (keys.length > MAX_LOG_OBJECT_KEYS) {
    result._truncatedKeys = keys.length - MAX_LOG_OBJECT_KEYS;
  }
  return result;
}

export class EditorLogger {
  private entries: EditorLogEntry[] = [];
  private nextId = 1;

  constructor(
    private readonly editorId: string,
    private readonly maxEntries = DEFAULT_MAX_LOG_ENTRIES,
  ) {}

  private getConsoleMethod(level: EditorLogLevel): ConsoleMethod {
    return console[level] ?? console.log;
  }

  private write(
    level: EditorLogLevel,
    category: EditorLogCategory,
    message: string,
    details: unknown[],
    consoleArgs?: unknown[],
  ) {
    const sanitizedDetails = details.map((detail) => sanitizeLogValue(detail));
    const entry: EditorLogEntry = {
      id: this.nextId++,
      time: new Date().toISOString(),
      level,
      category,
      message,
      details: sanitizedDetails,
    };
    this.entries.push(entry);
    if (this.entries.length > this.maxEntries) {
      this.entries.splice(0, this.entries.length - this.maxEntries);
    }

    const safeConsoleArgs = (
      consoleArgs ?? [
        `[OnlyOffice:${this.editorId}] [${category}] ${message}`,
        ...details,
      ]
    ).map((arg) => sanitizeLogValue(arg));

    this.getConsoleMethod(level)(...safeConsoleArgs);
  }

  log(category: EditorLogCategory, message: string, ...details: unknown[]) {
    this.write("log", category, message, details);
  }

  info(category: EditorLogCategory, message: string, ...details: unknown[]) {
    this.write("info", category, message, details);
  }

  warn(category: EditorLogCategory, message: string, ...details: unknown[]) {
    this.write("warn", category, message, details);
  }

  error(category: EditorLogCategory, message: string, ...details: unknown[]) {
    this.write("error", category, message, details);
  }

  raw(
    level: EditorLogLevel,
    category: EditorLogCategory,
    message: string,
    consoleArgs: unknown[],
    ...details: unknown[]
  ) {
    this.write(
      level,
      category,
      message,
      details.length > 0 ? details : consoleArgs,
      consoleArgs,
    );
  }

  socket(message: string, ...details: unknown[]) {
    this.log("socket", message, ...details);
  }

  download(message: string, ...details: unknown[]) {
    this.log("download", message, ...details);
  }

  worker(message: string, ...details: unknown[]) {
    this.log("worker", message, ...details);
  }

  operation(message: string, ...details: unknown[]) {
    this.log("operation", message, ...details);
  }

  getEntries() {
    return [...this.entries];
  }

  clear() {
    this.entries = [];
  }

  print() {
    const title = `[OnlyOffice:${this.editorId}] editor logs (${this.entries.length})`;
    if (typeof console.groupCollapsed === "function") {
      console.groupCollapsed(title);
      const rows = this.entries.map(({ id, time, level, category, message }) => ({
        id,
        time,
        level,
        category,
        message,
      }));
      if (typeof console.table === "function") {
        console.table(rows);
      } else {
        console.log(rows);
      }
      this.entries.forEach((entry) => {
        this.getConsoleMethod(entry.level)(
          `#${entry.id} ${entry.time} [${entry.category}] ${entry.message}`,
          ...entry.details,
        );
      });
      console.groupEnd();
      return;
    }

    console.log(title, this.getEntries());
  }
}
