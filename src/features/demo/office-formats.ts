/** 单实例演示上传：Word / Excel / PPT 常见格式 */
export const OFFICE_UPLOAD_ACCEPT = [
  ".docx",
  ".doc",
  ".docm",
  ".odt",
  ".rtf",
  ".xlsx",
  ".xls",
  ".ods",
  ".csv",
  ".pptx",
  ".ppt",
  ".odp",
].join(",");

export function getFileExtension(fileName: string, fallback = "docx") {
  return fileName.split(".").pop()?.toLowerCase() || fallback;
}
