export type DelimitedCellValue = string | number | boolean | null;

const NUMERIC_RE = /^[+-]?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?$/;
const LEADING_ZERO_INT_RE = /^[+-]?0\d+$/;

function coerceDelimitedCell(raw: string, wasQuoted: boolean): DelimitedCellValue {
  if (raw === "") {
    return wasQuoted ? "" : null;
  }
  if (wasQuoted) {
    return raw;
  }
  const trimmed = raw.trim();
  if (trimmed === "") {
    return null;
  }
  const lower = trimmed.toLowerCase();
  if (lower === "true") return true;
  if (lower === "false") return false;
  if (NUMERIC_RE.test(trimmed) && !LEADING_ZERO_INT_RE.test(trimmed)) {
    const num = Number(trimmed);
    if (Number.isFinite(num)) {
      return num;
    }
  }
  return trimmed;
}

/**
 * RFC 4180 compliant CSV/TSV parser with UTF-8 BOM stripping and scalar coercion.
 * Replaces legacy SheetJS (`xlsx@0.18.5`) to eliminate CVE-2023-30533 and CVE-2024-22363.
 */
export function parseDelimitedText(
  input: string,
  delimiter: "," | "\t" = ","
): DelimitedCellValue[][] {
  const text = input.replace(/^\uFEFF/, "");
  if (!text) return [];

  const rows: DelimitedCellValue[][] = [];
  let row: DelimitedCellValue[] = [];
  let field = "";
  let inQuotes = false;
  let wasQuoted = false;

  for (let i = 0; i < text.length; i += 1) {
    const ch = text[i];

    if (inQuotes) {
      if (ch === '"') {
        if (text[i + 1] === '"') {
          field += '"';
          i += 1;
        } else {
          inQuotes = false;
        }
      } else {
        field += ch;
      }
      continue;
    }

    if (ch === '"' && field === "") {
      inQuotes = true;
      wasQuoted = true;
      continue;
    }

    if (ch === delimiter) {
      row.push(coerceDelimitedCell(field, wasQuoted));
      field = "";
      wasQuoted = false;
      continue;
    }

    if (ch === "\r" || ch === "\n") {
      if (ch === "\r" && text[i + 1] === "\n") {
        i += 1;
      }
      row.push(coerceDelimitedCell(field, wasQuoted));
      rows.push(row);
      row = [];
      field = "";
      wasQuoted = false;
      continue;
    }

    field += ch;
  }

  if (field !== "" || wasQuoted || row.length > 0) {
    row.push(coerceDelimitedCell(field, wasQuoted));
    rows.push(row);
  }

  return rows;
}

export const LEGACY_XLS_UNSUPPORTED_MSG =
  "出于供应链安全考量已移除存在高危漏洞的旧版 .xls (Excel 97-2003) 解析器，请先将文件另存为 .xlsx 或 .csv/.tsv 格式后导入。";
