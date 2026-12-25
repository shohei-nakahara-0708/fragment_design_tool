// Helpers for the slide ZIP pages (names follow the API: "<Presentation ID>_<001>").
const API_BASE = import.meta.env.VITE_API_BASE || "";

export function formatSize(bytes) {
  if (!bytes) return "-";
  const kb = bytes / 1024;
  if (kb < 1024) return `${kb.toFixed(1)} KB`;
  return `${(kb / 1024).toFixed(1)} MB`;
}

export function errorMessage(payload, fallback) {
  if (!payload) return fallback;
  if (typeof payload === "string") return payload;
  if (typeof payload.detail === "string") return payload.detail;
  return fallback;
}

export function normalizePresentationId(value) {
  return String(value || "")
    .trim()
    .replace(/\.zip$/i, "")
    .replace(/[^A-Za-z0-9._-]+/g, "_")
    .replace(/^[._-]+|[._-]+$/g, "");
}

export function slideZipBaseName(presentationId, slideNumber) {
  const safeId = normalizePresentationId(presentationId) || "PresentationId";
  return `${safeId}_${String(slideNumber || 1).padStart(3, "0")}`;
}

export function downloadUrl(value) {
  if (!value) return "";
  if (/^https?:\/\//i.test(value)) return value;
  return `${API_BASE}${value}`;
}

export function fileKey(file) {
  return `${file.name}:${file.size}:${file.lastModified}`;
}

function normalizeCsvName(value) {
  return String(value || "")
    .replace(/^\uFEFF/, "")
    .trim()
    .replace(/\.zip$/i, "");
}

function parseCsvRows(text) {
  const rows = [];
  let row = [];
  let field = "";
  let inQuotes = false;

  for (let index = 0; index < text.length; index += 1) {
    const char = text[index];
    const next = text[index + 1];

    if (char === '"') {
      if (inQuotes && next === '"') {
        field += '"';
        index += 1;
      } else {
        inQuotes = !inQuotes;
      }
      continue;
    }
    if (char === "," && !inQuotes) {
      row.push(field);
      field = "";
      continue;
    }
    if ((char === "\n" || char === "\r") && !inQuotes) {
      if (char === "\r" && next === "\n") index += 1;
      row.push(field);
      rows.push(row);
      row = [];
      field = "";
      continue;
    }
    field += char;
  }

  row.push(field);
  rows.push(row);
  return rows.filter((items) => items.some((item) => String(item || "").trim()));
}

// The Name column of a Veeva CSV, without ".zip".
export function readCsvNames(text) {
  const rows = parseCsvRows(text);
  if (rows[0]?.[0]?.trim().toLowerCase().startsWith("sep=")) rows.shift();
  if (!rows.length) throw new Error("CSVにヘッダー行がありません。");

  const headers = rows[0].map((header) => normalizeCsvName(header).toLowerCase());
  const nameIndex = headers.indexOf("name");
  if (nameIndex < 0) throw new Error("CSVにName列がありません。");

  return rows
    .slice(1)
    .map((row) => normalizeCsvName(row[nameIndex]))
    .filter(Boolean);
}
