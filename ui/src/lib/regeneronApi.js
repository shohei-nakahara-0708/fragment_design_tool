export const API_BASE = import.meta.env.VITE_API_BASE || "";
export const EDITABLE_FIELDS = ["fragment_name", "linked_document", "viewing_url", "selected_pages", "include_button", "registration_status"];
export function selectedPages(card) {
  // Cards saved before page selection used the all_pages switch.
  return card.selected_pages ?? (card.all_pages ? (card.banners || []).map((_, index) => index) : [0]);
}
export function usedPages(card, pages = selectedPages(card)) {
  // Mirrors the API: out-of-range pages are ignored and page 1 is the fallback.
  const valid = [...new Set(pages)].filter((index) => index >= 0 && index < (card.banners?.length || 0)).sort((a, b) => a - b);
  return valid.length ? valid : [0];
}
export function editable(card) {
  return { fragment_name: card.fragment_name || "", linked_document: card.linked_document || "", viewing_url: card.viewing_url || "", selected_pages: selectedPages(card), include_button: card.include_button ?? true, registration_status: card.registration_status || "pending" };
}
export const same = (a, b) => JSON.stringify(a) === JSON.stringify(b);
export function dateLabel(value) {
  return value ? new Date(value).toLocaleString("ja-JP", { month: "numeric", day: "numeric", hour: "2-digit", minute: "2-digit" }) : "";
}
export async function request(path, options = {}) {
  const response = await fetch(`${API_BASE}/regeneron${path}`, options);
  if (!response.ok) {
    const data = await response.json().catch(() => ({}));
    throw new Error(typeof data.detail === "string" ? data.detail : `処理に失敗しました (${response.status})`);
  }
  return response;
}
export const jsonOptions = (method, data, extra = {}) => ({ method, headers: { "Content-Type": "application/json" }, body: JSON.stringify(data), ...extra });
export async function downloadFile(path, fallback, options) {
  const response = await request(path, options);
  const blob = await response.blob();
  const url = URL.createObjectURL(blob);
  const anchor = document.createElement("a");
  const encoded = response.headers.get("Content-Disposition")?.match(/filename\*=UTF-8''(.+)/)?.[1];
  anchor.href = url; anchor.download = encoded ? decodeURIComponent(encoded) : fallback;
  document.body.appendChild(anchor); anchor.click(); anchor.remove();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}
