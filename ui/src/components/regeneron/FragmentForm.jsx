import { useEffect, useRef, useState } from "react";
import { dateLabel, downloadFile, jsonOptions, request, usedPages, API_BASE } from "../../lib/regeneronApi";
import ApplicationImportDialog from "./ApplicationImportDialog";
import SheetImportDialog from "./SheetImportDialog";

export default function FragmentForm({ card, onChange, editor }) {
  const { draft, change, flush, status, error: saveError } = editor;
  const [busy, setBusy] = useState("");
  const [error, setError] = useState("");
  const [notice, setNotice] = useState("");
  const [copiedField, setCopiedField] = useState("");
  const [sheetOpen, setSheetOpen] = useState(false);
  const [applicationOpen, setApplicationOpen] = useState(false);
  const [dragging, setDragging] = useState(false);
  const [attachments, setAttachments] = useState(null);
  const [attachmentError, setAttachmentError] = useState("");
  const [attachmentAttempt, setAttachmentAttempt] = useState(0);
  const uploadRef = useRef(null);
  const run = async (label, task) => { setBusy(label); setError(""); setNotice(""); try { await task(); } catch (err) { setError(err.message); } finally { setBusy(""); } };
  useEffect(() => {
    const controller = new AbortController();
    request(`/cards/${card.id}/attachments`, { signal: controller.signal }).then((r) => r.json()).then((data) => { setAttachments(data.attachments); setAttachmentError(""); }).catch((err) => { if (err.name !== "AbortError") setAttachmentError(err.message); });
    return () => controller.abort();
  }, [card.id, attachmentAttempt]);
  const upload = (file) => {
    if (!file || busy) return;
    void run("画像を保存中…", async () => {
      await flush();
      const form = new FormData(); form.append("file", file);
      onChange(await (await request(`/cards/${card.id}/banner`, { method: "POST", body: form })).json());
    });
  };
  const banners = card.banners || [];
  const pages = usedPages(card, draft.selected_pages);
  const mainPage = pages[0];
  const mapPages = banners.flatMap((banner, index) => banner.has_map ? [index] : []);
  const togglePage = (index) => {
    const next = pages.includes(index) ? pages.filter((page) => page !== index) : [...pages, index].sort((a, b) => a - b);
    if (next.length) change({ selected_pages: next });
  };
  const bannerUrl = (index) => `${API_BASE}/regeneron/cards/${card.id}/banners/${index}?v=${encodeURIComponent(banners[index].key)}`;
  const copy = (key, value) => {
    if (!value) return;
    navigator.clipboard.writeText(value).then(() => {
      setCopiedField(key);
      setTimeout(() => setCopiedField((current) => current === key ? "" : current), 1600);
    }).catch(() => setError("コピーできませんでした。"));
  };
  return <div className="rg-form">
    <section className="rg-section"><div className="rg-section__top"><h2>フラグメント設定</h2><div className="rg-section__actions"><button type="button" disabled={Boolean(busy) || attachments === null} onClick={() => setApplicationOpen(true)}>申請書から読込</button><button type="button" disabled={Boolean(busy)} onClick={() => setSheetOpen(true)}>スプレッドシートから読込</button></div></div>
      <div className="rg-autosave" role="status">{status === "saving" ? "自動保存中…" : status === "waiting" ? "変更を保存します…" : status === "error" ? "保存できませんでした" : "自動保存済み"}{status === "error" && <button type="button" onClick={() => { void flush().catch(() => { }); }}>再試行</button>}</div>
      <label className="rg-field">登録ステータス<select value={draft.registration_status} disabled={Boolean(busy)} onChange={(event) => change({ registration_status: event.target.value })}><option value="pending">未登録</option><option value="registered">登録済み</option><option value="hidden">非表示</option></select></label>
      {[["fragment_name", "フラグメント名"], ["linked_document", "Linked Document"], ["viewing_url", "参加登録URL"]].map(([key, label]) => <label className="rg-field" key={key}>{label}<span className="rg-input-row"><input aria-label={label} type={key === "viewing_url" ? "url" : "text"} value={draft[key]} disabled={Boolean(busy)} placeholder={key === "viewing_url" ? "https://…（リンク不要の場合は空欄）" : ""} onChange={(event) => change({ [key]: event.target.value })} /><button type="button" className={copiedField === key ? "is-copied" : ""} disabled={!draft[key]} onClick={() => copy(key, draft[key])} aria-label={`${label}をコピー`}>{copiedField === key ? "✓ コピー済み" : "コピー"}</button></span></label>)}
      {card.viewing_url_missing && !draft.viewing_url && <p className="rg-error">申請書のURLを読み取れませんでした。URLを確認してください。</p>}
      <label className="rg-pages"><input type="checkbox" checked={draft.include_button} onChange={(event) => change({ include_button: event.target.checked })} disabled={Boolean(busy)} /><span>参加登録ボタン（btn.png）を含める<small>オフにするとボタンなし版を生成します。バナーのリンクは維持します。</small></span></label>
      {draft.include_button && !draft.viewing_url && <p className="rg-help">参加登録URLが空欄の場合、ボタンは出力されません。</p>}
      {saveError && <p className="rg-error" role="alert">{saveError}</p>}
    </section>
    <section className="rg-section"><h2>バナー画像</h2><div className={`rg-banner${dragging ? " rg-banner--drag" : ""}`} onDragEnter={(event) => { event.preventDefault(); setDragging(true); }} onDragOver={(event) => event.preventDefault()} onDragLeave={(event) => { if (!event.currentTarget.contains(event.relatedTarget)) setDragging(false); }} onDrop={(event) => { event.preventDefault(); setDragging(false); upload(event.dataTransfer.files[0]); }}><button type="button" className="rg-banner__pick" disabled={Boolean(busy)} onClick={() => uploadRef.current.click()}>{banners.length ? <><img src={bannerUrl(mainPage)} alt="バナー画像" /><span className="rg-banner__replace">{dragging ? "ここにドロップして差し替え" : "クリックで差し替え"}</span></> : <span>PDF・画像をドロップ<br />またはクリックして選択</span>}</button></div><input ref={uploadRef} type="file" accept=".pdf,.png,.jpg,.jpeg,.webp" hidden onChange={(event) => { upload(event.target.files[0]); event.target.value = ""; }} />
      {card.sources?.length > 0 && <label className="rg-field">メール添付PDF<select value={card.source_key || ""} disabled={Boolean(busy)} onChange={(event) => { const source_key = event.target.value; if (source_key) void run("PDFを変換中…", async () => { await flush(); onChange(await (await request(`/cards/${card.id}/source`, jsonOptions("POST", { source_key }))).json()); }); }}><option value="">PDFを選択</option>{card.sources.map((source) => <option key={source.key} value={source.key}>{source.filename}</option>)}</select></label>}
      {mapPages.length > 0 && <p className="rg-map-note" role="note">🗺 {mapPages.map((index) => `${index + 1}ページ目`).join("・")}に地図があるようです{mapPages.some((index) => pages.includes(index)) ? "（バナーに含まれています）" : ""}</p>}
      {banners.length > 1 && <><p className="rg-help">バナーにするページを選んでください（複数選択可・ページ順に banner、banner2…）</p><div className="rg-thumbs">{banners.map((banner, index) => <button key={banner.key} type="button" className={`rg-thumb${pages.includes(index) ? " is-selected" : ""}`} aria-pressed={pages.includes(index)} disabled={Boolean(busy)} onClick={() => togglePage(index)}><img src={bannerUrl(index)} alt={`${index + 1}ページ目`} loading="lazy" /><span>{pages.includes(index) ? `✓ ${pages.indexOf(index) === 0 ? "banner" : `banner${pages.indexOf(index) + 1}`}` : `${index + 1}ページ`}</span>{banner.has_map && <em>地図あり</em>}</button>)}</div></>}
      <p className="rg-help">{banners.length}ページ中 {pages.length}ページを使用</p>
    </section>
    <section className="rg-section"><h2>メールの添付ファイル</h2><p className="rg-help">同じメールスレッドの添付を受信日時順に表示しています。</p>{attachmentError ? <p className="rg-error" role="alert">{attachmentError} <button type="button" onClick={() => setAttachmentAttempt((n) => n + 1)}>再試行</button></p> : attachments === null ? <p role="status">添付ファイルを確認中…</p> : attachments.length ? <div className="rg-attachments">{attachments.map((item) => <button key={item.id} type="button" disabled={Boolean(busy)} onClick={() => { void run("添付をダウンロード中…", () => downloadFile(`/cards/${card.id}/attachments/${item.id}`, item.filename)); }}><span>{item.filename}</span><small>{dateLabel(item.received_at)} · {Math.max(1, Math.round(item.size / 1024))}KB ↓</small></button>)}</div> : <p>添付ファイルはありません。</p>}</section>
    {error && <p className="rg-error rg-alert" role="alert">{error}</p>}
    <div className="rg-editor-download"><button type="button" className="rg-download" disabled={Boolean(busy) || !card.banners?.length} onClick={() => { void run("ZIPを生成中…", async () => { await flush(); await downloadFile(`/cards/${card.id}/download`, `${draft.fragment_name}.zip`); setNotice("ZIPをダウンロードしました"); }); }}>↓ ZIPダウンロード</button><span role="status">{busy || notice}</span></div>
    {applicationOpen && <ApplicationImportDialog cardId={card.id} attachments={attachments} draft={draft} onClose={() => setApplicationOpen(false)} onApply={async (values) => { change(values); await flush(); }} />}
    {sheetOpen && <SheetImportDialog draft={draft} onClose={() => setSheetOpen(false)} onApply={async (values) => { change(values); await flush(); }} />}
  </div>;
}
