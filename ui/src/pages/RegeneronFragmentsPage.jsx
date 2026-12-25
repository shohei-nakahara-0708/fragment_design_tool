import { useCallback, useEffect, useRef, useState } from "react";
import { Link } from "react-router-dom";
import { API_BASE, dateLabel, downloadFile, jsonOptions, request, usedPages } from "../lib/regeneronApi";
import "../styles/regeneron.css";

const statusOptions = [["pending", "未登録"], ["registered", "登録済み"], ["hidden", "非表示"]];
const cardStatus = (card) => card.registration_status || "pending";

function FragmentCard({ card, selected, onSelect, onStatusChange }) {
  const [notice, setNotice] = useState("");
  const [copiedField, setCopiedField] = useState("");
  const [downloading, setDownloading] = useState(false);
  const [savingStatus, setSavingStatus] = useState(false);
  const copy = (key, label, value) => {
    if (!value) return;
    navigator.clipboard.writeText(value).then(() => {
      setCopiedField(key); setNotice("");
      setTimeout(() => setCopiedField((current) => current === key ? "" : current), 1600);
    }).catch(() => setNotice("コピーできませんでした"));
  };
  const firstPage = usedPages(card)[0];
  return <article className="rg-card" aria-label={card.fragment_name}>
    <header className="rg-card__header"><div className="rg-card__select"><label><input type="checkbox" checked={selected} onChange={(event) => onSelect(event.target.checked)} /><span>選択</span></label><select aria-label="登録ステータス" value={cardStatus(card)} disabled={savingStatus} onChange={async (event) => { const value = event.target.value; setSavingStatus(true); setNotice(""); try { await onStatusChange(value); } catch (err) { setNotice(err.message); } finally { setSavingStatus(false); } }}>{statusOptions.map(([value, label]) => <option key={value} value={value}>{label}</option>)}</select></div><span className="rg-card__eyebrow">受信メール <time dateTime={card.received_at}>{dateLabel(card.received_at)}</time></span><a className="rg-subject" href={`https://mail.google.com/mail/u/0/#all/${encodeURIComponent(card.thread_id)}`} target="_blank" rel="noreferrer">{card.subject} ↗</a></header>
    <div className="rg-card__body">
      <Link className="rg-card-preview" to={`/regeneron-fragments/${card.id}`}>{card.banners?.length ? <img src={`${API_BASE}/regeneron/cards/${card.id}/banners/${firstPage}?v=${encodeURIComponent(card.banners[firstPage].key)}`} alt="バナー画像" loading="lazy" /> : <span>バナー画像を追加</span>}</Link>
      <div className="rg-summary-field"><span>フラグメント名</span><div className="rg-summary-copy"><strong title={card.fragment_name}>{card.fragment_name}</strong><button type="button" className={copiedField === "fragment_name" ? "is-copied" : ""} onClick={() => copy("fragment_name", "フラグメント名", card.fragment_name)}>{copiedField === "fragment_name" ? "✓ コピー済み" : "コピー"}</button></div></div>
      <div className="rg-summary-field"><span>Linked Document</span><div className="rg-summary-copy"><strong title={card.linked_document || "未設定"}>{card.linked_document || "未設定"}</strong><button type="button" className={copiedField === "linked_document" ? "is-copied" : ""} disabled={!card.linked_document} onClick={() => copy("linked_document", "Linked Document", card.linked_document)}>{copiedField === "linked_document" ? "✓ コピー済み" : "コピー"}</button></div></div>
      <p className="rg-help">{card.include_button !== false && card.viewing_url ? "ボタンあり" : "ボタンなし"} · {`PDFの${usedPages(card).map((index) => index + 1).join("・")}ページ目`}{card.banners?.some((banner) => banner.has_map) ? " · 🗺 地図あり" : ""}</p>
      <div className="rg-card__actions"><Link className="rg-open-editor" to={`/regeneron-fragments/${card.id}`}>編集・プレビュー</Link><button type="button" className="rg-card-download" disabled={downloading || !card.banners?.length} onClick={async () => { setDownloading(true); setNotice(""); try { await downloadFile(`/cards/${card.id}/download`, `${card.fragment_name}.zip`); setNotice("ZIPをダウンロードしました"); } catch (err) { setNotice(err.message); } finally { setDownloading(false); } }}>{downloading ? "生成中…" : "ZIPダウンロード"}</button></div>
      <span className="rg-card__notice" role="status">{notice}</span>
    </div>
  </article>;
}

export default function RegeneronFragmentsPage() {
  const [cards, setCards] = useState([]);
  const [sync, setSync] = useState(null);
  const [loading, setLoading] = useState(true);
  const [syncing, setSyncing] = useState(false);
  const dismissError = async (messageId) => {
    if (!window.confirm("このメールは今後取り込みません（再試行もしません）。表示を消しますか？")) return;
    try { setSync(await (await request(`/sync/errors/${encodeURIComponent(messageId)}/dismiss`, { method: "POST" })).json()); }
    catch (err) { setError(err.message); }
  };
  const [error, setError] = useState("");
  const [search, setSearch] = useState("");
  const [statusFilter, setStatusFilter] = useState("pending");
  const [selected, setSelected] = useState(() => new Set());
  const [batchBusy, setBatchBusy] = useState(false);
  const [batchStatus, setBatchStatus] = useState("registered");
  const [statusBatchBusy, setStatusBatchBusy] = useState(false);
  const alive = useRef(true);
  const load = useCallback(async () => {
    try {
      const data = await (await request("/cards")).json();
      if (!alive.current) return;
      setCards(data.cards); setSync(data.sync); setError("");
    } catch (err) { if (alive.current) setError(err.message); }
    finally { if (alive.current) setLoading(false); }
  }, []);
  useEffect(() => {
    alive.current = true;
    const initial = setTimeout(load, 0);
    const timer = setInterval(load, 15000);
    return () => { alive.current = false; clearTimeout(initial); clearInterval(timer); };
  }, [load]);
  const syncNow = async () => {
    setSyncing(true); setError("");
    try { await request("/sync", { method: "POST" }); await load(); }
    catch (err) { setError(err.message); } finally { setSyncing(false); }
  };
  const query = search.trim().toLocaleLowerCase();
  const searched = cards.filter((card) => [card.fragment_name, card.linked_document, card.subject].some((value) => value.toLocaleLowerCase().includes(query)));
  const filtered = searched.filter((card) => statusFilter === "all" || cardStatus(card) === statusFilter);
  const selectable = filtered;
  const selectedCards = cards.filter((card) => selected.has(card.id));
  const downloadableSelected = selectedCards.filter((card) => card.banners?.length);
  const counts = Object.fromEntries(statusOptions.map(([value]) => [value, cards.filter((card) => cardStatus(card) === value).length]));
  const setCardStatus = async (card, registration_status) => {
    const saved = await (await request(`/cards/${card.id}`, jsonOptions("PATCH", { registration_status }))).json();
    setCards((current) => current.map((item) => item.id === card.id ? saved : item));
    setSelected((current) => { const next = new Set(current); next.delete(card.id); return next; });
  };
  const batchDownload = async () => {
    setBatchBusy(true); setError("");
    try { await downloadFile("/cards/download", "regeneron_fragments.zip", jsonOptions("POST", { card_ids: downloadableSelected.map((card) => card.id) })); }
    catch (err) { setError(err.message); } finally { setBatchBusy(false); }
  };
  const updateSelectedStatus = async () => {
    setStatusBatchBusy(true); setError("");
    try {
      const data = await (await request("/cards/status", jsonOptions("POST", { card_ids: selectedCards.map((card) => card.id), registration_status: batchStatus }))).json();
      const updated = new Map(data.cards.map((card) => [card.id, card]));
      setCards((current) => current.map((card) => updated.get(card.id) || card));
      setSelected(new Set());
    } catch (err) { setError(err.message); } finally { setStatusBatchBusy(false); }
  };
  return (
    <div className="rg-page">
      <header className="rg-top"><div><p className="rg-eyebrow">REGENERON</p><h1>フラグメント制作</h1><p>受信した申請書から、フラグメントを自動作成</p></div><button type="button" onClick={syncNow} disabled={syncing || !sync?.configured || !sync?.enabled}>{syncing || sync?.running ? "メールを確認中…" : "メールを確認"}</button></header>
      <div className="rg-toolbar"><label className="rg-search"><span className="rg-sr-only">フラグメントを検索</span><input type="search" placeholder="フラグメント名・件名・Linked Document で検索" value={search} onChange={(event) => setSearch(event.target.value)} /></label><span>{filtered.length}件</span></div>
      <div className="rg-list-controls"><div className="rg-status-filter" aria-label="登録ステータスで絞り込み">{[["pending", `未登録 ${counts.pending || 0}`], ["registered", `登録済み ${counts.registered || 0}`], ["hidden", `非表示 ${counts.hidden || 0}`], ["all", `すべて ${cards.length}`]].map(([value, label]) => <button type="button" key={value} className={statusFilter === value ? "is-active" : ""} aria-pressed={statusFilter === value} onClick={() => setStatusFilter(value)}>{label}</button>)}</div><div className="rg-batch-panel"><div className="rg-batch-panel__selection"><strong>{selectedCards.length}件選択中</strong><button className="select-button" type="button" disabled={!selectable.length} onClick={() => setSelected((current) => { const next = new Set(current); const allSelected = selectable.every((card) => next.has(card.id)); selectable.forEach((card) => allSelected ? next.delete(card.id) : next.add(card.id)); return next; })}>{selectable.length && selectable.every((card) => selected.has(card.id)) ? "選択を解除" : "表示中をすべて選択"}</button></div><div className="rg-batch-panel__operations"><div className="rg-batch-action"><span>ZIPファイル</span><button type="button" className="rg-download" disabled={batchBusy || !downloadableSelected.length} onClick={() => { void batchDownload(); }}>{batchBusy ? "ZIPを生成中…" : `選択した${downloadableSelected.length}件をダウンロード`}</button></div><div className="rg-batch-action"><span>ステータスを一括変更</span><div><select aria-label="一括変更するステータス" value={batchStatus} disabled={statusBatchBusy} onChange={(event) => setBatchStatus(event.target.value)}>{statusOptions.map(([value, label]) => <option key={value} value={value}>{label}</option>)}</select><button type="button" disabled={statusBatchBusy || !selectedCards.length} onClick={() => { void updateSelectedStatus(); }}>{statusBatchBusy ? "変更中…" : "選択カードに適用"}</button></div></div></div></div></div>
      <p className="rg-sync" role="status">{sync && (!sync.configured ? "メール連携は未設定です。Gmailを接続すると、新着メールからカードが作成されます。" : !sync.enabled ? "メールの自動取込は停止しています。" : `● ${Math.round(sync.interval_seconds / 60)}分ごとに新着メールを確認${sync.last_sync_at ? ` · 最終確認 ${dateLabel(sync.last_sync_at)}` : ""}`)}</p>
      {(error || sync?.error) && <p className="rg-error rg-alert" role="alert">{error || sync.error}</p>}
      {sync?.errors?.length > 0 && <div className="rg-error rg-alert" role="alert">{sync.errors.length}件のメールを取り込めませんでした。<ul>{sync.errors.map((item) => <li key={item.message_id}><a href={`https://mail.google.com/mail/u/0/#all/${encodeURIComponent(item.message_id)}`} target="_blank" rel="noreferrer">対象メール ↗</a>：{item.message} <button type="button" className="rg-dismiss" onClick={() => { void dismissError(item.message_id); }}>取り込まずに閉じる</button></li>)}</ul></div>}
      {loading ? <div className="rg-empty">カードを読み込んでいます…</div> : filtered.length ? <div className="rg-grid">{filtered.map((card) => <FragmentCard key={card.id} card={card} selected={selected.has(card.id)} onSelect={(checked) => setSelected((current) => { const next = new Set(current); if (checked) next.add(card.id); else next.delete(card.id); return next; })} onStatusChange={(value) => setCardStatus(card, value)} />)}</div> : <div className="rg-empty"><h2>{query ? "一致するカードはありません" : statusFilter === "pending" ? "未登録のカードはありません" : "このステータスのカードはありません"}</h2><p>{query ? "別のキーワードで検索してください。" : "上のステータスを切り替えると他のカードを確認できます。"}</p></div>}
    </div>
  );
}
