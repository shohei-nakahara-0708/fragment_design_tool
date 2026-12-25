import { useEffect, useRef, useState } from "react";
import { request } from "../../lib/regeneronApi";
import ImportFieldConfirm from "./ImportFieldConfirm";

const importFields = [["fragment_name", "フラグメント名"], ["linked_document", "Linked Document"], ["viewing_url", "参加登録URL"]];

export default function SheetImportDialog({ draft, onApply, onClose }) {
  const dialog = useRef(null);
  const [data, setData] = useState(null);
  const [error, setError] = useState("");
  const [search, setSearch] = useState("");
  const [selected, setSelected] = useState(null);
  const [applying, setApplying] = useState(false);
  useEffect(() => {
    dialog.current.showModal();
    const controller = new AbortController();
    request("/sheet/rows", { signal: controller.signal }).then((r) => r.json()).then(setData).catch((err) => { if (err.name !== "AbortError") setError(err.message); });
    return () => controller.abort();
  }, []);
  const query = search.trim().toLocaleLowerCase();
  const rows = (data?.rows || []).filter((row) => String(row.row_number).includes(query) || importFields.some(([key]) => row[key].toLocaleLowerCase().includes(query))).sort((a, b) => {
    const score = (row) => Number(row.fragment_name === draft.fragment_name) * 2 + Number(Boolean(draft.linked_document) && row.linked_document === draft.linked_document);
    return score(b) - score(a) || b.row_number - a.row_number;
  });
  return <dialog ref={dialog} className="rg-dialog" onCancel={(event) => { event.preventDefault(); if (!applying) onClose(); }} aria-labelledby="rg-sheet-title">
    <div className="rg-dialog__top"><h2 id="rg-sheet-title">スプレッドシートから読込</h2><button type="button" onClick={onClose} disabled={applying} aria-label="閉じる">×</button></div>
    {error && <p className="rg-error" role="alert">{error}</p>}
    {!data && !error && <p role="status">スプレッドシートを読み込んでいます…</p>}
    {data && !selected && <><p className="rg-help"><a href={data.url} target="_blank" rel="noreferrer">{data.title} ↗</a>から反映する行を選んでください。一致する名前・文書番号を優先表示しています。</p><input type="search" aria-label="シートの行を検索" placeholder="行数・フラグメント名・文書番号・URLで検索" value={search} onChange={(event) => setSearch(event.target.value)} /><div className="rg-sheet-rows">{rows.map((row) => <button type="button" key={row.row_number} onClick={() => setSelected(row)}><small>{row.row_number}行目 · {row.linked_document || "文書番号なし"}</small><strong>{row.fragment_name}</strong></button>)}{!rows.length && <p>一致する行はありません。</p>}</div></>}
    {selected && <ImportFieldConfirm draft={draft} source={selected} sourceLabel={`シートの${selected.row_number}行目`} applying={applying} onBack={() => setSelected(null)} onApply={async (values) => { setApplying(true); setError(""); try { await onApply(values); onClose(); } catch (err) { setError(err.message); } finally { setApplying(false); } }} />}
  </dialog>;
}
