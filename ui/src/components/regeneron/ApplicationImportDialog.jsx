import { useEffect, useRef, useState } from "react";
import { request } from "../../lib/regeneronApi";
import ImportFieldConfirm from "./ImportFieldConfirm";

const isApplication = (item) => /(申請書|フラグメント).*\.xls[x]?$/i.test(item.filename);

export default function ApplicationImportDialog({ cardId, attachments, draft, onApply, onClose }) {
    const dialog = useRef(null);
    const [parsed, setParsed] = useState(null);
    const [selected, setSelected] = useState(null);
    const [loading, setLoading] = useState("");
    const [applying, setApplying] = useState(false);
    const [error, setError] = useState("");
    const applications = (attachments || []).filter(isApplication);
    useEffect(() => { dialog.current.showModal(); }, []);
    const read = async (item) => {
        setLoading(item.id); setError("");
        try {
            const data = await (await request(`/cards/${cardId}/attachments/${item.id}/application`, { method: "POST" })).json();
            setParsed(data);
            if (data.rows.length === 1) setSelected(data.rows[0]);
        } catch (err) { setError(err.message); } finally { setLoading(""); }
    };
    const apply = async (values) => {
        setApplying(true); setError("");
        try { await onApply(values); onClose(); } catch (err) { setError(err.message); } finally { setApplying(false); }
    };
    return <dialog ref={dialog} className="rg-dialog" onCancel={(event) => { event.preventDefault(); if (!applying && !loading) onClose(); }} aria-labelledby="rg-application-title">
        <div className="rg-dialog__top"><h2 id="rg-application-title">申請書から読込</h2><button type="button" onClick={onClose} disabled={applying || Boolean(loading)} aria-label="閉じる">×</button></div>
        {error && <p className="rg-error rg-alert" role="alert">{error}</p>}
        {!parsed && <><p className="rg-help">同じメールスレッドの申請書から、読み込むファイルを選択してください。</p><div className="rg-sheet-rows">{applications.map((item) => <button type="button" key={item.id} disabled={Boolean(loading)} onClick={() => { void read(item); }}><small>{item.received_at ? new Date(item.received_at).toLocaleString("ja-JP") : ""}</small><strong>{loading === item.id ? "解析中…" : item.filename}</strong></button>)}{!applications.length && <p>読込可能な申請書がありません。</p>}</div></>}
        {parsed && !selected && <><p className="rg-help">{parsed.filename} から反映する行を選んでください。</p><div className="rg-sheet-rows">{parsed.rows.map((row) => <button type="button" key={row.row_number} onClick={() => setSelected(row)}><small>{row.row_number}行目 · {row.linked_document || "文書番号なし"}</small><strong>{row.fragment_name}</strong></button>)}</div><div className="rg-dialog__actions"><button type="button" onClick={() => setParsed(null)}>申請書を選び直す</button></div></>}
        {selected && <ImportFieldConfirm draft={draft} source={selected} sourceLabel={`${parsed.filename}の${selected.row_number}行目`} applying={applying} onBack={() => parsed.rows.length === 1 ? setParsed(null) : setSelected(null)} onApply={apply} />}
    </dialog>;
}