import { useEffect, useState } from "react";
import { Link, useNavigate, useParams } from "react-router-dom";
import { request, dateLabel } from "../lib/regeneronApi";
import useFragmentDraft from "../lib/useFragmentDraft";
import FragmentForm from "../components/regeneron/FragmentForm";
import FragmentPreview from "../components/regeneron/FragmentPreview";
import "../styles/regeneron.css";

function Editor({ card, onChange }) {
  const editor = useFragmentDraft(card, onChange);
  const navigate = useNavigate();
  const [leaveError, setLeaveError] = useState("");
  return <><header className="rg-editor-top"><div><button type="button" onClick={async () => { try { await editor.flush(); navigate("/regeneron-fragments"); } catch (err) { setLeaveError(err.message); } }}>← カード一覧</button><h1>フラグメント編集</h1><a href={`https://mail.google.com/mail/u/0/#all/${encodeURIComponent(card.thread_id)}`} target="_blank" rel="noreferrer">{card.subject} ↗</a><p>{dateLabel(card.received_at)} 受信</p></div></header>{leaveError && <p className="rg-error" role="alert">{leaveError}</p>}<div className="rg-editor-layout"><FragmentForm card={card} onChange={onChange} editor={editor} /><FragmentPreview card={card} draft={editor.draft} /></div></>;
}
export default function RegeneronFragmentEditorPage() {
  const { cardId } = useParams();
  const [loaded, setLoaded] = useState(null);
  const [error, setError] = useState("");
  useEffect(() => {
    const controller = new AbortController();
    request(`/cards/${cardId}`, { signal: controller.signal }).then((r) => r.json()).then((card) => { setLoaded(card); setError(""); }).catch((err) => { if (err.name !== "AbortError") setError(err.message); });
    return () => controller.abort();
  }, [cardId]);
  return <div className="rg-page rg-editor-page">{error ? <><p className="rg-error rg-alert" role="alert">{error}</p><Link to="/regeneron-fragments">カード一覧へ戻る</Link></> : loaded?.id === cardId ? <Editor key={cardId} card={loaded} onChange={setLoaded} /> : <p role="status">カードを読み込んでいます…</p>}</div>;
}
