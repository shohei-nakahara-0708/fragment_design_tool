import { useState } from "react";
import { textDiff } from "../../lib/textDiff";

const importFields = [["fragment_name", "フラグメント名"], ["linked_document", "Linked Document"], ["viewing_url", "参加登録URL"]];

function HighlightedText({ parts, side }) {
    if (!parts.length) return <span className="rg-diff-empty">（空欄）</span>;
    return <span className="rg-diff-text">{parts.map((part, index) => part.changed
        ? <mark key={index} className={`rg-diff-${side}`} aria-label={`${side === "removed" ? "削除" : "追加"}：${part.text}`}>{part.text}</mark>
        : <span key={index}>{part.text}</span>)}</span>;
}

export default function ImportFieldConfirm({ draft, source, sourceLabel, applying, onBack, onApply }) {
    const changedKeys = importFields.filter(([key]) => draft[key] !== source[key]).map(([key]) => key);
    const [checked, setChecked] = useState(() => new Set(changedKeys));
    const selectedValues = Object.fromEntries(importFields.filter(([key]) => checked.has(key)).map(([key]) => [key, source[key]]));
    return <>
        <p>{sourceLabel}から上書きする項目を選択してください。変更がある項目を選択済みにしています。</p>
        <div className="rg-diff-legend"><span><mark className="rg-diff-removed">削除される文字</mark></span><span><mark className="rg-diff-added">追加される文字</mark></span><span>{importFields.length}項目中{changedKeys.length}項目に変更</span></div>
        <div className="rg-confirm-table"><table><colgroup><col className="rg-confirm-selection-col" /><col className="rg-confirm-label-col" /><col /><col /></colgroup><thead><tr><th className="rg-confirm-check">上書き</th><th>項目</th><th>現在</th><th>読み込み後</th></tr></thead><tbody>{importFields.map(([key, label]) => {
            const changed = draft[key] !== source[key];
            const diff = textDiff(draft[key], source[key]);
            return <tr key={key} className={changed ? "rg-confirm-row--changed" : "rg-confirm-row--same"}>
                <td className="rg-confirm-check"><input type="checkbox" aria-label={`${label}を上書き`} checked={checked.has(key)} disabled={applying} onChange={(event) => setChecked((current) => { const next = new Set(current); if (event.target.checked) next.add(key); else next.delete(key); return next; })} /></td>
                <th>{label}<small className={changed ? "rg-diff-status" : "rg-diff-status rg-diff-status--same"}>{changed ? "変更あり" : "変更なし"}</small></th><td><HighlightedText parts={diff.before} side="removed" /></td><td><HighlightedText parts={diff.after} side="added" /></td>
            </tr>;
        })}</tbody></table></div>
        <div className="rg-dialog__actions"><button type="button" disabled={applying} onClick={onBack}>戻る</button><button type="button" className="rg-download" disabled={applying || !checked.size} onClick={() => onApply(selectedValues)}>{applying ? "上書き中…" : `${checked.size}項目を上書き`}</button></div>
    </>;
}