import { useEffect, useState } from "react";
import { API_BASE, jsonOptions, request } from "../../lib/regeneronApi";

export default function FragmentPreview({ card, draft }) {
  const [result, setResult] = useState(null);
  const [error, setError] = useState("");
  const [width, setWidth] = useState(560);
  useEffect(() => {
    const controller = new AbortController();
    const timer = setTimeout(async () => {
      try {
        const data = await (await request(`/cards/${card.id}/preview`, jsonOptions("POST", draft, { signal: controller.signal }))).json();
        setResult(data); setError("");
      } catch (err) { if (err.name !== "AbortError") setError(err.message); }
    }, 250);
    return () => { clearTimeout(timer); controller.abort(); };
  }, [card.id, card.banners, draft]);
  const base = new URL(API_BASE || "/", window.location.origin).href.replaceAll('"', '&quot;');
  const doc = result?.html ? `<!doctype html><html lang="ja"><head><meta charset="UTF-8"><base href="${base}"><style>body{margin:0;background:#fff}a{pointer-events:none}table{box-sizing:border-box}img{max-width:100%}</style></head><body><table width="100%" cellpadding="0" cellspacing="0" border="0"><tbody>${result.html}</tbody></table></body></html>` : "";
  return <section className="rg-preview" aria-label="生成フラグメントのプレビュー"><div className="rg-preview__top"><div><h2>フラグメントのプレビュー</h2><p>ZIPと同じHTMLで表示 · {result?.image_count || 0}枚のバナー</p></div><select aria-label="プレビューの幅" value={width} onChange={(event) => setWidth(Number(event.target.value))}><option value={560}>PC（560px）</option><option value={320}>スマートフォン（320px）</option></select></div>
    {error ? <p className="rg-error rg-alert" role="alert">{error}</p> : !card.banners?.length ? <div className="rg-preview__empty">PDF・画像を追加すると、ここに生成結果が表示されます。</div> : <div className="rg-preview__canvas"><iframe title="生成されるフラグメント" sandbox="" srcDoc={doc} style={{ width }} /></div>}
  </section>;
}
