import React, { useEffect, useMemo, useRef, useState } from "react";

import "../styles/csl-report.css";

const API_BASE = import.meta.env.VITE_API_BASE || "";

const FILE_FIELDS = [
    { key: "TargetList_ALL_NEW", label: "TargetList_ALL_NEW.csv", rel: "masterData/TargetList_ALL_NEW.csv", variants: ["standard", "doctor"] },
    { key: "TargetList_ALL_OLD", label: "TargetList_ALL_OLD.csv", rel: "masterData/TargetList_ALL_OLD.csv", variants: ["doctor"] },
    { key: "User", label: "User.csv", rel: "masterData/User.csv", variants: ["standard", "doctor"] },
    { key: "Multichannel_Consent_vod__c", label: "Multichannel_Consent_vod__c.csv", rel: "createData/Multichannel_Consent_vod__c.csv", variants: ["standard"] },
    { key: "Account", label: "Account.csv", rel: "createData/Account.csv", variants: ["standard"] },
    { key: "Call2_vod__c", label: "Call2_vod__c.csv", rel: "createData/Call2_vod__c.csv", variants: ["standard"] },
    { key: "Sent_Email_vod__c", label: "Sent_Email_vod__c.csv", rel: "createData/Sent_Email_vod__c.csv", variants: ["standard", "doctor"] },
    { key: "Sent_Fragment_vod__c", label: "Sent_Fragment_vod__c.csv", rel: "createData/Sent_Fragment_vod__c.csv", variants: ["standard", "doctor"] },
    { key: "Call2_Key_Message_vod__c", label: "Call2_Key_Message_vod__c.csv", rel: "createData/Call2_Key_Message_vod__c.csv", variants: ["standard", "doctor"] },
    { key: "BigQuery", label: "BigQuery.csv", rel: "createData/BigQuery.csv", variants: ["doctor"] },
    { key: "Event_attendees_list_merged_3", label: "Event_attendees_list_merged_3.csv", rel: "createData/Event_attendees_list_merged_3.csv", variants: ["doctor"] },
    { key: "event_master", label: "event_master.csv", rel: "createData/event_master.csv", variants: ["doctor"] },
];

const MASTER_CSV_KEYS = ["TargetList_ALL_NEW", "TargetList_ALL_OLD", "User"];

async function writeClipboardText(text) {
    if (navigator.clipboard?.writeText) {
        await navigator.clipboard.writeText(text);
        return;
    }
    const textarea = document.createElement("textarea");
    textarea.value = text;
    textarea.setAttribute("readonly", "");
    textarea.style.position = "fixed";
    textarea.style.left = "-9999px";
    document.body.appendChild(textarea);
    textarea.select();
    document.execCommand("copy");
    document.body.removeChild(textarea);
}

function getErrorMessage(payload, fallback) {
    if (!payload) return fallback;
    if (typeof payload === "string") return payload;
    const detail = payload.detail;
    if (typeof detail === "string") return detail;
    if (detail?.message) return detail.message;
    if (payload.message) return payload.message;
    return fallback;
}

function yesterdayIso() {
    const now = new Date();
    now.setDate(now.getDate() - 1);
    const year = now.getFullYear();
    const month = String(now.getMonth() + 1).padStart(2, "0");
    const day = String(now.getDate()).padStart(2, "0");
    return `${year}-${month}-${day}`;
}

function computeDefaultPeriodStart(periodEndIso, variant) {
    if (!periodEndIso) return "";
    const [yearStr, monthStr] = periodEndIso.split("-");
    if (variant === "doctor") return `${yearStr}-01-01`;
    // 終了日が7月11日以降なら同年の7/1、それ以前なら同年の1/1
    return Number(monthStr) >= 7 ? `${yearStr}-07-01` : `${yearStr}-01-01`;
}

function QueryCard({ label, sql, copied, onCopy }) {
    return (
        <div className="csl-report-query-card">
            <div className="csl-report-query-card__head">
                <div className="csl-report-query-card__label">{label}</div>
                <button className="csl-report-query-card__button" type="button" onClick={onCopy} disabled={!sql}>
                    {copied ? "コピー済み" : "コピー"}
                </button>
            </div>
            <pre className="csl-report-query-card__code">{sql || "-"}</pre>
        </div>
    );
}

function SettingsIcon() {
    return <svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.7" strokeLinecap="round" strokeLinejoin="round" aria-hidden="true"><path d="m9.5 3-.6 2.1-1.8 1-2.1-.5-2.5 4.3L4 11.5v2L2.5 15 5 19.3l2.1-.5 1.8 1 .6 2.2h5l.6-2.2 1.8-1 2.1.5 2.5-4.3-1.5-1.5v-2l1.5-1.6L19 5.6l-2.1.5-1.8-1L14.5 3z" /><circle cx="12" cy="12.5" r="3.3" /></svg>;
}

function VaultMapRow({ item, testBase, releaseBase }) {
    return <div className="csl-report-vault-card"><h3>{item.keyword}</h3><div className="csl-report-vault-links">
        {[["test", "テスト環境", testBase], ["release", "本番環境", releaseBase]].map(([key, label, base]) => item[key] && base
            ? <a key={key} href={`${base}${item[key]}`} target="_blank" rel="noreferrer"><span>{label} ↗</span><small>ID: {item[key]}</small></a>
            : <span key={key} className="csl-report-vault-unset">{label}<small>未設定</small></span>)}
    </div></div>;
}

function VaultSettingsDialog({ items, bases, onSaved, onClose }) {
    const dialog = useRef(null);
    const [draft, setDraft] = useState(() => items.map((item) => ({ ...item })));
    const [saving, setSaving] = useState(false);
    const [error, setError] = useState("");
    const dirty = JSON.stringify(draft) !== JSON.stringify(items);
    useEffect(() => {
        const element = dialog.current;
        const trigger = document.activeElement;
        element.showModal();
        return () => { element.close(); trigger?.focus(); };
    }, []);
    const save = async (event) => {
        event.preventDefault(); setSaving(true); setError("");
        try {
            const response = await fetch(`${API_BASE}/csl-multichannel-report/vault-map`, { method: "PUT", headers: { "Content-Type": "application/json" }, body: JSON.stringify(draft) });
            const data = await response.json().catch(() => null);
            if (!response.ok) throw new Error(getErrorMessage(data, "保存に失敗しました。"));
            if (!Array.isArray(data?.items)) throw new Error("保存結果を確認できませんでした。再試行してください。");
            onSaved(data.items); onClose();
        } catch (err) { setError(err.message); } finally { setSaving(false); }
    };
    return <dialog ref={dialog} className="csl-report-settings" aria-labelledby="vault-settings-title" onCancel={(event) => { event.preventDefault(); if (!saving) onClose(); }}>
        <form onSubmit={save}>
            <div className="csl-report-settings__header"><div><h2 id="vault-settings-title">Vault IDの設定</h2><p>変更は「保存する」を押したときに反映されます。</p></div><button type="button" className="csl-report-icon-button" aria-label="設定を閉じる" onClick={onClose} disabled={saving}>×</button></div>
            <div className="csl-report-settings__body">
                {draft.map((item, index) => <fieldset key={item.keyword}><legend>{item.keyword}</legend><div className="csl-report-settings__fields">{[["test", "テスト環境", bases.test_base], ["release", "本番環境", bases.release_base]].map(([field, label, base]) => <label key={field}>{label} ID<input type="text" inputMode="numeric" pattern="[0-9]*" aria-label={`${item.keyword} ${label} ID`} value={item[field]} disabled={saving} onChange={(event) => { const value = event.target.value.replace(/\D/g, ""); setDraft((current) => current.map((row, i) => i === index ? { ...row, [field]: value } : row)); }} /><span className="csl-report-settings__url">{item[field] ? `${base}${item[field]}` : "未設定"}</span></label>)}</div></fieldset>)}
                {error && <p className="lecture-tool-alert" role="alert">{error}</p>}
            </div>
            <footer><button type="button" className="lecture-tool-button" onClick={onClose} disabled={saving}>キャンセル</button><button type="submit" className="lecture-tool-button lecture-tool-button--primary" disabled={saving || !dirty}>{saving ? "保存中…" : "保存する"}</button></footer>
        </form>
    </dialog>;
}

export default function CslMultichannelReportToolPage() {
    const [variant, setVariant] = useState("standard");
    const [periodEnd, setPeriodEnd] = useState(yesterdayIso());
    const periodStart = computeDefaultPeriodStart(periodEnd, variant);
    const [persist, setPersist] = useState(true);
    const [fileMap, setFileMap] = useState({});
    const [masterCsvStatus, setMasterCsvStatus] = useState({});
    const [queries, setQueries] = useState([]);
    const [copiedQueryId, setCopiedQueryId] = useState("");
    const [vaultBase, setVaultBase] = useState({ test_base: "", release_base: "" });
    const [vaultMap, setVaultMap] = useState([]);
    const [settingsOpen, setSettingsOpen] = useState(false);
    const [vaultMapSaved, setVaultMapSaved] = useState(false);
    const [vaultMapError, setVaultMapError] = useState("");
    const [generating, setGenerating] = useState(false);
    const [error, setError] = useState("");
    const [resultInfo, setResultInfo] = useState(null);

    const visibleFields = useMemo(
        () => FILE_FIELDS.filter((field) => field.variants.includes(variant)),
        [variant],
    );

    useEffect(() => {
        let cancelled = false;
        (async () => {
            try {
                const res = await fetch(`${API_BASE}/csl-multichannel-report/master-csv`, { cache: "no-store" });
                if (!res.ok) return;
                const data = await res.json();
                if (!cancelled) setMasterCsvStatus(data || {});
            } catch {
                // Storage 未接続時は無視 (アップロードで補える)
            }
        })();
        return () => {
            cancelled = true;
        };
    }, []);

    useEffect(() => {
        let cancelled = false;
        (async () => {
            try {
                const res = await fetch(`${API_BASE}/csl-multichannel-report/vault-map`, { cache: "no-store" });
                if (!res.ok) throw new Error("Vaultのリンク設定を読み込めませんでした。画面を再読み込みしてください。");
                const data = await res.json();
                if (cancelled) return;
                setVaultBase({ test_base: data?.test_base || "", release_base: data?.release_base || "" });
                setVaultMap(data?.items || []);
            } catch {
                if (!cancelled) setVaultMapError("Vaultのリンク設定を読み込めませんでした。画面を再読み込みしてください。");
            }
        })();
        return () => {
            cancelled = true;
        };
    }, []);

    useEffect(() => {
        let cancelled = false;
        (async () => {
            if (!periodStart) {
                setQueries([]);
                return;
            }
            try {
                const params = new URLSearchParams({ variant });
                params.set("period_start", periodStart);
                if (periodEnd) params.set("period_end", periodEnd);
                const res = await fetch(`${API_BASE}/csl-multichannel-report/query-text?${params.toString()}`, { cache: "no-store" });
                if (!res.ok) return;
                const data = await res.json();
                if (!cancelled) setQueries(data?.queries || []);
            } catch {
                // 取得失敗時は空のまま
            }
        })();
        return () => {
            cancelled = true;
        };
    }, [variant, periodStart, periodEnd]);

    const onSelectFile = (key, file) => {
        setFileMap((prev) => ({ ...prev, [key]: file || null }));
    };

    const onCopyQuery = async (query) => {
        if (!query?.sql) return;
        await writeClipboardText(query.sql);
        setCopiedQueryId(query.id);
        setTimeout(() => setCopiedQueryId(""), 1500);
    };

    const generate = async () => {
        setError("");
        setResultInfo(null);
        if (!periodStart) {
            setError("対象期間の開始日 (period_start) を指定してください。");
            return;
        }
        setGenerating(true);
        try {
            const form = new FormData();
            form.append("variant", variant);
            if (periodStart) form.append("period_start", periodStart);
            if (periodEnd) form.append("period_end", periodEnd);
            form.append("persist", persist ? "true" : "false");

            for (const field of visibleFields) {
                const file = fileMap[field.key];
                if (!file) continue;
                form.append("files", file, file.name);
                form.append("paths", field.rel);
            }

            const response = await fetch(`${API_BASE}/csl-multichannel-report/csv-to-json`, {
                method: "POST",
                body: form,
            });
            if (!response.ok) {
                let payload = null;
                try {
                    payload = await response.json();
                } catch {
                    // ignore
                }
                throw new Error(getErrorMessage(payload, "変換に失敗しました。"));
            }
            const blob = await response.blob();
            const url = URL.createObjectURL(blob);
            const a = document.createElement("a");
            a.href = url;
            a.download = `csl-multichannel-report-${variant}.zip`;
            document.body.appendChild(a);
            a.click();
            a.remove();
            URL.revokeObjectURL(url);
            setResultInfo({ variant, size: blob.size });
        } catch (err) {
            setError(err?.message || "変換に失敗しました。");
        } finally {
            setGenerating(false);
        }
    };

    return (
        <div className="lecture-tool-page csl-report-page">
            <div className="lecture-tool-page__inner">
                <header className="lecture-tool-header">
                    <div>
                        <p className="csl-report-eyebrow">CSL</p><h1 className="lecture-tool-header__title">マルチチャネルレポート</h1>
                        <div className="lecture-tool-header__sub">
                            CSVからレポート用のJSONを生成し、ZIPでダウンロードします。
                        </div>
                    </div>
                    <div className="lecture-tool-actions">
                        <button
                            className="lecture-tool-button lecture-tool-button--primary"
                            type="button"
                            onClick={generate}
                            disabled={generating}
                        >
                            {generating ? "変換中" : "変換してダウンロード"}
                        </button>
                    </div>
                </header>

                {error ? <div className="lecture-tool-alert">{error}</div> : null}
                {resultInfo ? (
                    <div className="lecture-tool-status lecture-tool-status--ok">
                        {resultInfo.variant === "standard" ? "通常用" : "医師別用"} ZIP をダウンロードしました
                    </div>
                ) : null}

                <div className="lecture-tool-grid csl-report-layout">
                    <div className="lecture-tool-panel csl-report-input-panel">
                        <div className="lecture-tool-panel__inner">
                            <div className="lecture-tool-panel__head">
                                <div>
                                    <h2 className="lecture-tool-panel__title">入力ファイル</h2>
                                    <div className="lecture-tool-panel__sub">
                                        マスターCSVは、保存済みファイルがあればそのまま利用できます。
                                    </div>
                                </div>
                            </div>

                            <div className="lecture-tool-operation-row csl-report-variant">
                                <label className="lecture-tool-check">
                                    <input
                                        type="radio"
                                        name="csl-report-variant"
                                        checked={variant === "standard"}
                                        onChange={() => setVariant("standard")}
                                    />
                                    通常用
                                </label>
                                <label className="lecture-tool-check">
                                    <input
                                        type="radio"
                                        name="csl-report-variant"
                                        checked={variant === "doctor"}
                                        onChange={() => setVariant("doctor")}
                                    />
                                    医師別用
                                </label>
                            </div>

                            <div className="csl-report-period">
                                <label className="lecture-tool-select-label">
                                    対象期間の開始日（自動計算）
                                    <input
                                        type="date"
                                        className="lecture-tool-select"
                                        value={periodStart}
                                        readOnly
                                        disabled
                                    />
                                </label>
                                <label className="lecture-tool-select-label">
                                    抽出終了日
                                    <input
                                        type="date"
                                        className="lecture-tool-select"
                                        value={periodEnd}
                                        onChange={(event) => setPeriodEnd(event.target.value)}
                                    />
                                </label>
                                {variant === "doctor" ? (
                                    <label className="lecture-tool-check">
                                        <input
                                            type="checkbox"
                                            checked={persist}
                                            onChange={(event) => setPersist(event.target.checked)}
                                        />
                                        変換データを保存し、次回以降も利用する
                                    </label>
                                ) : null}
                            </div>

                            <div className="lecture-tool-list">
                                {visibleFields.map((field) => {
                                    const isMaster = MASTER_CSV_KEYS.includes(field.key);
                                    const status = isMaster ? masterCsvStatus[`${field.key}.csv`] : null;
                                    const selectedFile = fileMap[field.key];
                                    return (
                                        <div className="csl-report-file-row" key={field.key}>
                                            <div className="csl-report-file-row__info"><label className="csl-report-file-row__name" htmlFor={`csl-file-${field.key}`}>{field.label}</label>
                                                {selectedFile ? <span className="csl-report-file-row__filename">{selectedFile.name}</span> : isMaster ? <span className={`csl-report-file-status${status?.exists ? " csl-report-file-status--saved" : ""}`}>{status?.exists ? "保存済みCSVを使用" : "CSVを選択してください"}</span> : <span className="csl-report-file-status">未選択</span>}
                                            </div>
                                            <div className="csl-report-file-row__controls">
                                                <label className="csl-report-file-picker"><input id={`csl-file-${field.key}`} type="file" accept=".csv" aria-label={field.label} onChange={(event) => { onSelectFile(field.key, event.target.files?.[0] || null); event.target.value = ""; }} /><span>{selectedFile ? "変更" : "CSVを選択"}</span></label>
                                                {selectedFile && <button type="button" className="csl-report-file-clear" aria-label={`${field.label}の選択を解除`} onClick={() => onSelectFile(field.key, null)}>解除</button>}
                                            </div>
                                        </div>
                                    );
                                })}
                            </div>
                        </div>
                    </div>

                    <aside className="lecture-tool-panel csl-report-queries">
                        <div className="lecture-tool-panel__inner">
                            <div className="lecture-tool-panel__head">
                                <div>
                                    <h2 className="lecture-tool-panel__title">抽出クエリー文</h2>
                                    <div className="lecture-tool-panel__sub">
                                        CSVの抽出に使うクエリーです。対象期間は自動で反映されます。
                                    </div>
                                </div>
                            </div>
                            {queries.length ? (
                                <div className="lecture-tool-list">
                                    {queries.map((query) => (
                                        <QueryCard
                                            key={query.id}
                                            label={query.label}
                                            sql={query.sql}
                                            copied={copiedQueryId === query.id}
                                            onCopy={() => onCopyQuery(query)}
                                        />
                                    ))}
                                </div>
                            ) : (
                                <div className="lecture-tool-empty">対象期間開始を指定するとクエリー文が表示されます。</div>
                            )}
                        </div>
                    </aside>

                    <div className="lecture-tool-panel lecture-tool-panel--wide csl-report-vault-panel">
                        <div className="lecture-tool-panel__inner">
                            <div className="lecture-tool-panel__head">
                                <div>
                                    <h2 className="lecture-tool-panel__title">Vaultのリンク</h2>
                                    <div className="lecture-tool-panel__sub">
                                        各レポートのテスト環境・本番環境を開きます。
                                    </div>
                                </div>
                                <button type="button" className="csl-report-icon-button" aria-label="Vault IDの設定を開く" title="Vault IDの設定" aria-haspopup="dialog" onClick={() => { setVaultMapSaved(false); setSettingsOpen(true); }} disabled={!vaultMap.length || Boolean(vaultMapError)}><SettingsIcon /></button>
                            </div>
                            {vaultMapError ? <div className="lecture-tool-alert" role="alert">{vaultMapError}</div> : null}
                            {vaultMapSaved && <p className="csl-report-save-notice" role="status">Vault IDを保存しました。</p>}
                            <div className="csl-report-vault-grid">
                                {vaultMap.map((item) => (
                                    <VaultMapRow
                                        key={item.keyword}
                                        item={item}
                                        testBase={vaultBase.test_base}
                                        releaseBase={vaultBase.release_base}
                                    />
                                ))}
                            </div>
                        </div>
                    </div>
                </div>
            </div>
            {settingsOpen && <VaultSettingsDialog items={vaultMap} bases={vaultBase} onSaved={(items) => { setVaultMap(items); setVaultMapSaved(true); }} onClose={() => setSettingsOpen(false)} />}
        </div>
    );
}
