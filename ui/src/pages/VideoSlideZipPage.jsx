import React, { useEffect, useRef, useState } from "react";

import {
  downloadUrl,
  errorMessage,
  fileKey,
  formatSize,
  normalizePresentationId,
  readCsvNames,
  slideZipBaseName,
} from "../lib/slideZip.js";

const API_BASE = import.meta.env.VITE_API_BASE || "";
// One frame at 29.97fps (the template video's rate); browsers do not tell the real frame rate.
const FRAME_SECONDS = 1001 / 30000;
const POSTER_MAX_WIDTH = 2048;
const MAX_SLIDE_NUMBER = 999;

function formatTime(seconds) {
  const value = Math.max(0, seconds || 0);
  const minutes = Math.floor(value / 60);
  return `${String(minutes).padStart(2, "0")}:${(value - minutes * 60).toFixed(3).padStart(6, "0")}`;
}

function parseSlideNumber(value) {
  const text = String(value ?? "").trim();
  if (!/^\d+$/.test(text)) return 0;
  const number = Number(text);
  return number >= 1 && number <= MAX_SLIDE_NUMBER ? number : 0;
}

// movie01-poster.png keeps the video's own size, shrunk only when wider than 2048px.
function moviePosterSize(width, height) {
  if (!width || !height) return null;
  if (width <= POSTER_MAX_WIDTH) return [width, height];
  return [POSTER_MAX_WIDTH, Math.max(1, Math.round((height * POSTER_MAX_WIDTH) / width))];
}

function isMp4(file) {
  return file.name.toLowerCase().endsWith(".mp4");
}

function createVideoItem(file) {
  return {
    id: globalThis.crypto?.randomUUID?.() || `${Date.now()}-${Math.random()}`,
    file,
    url: URL.createObjectURL(file),
    presentationId: "",
    slide: "1",
    duration: 0,
    width: 0,
    height: 0,
    time: 0,
    loadError: "",
  };
}

function seekTo(video, time) {
  return new Promise((resolve, reject) => {
    const cleanup = () => {
      video.removeEventListener("seeked", onSeeked);
      video.removeEventListener("error", onError);
    };
    const onSeeked = () => {
      cleanup();
      resolve();
    };
    const onError = () => {
      cleanup();
      reject(new Error("動画を読み込めませんでした。"));
    };
    video.addEventListener("seeked", onSeeked);
    video.addEventListener("error", onError);
    video.currentTime = time;
  });
}

// The frame shown in the player, at the video's own size and without bars, as PNG.
async function captureFrame(video) {
  video.pause();
  const time = video.currentTime;
  if (video.readyState < 2 || video.seeking) await seekTo(video, time);

  const canvas = document.createElement("canvas");
  canvas.width = video.videoWidth;
  canvas.height = video.videoHeight;
  canvas.getContext("2d").drawImage(video, 0, 0, canvas.width, canvas.height);
  const blob = await new Promise((resolve) => canvas.toBlob(resolve, "image/png"));
  if (!blob) throw new Error("サムネイル用のコマを画像にできませんでした。");
  return { blob, time };
}

function FramePicker({ item, disabled, videoRef, onChange }) {
  const playerRef = useRef(null);
  const posterSize = moviePosterSize(item.width, item.height);

  const setRef = (element) => {
    playerRef.current = element;
    videoRef(element);
  };

  const moveTo = (time) => {
    const video = playerRef.current;
    if (!video || !item.duration) return;
    const next = Math.min(Math.max(time, 0), item.duration);
    video.pause();
    video.currentTime = next;
    onChange({ time: next });
  };

  const syncTime = (event) => onChange({ time: event.currentTarget.currentTime });

  return (
    <div className="video-slide-picker">
      <video
        ref={setRef}
        className="video-slide-picker__video"
        src={item.url}
        controls
        preload="auto"
        playsInline
        onLoadedMetadata={(event) => {
          const video = event.currentTarget;
          onChange({
            duration: video.duration,
            width: video.videoWidth,
            height: video.videoHeight,
            time: video.currentTime,
            loadError: "",
          });
        }}
        onTimeUpdate={syncTime}
        onSeeked={syncTime}
        onError={() => onChange({ loadError: "このブラウザで再生できない動画です。" })}
      />

      {item.loadError ? (
        <div className="lecture-tool-alert">{item.loadError}</div>
      ) : (
        <>
          <input
            className="video-slide-picker__seek"
            type="range"
            min={0}
            max={item.duration || 0}
            step={FRAME_SECONDS}
            value={item.time}
            onChange={(event) => moveTo(Number(event.target.value))}
            disabled={disabled || !item.duration}
            aria-label="サムネイルにする位置"
          />
          <div className="video-slide-picker__controls">
            {[
              ["-1秒", -1],
              ["-1コマ", -FRAME_SECONDS],
              ["+1コマ", FRAME_SECONDS],
              ["+1秒", 1],
            ].map(([label, delta]) => (
              <button
                key={label}
                className="lecture-tool-button lecture-tool-button--small"
                type="button"
                onClick={() => moveTo(item.time + delta)}
                disabled={disabled || !item.duration}
              >
                {label}
              </button>
            ))}
            <span className="video-slide-picker__time">
              {formatTime(item.time)} / {formatTime(item.duration)}
            </span>
          </div>
          <div className="video-slide-picker__meta">
            {posterSize
              ? `表示中のコマから作成: movie01-poster.png ${posterSize[0]}×${posterSize[1]}（黒帯なし） / poster.png 1024×768 / thumb.png 200×150`
              : "動画を読み込み中"}
          </div>
        </>
      )}
    </div>
  );
}

export default function VideoSlideZipPage() {
  const fileInputRef = useRef(null);
  const videoRefs = useRef({});
  const itemsRef = useRef([]);
  const [items, setItems] = useState([]);
  const [dragOver, setDragOver] = useState(false);
  const [generating, setGenerating] = useState(false);
  const [error, setError] = useState("");
  const [csvCheck, setCsvCheck] = useState({ fileName: "", names: null, error: "" });
  const [result, setResult] = useState(null);

  itemsRef.current = items;
  useEffect(() => () => itemsRef.current.forEach((item) => URL.revokeObjectURL(item.url)), []);

  const updateItem = (itemId, changes) => {
    setItems((current) => current.map((item) => (item.id === itemId ? { ...item, ...changes } : item)));
  };

  const addFiles = (fileList) => {
    const selectedFiles = Array.from(fileList || []);
    if (!selectedFiles.length) return;

    const existingKeys = new Set(items.map((item) => fileKey(item.file)));
    const additions = selectedFiles
      .filter(isMp4)
      .filter((file) => !existingKeys.has(fileKey(file)))
      .map(createVideoItem);

    if (selectedFiles.some((file) => !isMp4(file))) {
      setError("MP4以外のファイルは追加されませんでした。");
    } else if (!additions.length) {
      setError("選択した動画はすでに追加されています。");
    } else {
      setError("");
    }

    if (!additions.length) return;
    setResult(null);
    setItems((current) => [...current, ...additions]);
  };

  const removeItems = (itemIds) => {
    const ids = new Set(itemIds);
    items.filter((item) => ids.has(item.id)).forEach((item) => URL.revokeObjectURL(item.url));
    ids.forEach((id) => delete videoRefs.current[id]);
    setItems((current) => current.filter((item) => !ids.has(item.id)));
    setResult(null);
    setError("");
  };

  const changeSetting = (itemId, changes) => {
    updateItem(itemId, changes);
    setResult(null);
  };

  const handleCsvChange = async (file) => {
    if (!file) return;
    try {
      const names = readCsvNames(await file.text());
      setCsvCheck({ fileName: file.name, names, error: "" });
      setError("");
    } catch (err) {
      setCsvCheck({ fileName: file.name, names: null, error: err?.message || "CSVを読み込めませんでした。" });
    }
  };

  const slideNames = items.map((item) => {
    const presentationId = normalizePresentationId(item.presentationId);
    const slide = parseSlideNumber(item.slide);
    return presentationId && slide ? slideZipBaseName(presentationId, slide) : "";
  });
  const nameKeys = slideNames.map((name) => name.toLocaleLowerCase());
  const duplicateNames = [
    ...new Set(slideNames.filter((name, index) => name && nameKeys.indexOf(nameKeys[index]) !== index)),
  ];
  const hasInvalidId = items.some((item) => !normalizePresentationId(item.presentationId));
  const hasInvalidSlide = items.some((item) => !parseSlideNumber(item.slide));
  const unplayable = items.filter((item) => item.loadError);
  const loading = items.some((item) => !item.loadError && !item.duration);
  const validationMessage = !items.length
    ? ""
    : unplayable.length
      ? `再生できない動画があります: ${unplayable.map((item) => item.file.name).join(", ")}`
      : duplicateNames.length
        ? `スライドZIP名が重複しています: ${duplicateNames.join(", ")}`
        : hasInvalidId
          ? "すべての動画にPresentation IDを入力してください。"
          : hasInvalidSlide
            ? `スライド番号は1〜${MAX_SLIDE_NUMBER}の数字で入力してください。`
            : "";
  const csvNameSet = csvCheck.names ? new Set(csvCheck.names) : null;
  const expectedNames = slideNames.filter(Boolean);
  const missingCsvNames = csvNameSet ? [...new Set(expectedNames.filter((name) => !csvNameSet.has(name)))] : [];
  const canGenerate = Boolean(items.length && !validationMessage && !loading && !generating);

  const generate = async () => {
    if (!canGenerate) return;
    setGenerating(true);
    setError("");
    setResult(null);

    try {
      const formData = new FormData();
      const times = [];
      for (const item of items) {
        const video = videoRefs.current[item.id];
        if (!video) throw new Error(`${item.file.name} のプレーヤーが見つかりません。`);
        let frame;
        try {
          frame = await captureFrame(video);
        } catch (err) {
          throw new Error(`${item.file.name}: ${err?.message || "サムネイル用のコマを取得できませんでした。"}`);
        }
        times.push(frame.time);
        updateItem(item.id, { time: frame.time });
        formData.append("videos", item.file, item.file.name);
        formData.append("frames", frame.blob, "frame.png");
      }
      formData.append(
        "slides",
        JSON.stringify(
          items.map((item) => ({ presentationId: item.presentationId.trim(), slide: parseSlideNumber(item.slide) })),
        ),
      );

      const response = await fetch(`${API_BASE}/video-slide-tool/generate-batch`, {
        method: "POST",
        body: formData,
      });
      const payload = await response.json().catch(() => null);
      if (!response.ok) throw new Error(errorMessage(payload, "ZIP生成に失敗しました。"));

      setResult({
        ...payload,
        results: Array.isArray(payload?.results)
          ? payload.results.map((resultItem, index) => ({
            ...resultItem,
            sourceName: items[index]?.file.name || resultItem.slideName,
            time: times[index],
          }))
          : [],
      });
    } catch (err) {
      setError(err?.message || "ZIP生成に失敗しました。");
    } finally {
      setGenerating(false);
    }
  };

  const generateButton = (
    <button
      className="lecture-tool-button lecture-tool-button--primary"
      type="button"
      onClick={generate}
      disabled={!canGenerate}
    >
      {generating ? "生成中" : "ZIPを生成"}
    </button>
  );

  return (
    <div className="lecture-tool-page">
      <div className="lecture-tool-page__inner">
        <header className="lecture-tool-header">
          <div>
            <h1 className="lecture-tool-header__title">Shared付き動画スライド</h1>
            <div className="lecture-tool-header__sub">
              動画をそのままmovie01.mp4に入れ、選んだコマからサムネイルを作ってスライドZIPを生成します。
            </div>
          </div>
          <div className="lecture-tool-actions pdf-slide-actions">{generateButton}</div>
        </header>

        {error ? <div className="lecture-tool-alert">{error}</div> : null}
        {validationMessage ? <div className="lecture-tool-alert">{validationMessage}</div> : null}

        <div className="pdf-slide-grid">
          <section className="lecture-tool-panel lecture-tool-panel--wide">
            <div className="lecture-tool-panel__inner">
              <div className="lecture-tool-panel__head">
                <div>
                  <h2 className="lecture-tool-panel__title">動画追加</h2>
                  <div className="lecture-tool-panel__sub">
                    エンコード済みのMP4を追加してください。動画は変換せずにそのまま入れます。
                  </div>
                </div>
                {items.length ? (
                  <button
                    className="lecture-tool-button lecture-tool-button--small"
                    type="button"
                    onClick={() => removeItems(items.map((item) => item.id))}
                    disabled={generating}
                  >
                    すべて削除
                  </button>
                ) : null}
              </div>
              <div
                className={`lecture-tool-drop${dragOver ? " lecture-tool-drop--active" : ""}${generating ? " lecture-tool-drop--disabled" : ""}`}
                onClick={() => {
                  if (!generating) fileInputRef.current?.click();
                }}
                onDragOver={(event) => {
                  event.preventDefault();
                  if (!generating) setDragOver(true);
                }}
                onDragLeave={() => setDragOver(false)}
                onDrop={(event) => {
                  event.preventDefault();
                  setDragOver(false);
                  if (!generating) addFiles(event.dataTransfer.files);
                }}
                role="button"
                tabIndex={0}
              >
                <div className="lecture-tool-drop__title">
                  {items.length ? `${items.length}件の動画を追加済み` : "MP4を複数選択 または ドラッグ&ドロップ"}
                </div>
                <div className="lecture-tool-drop__sub">選択後も動画を追加できます。</div>
                <input
                  ref={fileInputRef}
                  className="lecture-tool-hidden-input"
                  type="file"
                  accept="video/mp4,.mp4"
                  multiple
                  onChange={(event) => {
                    addFiles(event.target.files);
                    event.target.value = "";
                  }}
                  disabled={generating}
                />
              </div>
            </div>
          </section>

          {items.length ? (
            <section className="lecture-tool-panel lecture-tool-panel--wide pdf-slide-settings-panel">
              <div className="lecture-tool-panel__inner">
                <div className="lecture-tool-panel__head">
                  <div>
                    <h2 className="lecture-tool-panel__title">動画ごとの設定</h2>
                    <div className="lecture-tool-panel__sub">
                      Presentation IDとスライド番号を入力し、シークバーでサムネイルにするコマを選びます。
                    </div>
                  </div>
                  <span className="lecture-tool-progress__badge">{items.length}件</span>
                </div>

                <div className="pdf-slide-csv-check">
                  <div className="pdf-slide-csv-check__head">
                    <div>
                      <h3 className="pdf-slide-csv-check__title">CSV Nameチェック</h3>
                      <div className="lecture-tool-panel__sub">
                        CSVのName列にスライドZIP名（拡張子なし）が全部あるか確認します。
                      </div>
                    </div>
                    <label className="lecture-tool-button lecture-tool-button--small pdf-slide-csv-check__button">
                      CSVを選択
                      <input
                        className="lecture-tool-hidden-input"
                        type="file"
                        accept=".csv,text/csv"
                        onChange={(event) => {
                          handleCsvChange(event.target.files?.[0]);
                          event.target.value = "";
                        }}
                        disabled={generating}
                      />
                    </label>
                  </div>

                  {csvCheck.fileName ? (
                    <div className="pdf-slide-csv-check__meta">
                      {csvCheck.fileName}
                      {csvCheck.names ? ` / ${csvCheck.names.length}件のName` : ""}
                    </div>
                  ) : null}
                  {csvCheck.error ? <div className="lecture-tool-alert">{csvCheck.error}</div> : null}
                  {csvNameSet && !csvCheck.error ? (
                    !expectedNames.length ? (
                      <div className="pdf-slide-csv-check__meta">チェック対象のスライドZIP名がまだありません。</div>
                    ) : missingCsvNames.length ? (
                      <div className="pdf-slide-csv-check__missing">
                        <div className="pdf-slide-csv-check__missing-title">
                          CSVのNameにないスライドZIP名（拡張子なし）: {missingCsvNames.length}件
                        </div>
                        <div className="pdf-slide-csv-check__missing-list">
                          {missingCsvNames.map((name) => (
                            <code className="pdf-slide-csv-check__missing-item" key={name}>
                              {name}
                            </code>
                          ))}
                        </div>
                      </div>
                    ) : (
                      <div className="pdf-slide-csv-check__ok">
                        追加済み動画のスライドZIP名はすべてCSVのNameにあります。
                      </div>
                    )
                  ) : null}
                </div>

                <div className="pdf-slide-document-list">
                  {items.map((item, index) => (
                    <article className="pdf-slide-document-field" key={item.id}>
                      <div className="pdf-slide-document-field__head">
                        <div className="pdf-slide-document__heading">
                          <span className="pdf-slide-document__number">
                            動画 {String(index + 1).padStart(2, "0")}
                          </span>
                          <div>
                            <h3 className="pdf-slide-document__filename">{item.file.name}</h3>
                            <div className="lecture-tool-panel__sub">
                              {formatSize(item.file.size)}
                              {item.width ? ` / ${item.width}×${item.height} / ${formatTime(item.duration)}` : ""}
                            </div>
                          </div>
                        </div>
                        <button
                          className="lecture-tool-button lecture-tool-button--small"
                          type="button"
                          onClick={() => removeItems([item.id])}
                          disabled={generating}
                        >
                          削除
                        </button>
                      </div>

                      <div className="pdf-slide-document__config video-slide-config">
                        <label className="lecture-tool-select-label">
                          Presentation ID
                          <input
                            className="lecture-tool-search"
                            value={item.presentationId}
                            onChange={(event) => changeSetting(item.id, { presentationId: event.target.value })}
                            placeholder="minjuvi-fl_slide_MIN355P"
                            disabled={generating}
                          />
                        </label>
                        <label className="lecture-tool-select-label">
                          スライド番号
                          <input
                            className="lecture-tool-search"
                            type="number"
                            min="1"
                            max={MAX_SLIDE_NUMBER}
                            value={item.slide}
                            onChange={(event) => changeSetting(item.id, { slide: event.target.value })}
                            disabled={generating}
                          />
                        </label>
                        <label className="lecture-tool-select-label">
                          スライドZIP名
                          <div className="pdf-slide-name-preview">
                            {slideZipBaseName(item.presentationId, parseSlideNumber(item.slide) || 1)}.zip
                          </div>
                        </label>
                      </div>

                      <FramePicker
                        item={item}
                        disabled={generating}
                        videoRef={(element) => {
                          if (element) videoRefs.current[item.id] = element;
                        }}
                        onChange={(changes) => updateItem(item.id, changes)}
                      />
                    </article>
                  ))}
                </div>
              </div>
            </section>
          ) : null}

          <section className="lecture-tool-panel lecture-tool-panel--wide pdf-slide-result-panel">
            <div className="lecture-tool-panel__inner">
              <div className="lecture-tool-panel__head">
                <div>
                  <h2 className="lecture-tool-panel__title">生成結果</h2>
                  <div className="lecture-tool-panel__sub">動画ごとのスライドZIP、または全動画一括でダウンロードできます。</div>
                </div>
                {generateButton}
              </div>

              {generating ? (
                <div className="lecture-tool-progress">
                  <div className="lecture-tool-progress__head">
                    <div>
                      <div className="lecture-tool-progress__title">一括生成中</div>
                      <div className="lecture-tool-progress__current">
                        動画を送り、選んだコマからサムネイルを作ってスライドZIPにしています。
                      </div>
                    </div>
                    <span className="lecture-tool-progress__badge">実行中</span>
                  </div>
                </div>
              ) : result ? (
                <div className="pdf-slide-result-groups">
                  <section className="pdf-slide-result-group">
                    <h3 className="pdf-slide-result-group__title">動画ごと</h3>
                    <div className="pdf-slide-result-list">
                      {result.results.map((item) => (
                        <div className="pdf-slide-result" key={item.filename}>
                          <div>
                            <div className="pdf-slide-result__title">{item.slideName}</div>
                            <div className="pdf-slide-result__source">{item.sourceName}</div>
                            <div className="pdf-slide-result__meta">
                              サムネイル {formatTime(item.time)} / movie01-poster.png {item.posterSize?.join("×")} / {formatSize(item.size)}
                            </div>
                          </div>
                          <a
                            className="lecture-tool-button lecture-tool-button--primary"
                            href={downloadUrl(item.downloadUrl)}
                            download={item.filename}
                          >
                            スライドZIP
                          </a>
                        </div>
                      ))}
                    </div>
                  </section>

                  <section className="pdf-slide-result-group">
                    <h3 className="pdf-slide-result-group__title">全動画一括</h3>
                    <div className="pdf-slide-result pdf-slide-result--batch">
                      <div>
                        <div className="pdf-slide-result__title">{result.batch.filename}</div>
                        <div className="pdf-slide-result__meta">
                          {result.videoCount}本 / Presentation IDごとのフォルダ分け / {formatSize(result.batch.size)}
                        </div>
                      </div>
                      <a
                        className="lecture-tool-button lecture-tool-button--primary"
                        href={downloadUrl(result.batch.downloadUrl)}
                        download={result.batch.filename}
                      >
                        一括ZIP
                      </a>
                    </div>
                  </section>
                </div>
              ) : (
                <div className="lecture-tool-empty">
                  動画を追加し、Presentation IDとサムネイルにするコマを選んでください。
                </div>
              )}
            </div>
          </section>
        </div>
      </div>
    </div>
  );
}
