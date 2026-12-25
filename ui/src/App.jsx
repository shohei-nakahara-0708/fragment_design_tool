import React from "react";
import { NavLink, Navigate, Route, Routes, useLocation } from "react-router-dom";

import JobListPage from "./pages/JobListPage.jsx";
import UploadPage from "./pages/UploadPage.jsx";
import JobEditorPage from "./pages/JobEditorPage.jsx";
import DiffPage from "./pages/DiffPage.jsx";
import LectureSearchGuidePage from "./pages/LectureSearchGuidePage.jsx";
import StampMailToolPage from "./pages/StampMailToolPage.jsx";
import BannerMailToolPage from "./pages/BannerMailToolPage.jsx";
import CslLectureToolPage from "./pages/CslLectureToolPage.jsx";
import CslMultichannelReportToolPage from "./pages/CslMultichannelReportToolPage.jsx";
import RegeneronFragmentsPage from "./pages/RegeneronFragmentsPage.jsx";
import RegeneronFragmentEditorPage from "./pages/RegeneronFragmentEditorPage.jsx";
import PdfSlideZipPage from "./pages/PdfSlideZipPage.jsx";
import VideoSlideZipPage from "./pages/VideoSlideZipPage.jsx";
import PdfDocumentZipPage from "./pages/PdfDocumentZipPage.jsx";
import FolderZipPage from "./pages/FolderZipPage.jsx";
import "./styles/shell.css";
import "./styles/pdf-slide.css";
import "./styles/folder-zip.css";
import "./styles/video-slide.css";

// デプロイ先は MSD のツールのみ・会社名なしで表示（ローカルは ui/.env で VITE_SHOW_ALL_TOOLS=true）
const SHOW_ALL_TOOLS = import.meta.env.VITE_SHOW_ALL_TOOLS === "true";

const NAV_GROUPS = [
  { id: "msd", company: "MSD", links: [
    ["/", "フラグメントデザイン", "デザイン生成・シート比較"],
    ["/lecture-search-guide", "講演会検索案内ツール", "ZIP生成・Vault登録"],
  ] },
  { id: "csl", company: "CSL", links: [
    ["/stamp-mail-tool", "スタンプメール生成", "HTML・images.zip生成"],
    ["/banner-mail-tool", "バナーメール生成", "バナー・images.zip生成"],
    ["/csl-lecture-tool", "講演会ツール生成", "講演会ツール・ZIP生成"],
    ["/csl-multichannel-report-tool", "マルチチャネルレポート", "CSV→JSON変換・クエリー"],
  ] },
  { id: "regeneron", company: "リジェネロン", links: [
    ["/regeneron-fragments", "フラグメント制作", "メール受信・バナー・ZIP生成"],
  ] },
  { id: "i", company: "I社", links: [
    ["/shared-slide-zip", "Shared付きスライド", "ZIP生成・タイトル抽出"],
    ["/shared-video-slide-zip", "Shared付き動画スライド", "動画ZIP生成・サムネイル選択"],
  ] },
  { id: "common", company: "全社共通", links: [
    ["/pdf-document-zip", "PDFスライド", "pdf.pdf形式ZIP生成"],
    ["/folder-zip", "フォルダZIP生成", "レガシーorモダン自動判定"],
  ] },
];

function AppShell({ children }) {
  const location = useLocation();
  const isFragmentActive =
    location.pathname === "/" ||
    location.pathname === "/fragment" ||
    location.pathname.startsWith("/upload") ||
    location.pathname.startsWith("/job/") ||
    location.pathname.startsWith("/diff");

  const renderLink = ([to, label, sub]) => (
    <NavLink key={to} to={to} className={({ isActive }) =>
      `app-sidebar__link${(to === "/" ? isFragmentActive : isActive) ? " app-sidebar__link--active" : ""}`
    }>
      <span className="app-sidebar__link-main">{label}</span>
      <span className="app-sidebar__link-sub">{sub}</span>
    </NavLink>
  );

  return (
    <div className="app-shell">
      <aside className="app-sidebar" aria-label="ツールナビゲーション">
        <div className="app-sidebar__brand">
          <div className="app-sidebar__eyebrow">tools</div>
          <div className="app-sidebar__title">制作支援ツール</div>
        </div>

        {SHOW_ALL_TOOLS ? (
          <nav className="app-sidebar__nav" aria-label="会社別ツール">
            {NAV_GROUPS.map((group) => (
              <section key={group.id} className="app-sidebar__group" aria-labelledby={`nav-company-${group.id}`}>
                <h2 id={`nav-company-${group.id}`} className="app-sidebar__company">{group.company}</h2>
                <div className="app-sidebar__group-links">
                  {group.links.map(renderLink)}
                </div>
              </section>
            ))}
          </nav>
        ) : (
          <nav className="app-sidebar__nav">
            {NAV_GROUPS[0].links.map(renderLink)}
          </nav>
        )}
      </aside>

      <main className="app-main">{children}</main>
    </div>
  );
}

export default function App() {
  return (
    <AppShell>
      <Routes>
        {/* フラグメントデザイン */}
        <Route path="/" element={<JobListPage />} />
        <Route path="/fragment" element={<JobListPage />} />
        <Route path="/regeneron-fragments" element={<RegeneronFragmentsPage />} />
        <Route path="/regeneron-fragments/:cardId" element={<RegeneronFragmentEditorPage />} />

        {/* アップロード */}
        <Route path="/upload" element={<UploadPage />} />

        {/* 編集 */}
        <Route path="/job/:jobId" element={<JobEditorPage />} />

        <Route path="/diff" element={<DiffPage />} />

        {/* 講演会検索案内ツール */}
        <Route path="/lecture-search-guide" element={<LectureSearchGuidePage />} />

        {/* CSLスタンプメール生成 */}
        <Route path="/stamp-mail-tool" element={<StampMailToolPage />} />

        {/* CSLバナーメール生成 */}
        <Route path="/banner-mail-tool" element={<BannerMailToolPage />} />

        {/* CSL講演会ツール生成 */}
        <Route path="/csl-lecture-tool" element={<CslLectureToolPage />} />

        {/* CSLマルチチャネルレポート変換 */}
        <Route path="/csl-multichannel-report-tool" element={<CslMultichannelReportToolPage />} />

        {/* Shared付きスライドZIP生成 */}
        <Route path="/shared-slide-zip" element={<PdfSlideZipPage />} />

        {/* Shared付き動画スライドZIP生成 */}
        <Route path="/shared-video-slide-zip" element={<VideoSlideZipPage />} />

        {/* PDF資料ZIP生成 */}
        <Route path="/pdf-document-zip" element={<PdfDocumentZipPage />} />

        {/* フォルダZIP生成 */}
        <Route path="/folder-zip" element={<FolderZipPage />} />

        {/* それ以外は一覧へ */}
        <Route path="*" element={<Navigate to="/" replace />} />
      </Routes>
    </AppShell>
  );
}
