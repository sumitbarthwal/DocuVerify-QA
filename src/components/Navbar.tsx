import React, { useState, useRef } from 'react';
import {
  ShieldCheck,
  Upload,
  Download,
  FileText,
  RotateCcw,
  RotateCw,
  Sliders,
  Printer,
  ChevronDown,
  Layers,
  History,
  Eye,
  Play,
  FileCode,
  FileSpreadsheet,
  FileJson,
  Loader2,
  FolderGit2,
  Lock,
} from 'lucide-react';
import { ReportStats, SampleReport, RecentFileRecord } from '../types';
import { SAMPLE_REPORTS } from '../services/sampleReports';
import { formatRelativeTime } from '../services/autoSaveService';

interface NavbarProps {
  filename: string;
  stats: ReportStats;
  canUndo: boolean;
  canRedo: boolean;
  onUndo: () => void;
  onRedo: () => void;
  onSelectSample: (sample: SampleReport) => void;
  onFileUpload: (e: React.ChangeEvent<HTMLInputElement>) => void;
  onExportWord: () => void;
  onExportMarkdown: () => void;
  onExportText: () => void;
  onExportPDF: () => void;
  onExportRTF: () => void;
  onExportHTML: () => void;
  onExportCSV: () => void;
  onExportJSON: () => void;
  onPrintCertificate: () => void;
  onOpenPrivacyModal: () => void;
  onOpenSettingsModal: () => void;
  onOpenSummaryModal: () => void;
  onOpenMetricCrossCheckerModal?: () => void;
  activeMobileTab: 'editor' | 'qa';
  onToggleMobileTab: (tab: 'editor' | 'qa') => void;
  totalIssuesCount: number;
  recentFiles: RecentFileRecord[];
  onQuickLoadRecent: (file: RecentFileRecord) => void;
  onReworkRecent: (file: RecentFileRecord) => void;
  onViewRecent: (file: RecentFileRecord) => void;
  onDownloadRecent: (file: RecentFileRecord) => void;
  onOpenRecentModal: () => void;
  autoSaveTimestamp: number | null;
  onTriggerAiScan?: () => void;
  isAiScanning?: boolean;
  aiAvailable?: boolean;
  onOpenExportPreview?: () => void;
  onOpenAddinModal?: () => void;
  onOpenGitHubModal?: () => void;
  onOpenIntelligenceModal?: () => void;
}

export const Navbar: React.FC<NavbarProps> = ({
  filename,
  stats,
  canUndo,
  canRedo,
  onUndo,
  onRedo,
  onSelectSample,
  onFileUpload,
  onExportWord,
  onExportMarkdown,
  onExportText,
  onExportPDF,
  onExportRTF,
  onExportHTML,
  onExportCSV,
  onExportJSON,
  onPrintCertificate,
  onOpenPrivacyModal,
  onOpenSettingsModal,
  onOpenSummaryModal,
  onOpenMetricCrossCheckerModal,
  activeMobileTab,
  onToggleMobileTab,
  totalIssuesCount,
  recentFiles,
  onQuickLoadRecent,
  onReworkRecent,
  onViewRecent,
  onDownloadRecent,
  onOpenRecentModal,
  autoSaveTimestamp,
  onTriggerAiScan,
  isAiScanning = false,
  onOpenExportPreview,
  onOpenAddinModal,
  onOpenGitHubModal,
  onOpenIntelligenceModal,
}) => {
  const [exportOpen, setExportOpen] = useState(false);
  const [samplesOpen, setSamplesOpen] = useState(false);
  const [recentOpen, setRecentOpen] = useState(false);
  const fileInputRef = useRef<HTMLInputElement>(null);

  const getScoreColor = (score: number) => {
    if (score >= 85) return 'text-emerald-700 bg-emerald-50 border-emerald-200';
    if (score >= 70) return 'text-amber-700 bg-amber-50 border-amber-200';
    return 'text-rose-700 bg-rose-50 border-rose-200';
  };

  const top3WorkedFiles = recentFiles.slice(0, 3);

  const crossCheckIssueCount =
    (stats.tableAudits?.filter((t: any) => t.status === 'mismatch').length || 0) +
    (stats.timelineEvents?.filter((t: any) => t.anomaly).length || 0) +
    (stats.dualPairs?.filter((d: any) => !d.isMatch).length || 0) +
    (stats.citationItems?.filter((c: any) => c.status === 'missing_definition').length || 0);

  return (
    <header className="bg-white border-b border-slate-200 sticky top-0 z-30 select-none">
      <div className="w-full px-3 sm:px-5 h-14 flex items-center justify-between gap-2">
        {/* Left: Brand & Document Name */}
        <div className="flex items-center gap-2.5 min-w-0">
          <div className="w-8 h-8 rounded-lg bg-blue-600 flex items-center justify-center text-white shrink-0">
            <ShieldCheck className="w-4 h-4" />
          </div>
          <div className="hidden sm:block min-w-0">
            <div className="flex items-center gap-2">
              <span className="font-bold text-slate-900 tracking-tight text-sm leading-none whitespace-nowrap">
                Chingham&apos;s DocuVerify
              </span>
              {autoSaveTimestamp && (
                <span
                  className="text-[11px] text-slate-400 whitespace-nowrap"
                  title={`Saved at ${new Date(autoSaveTimestamp).toLocaleTimeString()}`}
                >
                  Saved
                </span>
              )}
            </div>
            <p className="text-xs text-slate-500 truncate max-w-[240px] mt-0.5" title={filename}>
              {filename}
            </p>
          </div>
        </div>

        {/* Mobile View Switcher */}
        <div className="flex md:hidden bg-slate-100 p-0.5 rounded-lg border border-slate-200">
          <button
            type="button"
            onClick={() => onToggleMobileTab('editor')}
            className={`px-3 py-1 rounded-md text-xs font-medium transition ${
              activeMobileTab === 'editor' ? 'bg-white text-slate-900 shadow-2xs' : 'text-slate-600'
            }`}
          >
            Document
          </button>
          <button
            type="button"
            onClick={() => onToggleMobileTab('qa')}
            className={`px-3 py-1 rounded-md text-xs font-medium flex items-center gap-1 transition ${
              activeMobileTab === 'qa' ? 'bg-white text-slate-900 shadow-2xs' : 'text-slate-600'
            }`}
          >
            <span>Issues</span>
            {totalIssuesCount > 0 && (
              <span className="text-[11px] font-bold text-rose-600 tabular-nums">{totalIssuesCount}</span>
            )}
          </button>
        </div>

        {/* Right: Clean Single-Row Controls */}
        <div className="flex items-center gap-1.5 shrink-0">
          {/* Undo / Redo */}
          <div className="hidden lg:flex items-center border-r border-slate-200 pr-2 mr-0.5 gap-0.5">
            <button
              id="btn-undo"
              type="button"
              onClick={onUndo}
              disabled={!canUndo}
              className={`p-1.5 rounded hover:bg-slate-100 transition ${canUndo ? 'text-slate-700' : 'text-slate-300 cursor-not-allowed'}`}
              title="Undo (Ctrl+Z)"
            >
              <RotateCcw className="w-4 h-4" />
            </button>
            <button
              id="btn-redo"
              type="button"
              onClick={onRedo}
              disabled={!canRedo}
              className={`p-1.5 rounded hover:bg-slate-100 transition ${canRedo ? 'text-slate-700' : 'text-slate-300 cursor-not-allowed'}`}
              title="Redo (Ctrl+Y)"
            >
              <RotateCw className="w-4 h-4" />
            </button>
          </div>

          {/* Score */}
          <button
            id="btn-quality-score"
            type="button"
            onClick={onOpenSummaryModal}
            className={`flex items-center gap-1.5 px-2.5 py-1 rounded-lg border text-xs font-semibold transition whitespace-nowrap tabular-nums ${getScoreColor(stats.qualityScore)}`}
            title="View QA Summary"
          >
            <span>Score {stats.qualityScore}/100</span>
          </button>

          {/* Metrics & Cross-Checks */}
          {onOpenMetricCrossCheckerModal && (
            <button
              id="btn-metric-cross-checker"
              type="button"
              onClick={onOpenMetricCrossCheckerModal}
              className="hidden xl:flex items-center gap-1.5 px-2.5 py-1 rounded-lg border border-slate-200 bg-white hover:bg-slate-50 text-slate-700 text-xs font-medium transition whitespace-nowrap"
              title="Compare figures across document sections"
            >
              <Layers className="w-3.5 h-3.5 text-slate-500" />
              <span>Metrics</span>
              {(stats.continuity?.conflictingMetricsFound ?? 0) > 0 && (
                <span className="text-[11px] font-bold text-rose-600 tabular-nums">
                  ({stats.continuity.conflictingMetricsFound})
                </span>
              )}
            </button>
          )}

          {onOpenIntelligenceModal && (
            <button
              id="btn-doc-intelligence-center"
              type="button"
              onClick={onOpenIntelligenceModal}
              className="hidden lg:flex items-center gap-1.5 px-2.5 py-1 rounded-lg border border-slate-200 bg-white hover:bg-slate-50 text-slate-700 text-xs font-medium transition whitespace-nowrap"
              title="Check table totals, timeline dates, and citations"
            >
              <span>Cross-Checks</span>
              {crossCheckIssueCount > 0 && (
                <span className="text-[11px] font-bold text-rose-600 tabular-nums">({crossCheckIssueCount})</span>
              )}
            </button>
          )}

          {onTriggerAiScan && (
            <button
              id="btn-ai-extended-scan"
              type="button"
              onClick={onTriggerAiScan}
              disabled={isAiScanning}
              className="hidden xl:flex items-center gap-1.5 px-2.5 py-1 rounded-lg border border-slate-200 bg-white hover:bg-slate-50 text-slate-700 text-xs font-medium transition whitespace-nowrap disabled:opacity-50"
              title="Run AI check"
            >
              {isAiScanning && <Loader2 className="w-3.5 h-3.5 animate-spin text-blue-600" />}
              <span>{isAiScanning ? 'Checking...' : 'AI Check'}</span>
            </button>
          )}

          {onOpenAddinModal && (
            <button
              id="btn-native-addin-hub"
              type="button"
              onClick={onOpenAddinModal}
              className="hidden lg:flex items-center gap-1.5 px-2.5 py-1 rounded-lg border border-slate-200 bg-white hover:bg-slate-50 text-slate-700 text-xs font-medium transition whitespace-nowrap"
              title="Microsoft Word Add-in"
            >
              <span>Word Add-in</span>
            </button>
          )}

          {/* Recent Files */}
          <div className="relative">
            <button
              id="btn-recent-files"
              type="button"
              onClick={() => {
                setRecentOpen(!recentOpen);
                setSamplesOpen(false);
                setExportOpen(false);
              }}
              className="flex items-center gap-1 px-2.5 py-1 text-xs font-medium text-slate-700 bg-slate-100 hover:bg-slate-200 rounded-lg transition whitespace-nowrap"
              title="Recent documents"
            >
              <History className="w-3.5 h-3.5 text-slate-600" />
              <span className="hidden sm:inline">Recent</span>
              <ChevronDown className="w-3 h-3 text-slate-400" />
            </button>

            {recentOpen && (
              <div
                className="absolute right-0 mt-2 w-80 sm:w-96 bg-white rounded-xl shadow-2xl border border-slate-200 py-2 z-40"
                onClick={(e) => e.stopPropagation()}
              >
                <div className="px-3 py-1 text-[11px] font-semibold text-slate-400 uppercase tracking-wider flex items-center justify-between border-b border-slate-100 pb-2">
                  <span>Recent Files</span>
                  <button
                    type="button"
                    onClick={() => {
                      setRecentOpen(false);
                      onOpenRecentModal();
                    }}
                    className="text-blue-600 hover:underline capitalize text-xs font-medium"
                  >
                    View All
                  </button>
                </div>

                {top3WorkedFiles.length === 0 ? (
                  <div className="px-4 py-6 text-center text-slate-400 text-xs">
                    No recent documents yet.
                  </div>
                ) : (
                  <div className="divide-y divide-slate-100 max-h-96 overflow-y-auto">
                    {top3WorkedFiles.map((file, idx) => (
                      <div key={file.id} className="p-3 hover:bg-slate-50 transition">
                        <div className="flex items-center gap-1.5">
                          <span className="text-[10px] font-semibold text-slate-400">#{idx + 1}</span>
                          <span className="text-xs font-semibold text-slate-800 truncate" title={file.filename}>
                            {file.filename}
                          </span>
                        </div>
                        <div className="flex items-center gap-2 text-[11px] text-slate-500 mt-0.5 tabular-nums">
                          <span>{formatRelativeTime(file.lastWorkedAt)}</span>
                          <span>•</span>
                          <span>{file.qualityScore}/100</span>
                          <span>•</span>
                          <span>{file.wordCount} words</span>
                        </div>
                        <div className="grid grid-cols-4 gap-1.5 mt-2 pt-2 border-t border-slate-100">
                          <button
                            type="button"
                            onClick={() => {
                              onQuickLoadRecent(file);
                              setRecentOpen(false);
                            }}
                            className="px-1.5 py-1 bg-blue-50 hover:bg-blue-100 text-blue-700 text-[11px] font-medium rounded flex items-center justify-center gap-1"
                          >
                            <Play className="w-3 h-3" />
                            <span>Load</span>
                          </button>
                          <button
                            type="button"
                            onClick={() => {
                              onReworkRecent(file);
                              setRecentOpen(false);
                            }}
                            className="px-1.5 py-1 bg-slate-100 hover:bg-slate-200 text-slate-700 text-[11px] font-medium rounded flex items-center justify-center gap-1"
                          >
                            <RotateCcw className="w-3 h-3" />
                            <span>Rework</span>
                          </button>
                          <button
                            type="button"
                            onClick={() => {
                              onViewRecent(file);
                              setRecentOpen(false);
                            }}
                            className="px-1.5 py-1 bg-slate-100 hover:bg-slate-200 text-slate-700 text-[11px] font-medium rounded flex items-center justify-center gap-1"
                          >
                            <Eye className="w-3 h-3" />
                            <span>View</span>
                          </button>
                          <button
                            type="button"
                            onClick={() => {
                              onDownloadRecent(file);
                              setRecentOpen(false);
                            }}
                            className="px-1.5 py-1 bg-emerald-50 hover:bg-emerald-100 text-emerald-700 text-[11px] font-medium rounded flex items-center justify-center gap-1"
                          >
                            <Download className="w-3 h-3" />
                            <span>Save</span>
                          </button>
                        </div>
                      </div>
                    ))}
                  </div>
                )}
              </div>
            )}
          </div>

          {/* Samples */}
          <div className="relative">
            <button
              id="btn-sample-reports"
              type="button"
              onClick={() => {
                setSamplesOpen(!samplesOpen);
                setExportOpen(false);
                setRecentOpen(false);
              }}
              className="flex items-center gap-1 px-2.5 py-1 text-xs font-medium text-slate-700 bg-slate-100 hover:bg-slate-200 rounded-lg transition whitespace-nowrap"
            >
              <FileText className="w-3.5 h-3.5 text-slate-500" />
              <span className="hidden sm:inline">Samples</span>
              <ChevronDown className="w-3 h-3 text-slate-400" />
            </button>

            {samplesOpen && (
              <div
                className="absolute right-0 mt-2 w-72 bg-white rounded-xl shadow-xl border border-slate-200 py-1.5 z-40"
                onClick={() => setSamplesOpen(false)}
              >
                <div className="px-3 py-1.5 text-[11px] font-semibold text-slate-400 uppercase tracking-wider">
                  Sample Documents
                </div>
                {SAMPLE_REPORTS.map((sample) => (
                  <button
                    key={sample.id}
                    type="button"
                    onClick={() => onSelectSample(sample)}
                    className="w-full text-left px-3 py-2 text-xs hover:bg-slate-50 transition flex flex-col gap-0.5"
                  >
                    <span className="font-semibold text-slate-800">{sample.title}</span>
                    <span className="text-[11px] text-slate-500 line-clamp-1">{sample.description}</span>
                  </button>
                ))}
              </div>
            )}
          </div>

          {/* Import */}
          <input
            ref={fileInputRef}
            type="file"
            accept=".docx,.doc,.pdf,.rtf,.html,.htm,.csv,.tsv,.json,.txt,.md,.markdown,.log"
            onChange={onFileUpload}
            className="hidden"
          />
          <button
            id="btn-upload-document"
            type="button"
            onClick={() => fileInputRef.current?.click()}
            className="flex items-center gap-1.5 px-2.5 py-1 text-xs font-medium text-slate-700 bg-slate-100 hover:bg-slate-200 rounded-lg transition whitespace-nowrap"
            title="Import Word (.docx), PDF, RTF, HTML, CSV, Text, or Markdown"
          >
            <Upload className="w-3.5 h-3.5 text-slate-600" />
            <span className="hidden sm:inline">Import</span>
          </button>

          {/* Export */}
          <div className="relative">
            <button
              id="btn-export-dropdown"
              type="button"
              onClick={() => {
                setExportOpen(!exportOpen);
                setSamplesOpen(false);
                setRecentOpen(false);
              }}
              className="flex items-center gap-1.5 px-3 py-1 text-xs font-semibold text-white bg-blue-600 hover:bg-blue-700 rounded-lg transition whitespace-nowrap"
            >
              <Download className="w-3.5 h-3.5" />
              <span>Export</span>
              <ChevronDown className="w-3 h-3 text-blue-200" />
            </button>

            {exportOpen && (
              <div
                className="absolute right-0 mt-2 w-64 bg-white rounded-xl shadow-xl border border-slate-200 py-1.5 z-40 max-h-[85vh] overflow-y-auto"
                onClick={() => setExportOpen(false)}
              >
                <div className="px-3 py-1 text-[11px] font-semibold text-slate-400 uppercase tracking-wider">
                  Export Document
                </div>

                {onOpenExportPreview && (
                  <button
                    id="btn-interactive-export-preview"
                    type="button"
                    onClick={() => {
                      setExportOpen(false);
                      onOpenExportPreview();
                    }}
                    className="w-full text-left px-3 py-2 text-xs text-blue-700 hover:bg-blue-50 flex items-center gap-2 font-semibold border-b border-slate-100"
                  >
                    <Eye className="w-4 h-4 text-blue-600 shrink-0" />
                    <span>Export &amp; Print Preview</span>
                  </button>
                )}

                <button
                  id="export-word-option"
                  type="button"
                  onClick={onExportWord}
                  className="w-full text-left px-3 py-2 text-xs text-slate-700 hover:bg-slate-50 flex items-center gap-2"
                >
                  <FileText className="w-4 h-4 text-blue-600" />
                  <div>
                    <span className="font-semibold text-slate-800 block">Microsoft Word (.docx)</span>
                    <span className="text-[10px] text-slate-400 block">Preserves original styles &amp; layout</span>
                  </div>
                </button>

                <button
                  id="export-pdf-option"
                  type="button"
                  onClick={onExportPDF}
                  className="w-full text-left px-3 py-2 text-xs text-slate-700 hover:bg-slate-50 flex items-center gap-2"
                >
                  <Printer className="w-4 h-4 text-rose-600" />
                  <span className="font-semibold text-slate-800">PDF Document (.pdf)</span>
                </button>

                <button
                  id="export-rtf-option"
                  type="button"
                  onClick={onExportRTF}
                  className="w-full text-left px-3 py-2 text-xs text-slate-700 hover:bg-slate-50 flex items-center gap-2"
                >
                  <FileText className="w-4 h-4 text-indigo-600" />
                  <span className="font-semibold text-slate-800">Rich Text (.rtf)</span>
                </button>

                <button
                  id="export-html-option"
                  type="button"
                  onClick={onExportHTML}
                  className="w-full text-left px-3 py-2 text-xs text-slate-700 hover:bg-slate-50 flex items-center gap-2"
                >
                  <FileCode className="w-4 h-4 text-amber-600" />
                  <span className="font-semibold text-slate-800">HTML (.html)</span>
                </button>

                <button
                  id="export-csv-option"
                  type="button"
                  onClick={onExportCSV}
                  className="w-full text-left px-3 py-2 text-xs text-slate-700 hover:bg-slate-50 flex items-center gap-2"
                >
                  <FileSpreadsheet className="w-4 h-4 text-emerald-600" />
                  <span className="font-semibold text-slate-800">Tables CSV (.csv)</span>
                </button>

                <button
                  id="export-markdown-option"
                  type="button"
                  onClick={onExportMarkdown}
                  className="w-full text-left px-3 py-2 text-xs text-slate-700 hover:bg-slate-50 flex items-center gap-2"
                >
                  <FileText className="w-4 h-4 text-slate-600" />
                  <span className="font-semibold text-slate-800">Markdown (.md)</span>
                </button>

                <button
                  id="export-text-option"
                  type="button"
                  onClick={onExportText}
                  className="w-full text-left px-3 py-2 text-xs text-slate-700 hover:bg-slate-50 flex items-center gap-2"
                >
                  <FileText className="w-4 h-4 text-slate-500" />
                  <span className="font-semibold text-slate-800">Plain Text (.txt)</span>
                </button>

                <button
                  id="export-json-option"
                  type="button"
                  onClick={onExportJSON}
                  className="w-full text-left px-3 py-2 text-xs text-slate-700 hover:bg-slate-50 flex items-center gap-2"
                >
                  <FileJson className="w-4 h-4 text-purple-600" />
                  <span className="font-semibold text-slate-800">Audit JSON (.json)</span>
                </button>

                {onOpenGitHubModal && (
                  <button
                    id="export-github-option"
                    type="button"
                    onClick={() => {
                      setExportOpen(false);
                      onOpenGitHubModal();
                    }}
                    className="w-full text-left px-3 py-2 text-xs text-slate-700 hover:bg-slate-50 flex items-center gap-2"
                  >
                    <FolderGit2 className="w-4 h-4 text-emerald-600" />
                    <span className="font-semibold text-slate-800">GitHub Package</span>
                  </button>
                )}

                <div className="border-t border-slate-100 my-1" />

                <button
                  id="export-certificate-option"
                  type="button"
                  onClick={onPrintCertificate}
                  className="w-full text-left px-3 py-2 text-xs text-emerald-700 hover:bg-slate-50 flex items-center gap-2 font-medium"
                >
                  <Printer className="w-4 h-4 text-emerald-600" />
                  <span>Print QA Certificate</span>
                </button>
              </div>
            )}
          </div>

          {/* Privacy info icon */}
          <button
            id="privacy-guarantee-badge"
            type="button"
            onClick={onOpenPrivacyModal}
            className="p-1.5 text-slate-500 hover:text-slate-800 hover:bg-slate-100 rounded-lg transition"
            title="Local processing privacy"
          >
            <Lock className="w-4 h-4" />
          </button>

          {/* Settings */}
          <button
            id="btn-rules-settings"
            type="button"
            onClick={onOpenSettingsModal}
            className="p-1.5 text-slate-600 hover:bg-slate-100 rounded-lg transition"
            title="QA Rules & Settings"
          >
            <Sliders className="w-4 h-4" />
          </button>
        </div>
      </div>
    </header>
  );
};
