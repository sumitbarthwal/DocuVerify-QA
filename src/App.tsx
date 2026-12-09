/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import React, { useState, useEffect, useCallback, useMemo, useRef } from 'react';
import { Navbar } from './components/Navbar';
import { DocumentEditor } from './components/DocumentEditor';
import { QASidebar } from './components/QASidebar';
import { PrivacyModal } from './components/PrivacyModal';
import { AuditSummaryModal } from './components/AuditSummaryModal';
import { SettingsModal } from './components/SettingsModal';
import { MetricCrossCheckerModal } from './components/MetricCrossCheckerModal';
import { RecentFilesModal } from './components/RecentFilesModal';
import { HeaderFooterModal } from './components/HeaderFooterModal';
import { ExportPreviewModal } from './components/ExportPreviewModal';
import { NativeAddinModal } from './components/NativeAddinModal';
import { WordTaskpaneSimulator } from './components/WordTaskpaneSimulator';
import { TaskpaneStandaloneView } from './components/TaskpaneStandaloneView';
import { GitHubDeployModal } from './components/GitHubDeployModal';
import { DocumentIntelligenceModal } from './components/DocumentIntelligenceModal';
import { detectOfficeHost } from './services/officeAddinService';
import { 
  QAIssue, 
  ReportStats, 
  RuleConfig, 
  SampleReport, 
  QACategory,
  RecentFileRecord
} from './types';
import { 
  runFullDocumentQA, 
  applySingleFix, 
  applyAllVerifiedFixes, 
  applyCategoryFixes, 
  DEFAULT_RULE_CONFIG 
} from './services/qaEngine';
import { runQAInBackground } from './services/qaWorkerClient';
import { SAMPLE_REPORTS } from './services/sampleReports';
import { printAuditCertificate } from './services/exportService';
import { 
  parseImportedDocument,
  exportToWordDocument,
  exportToPDF,
  exportToRTF,
  exportToHTMLDocument,
  exportToCSVExtract,
  exportToMarkdownFile,
  exportToPlainText,
  exportToAuditJSON
} from './services/documentFormatsService';
import {
  patchDocxArrayBuffer,
  createStandardDocxPackage,
  updateDocxHeaderFooter
} from './services/docxEngineService';
import { DocxInPlacePatchSignal } from './components/WordDocumentViewer';
import { 
  saveDraftToLocalStorage, 
  saveAutoSaveDocxBinary,
  loadAutoSaveDocxBinary,
  loadDraftFromLocalStorage, 
  clearDraftFromLocalStorage 
} from './services/autoSaveService';
import { 
  getRecentWorkedFiles, 
  saveRecentWorkedFile, 
  loadRecentFileDocxBuffer,
  deleteRecentWorkedFile, 
  clearAllRecentFiles 
} from './services/recentFilesService';
import { CheckCircle2, Loader2 } from 'lucide-react';
import { 
  checkAIServerStatus, 
  runAIExtendedAudit, 
  collectDocumentImagesForOcr,
  runImageOcrCrossCheck,
  AIServiceStatus 
} from './services/aiAuditService';

interface DocumentSnapshot {
  content: string;
  docxBuffer: ArrayBuffer | null;
}

export default function App() {
  // Initialize document state with realistic financial sample
  const [content, setContent] = useState<string>(SAMPLE_REPORTS[0].content);
  const [filename, setFilename] = useState<string>('Q3_Executive_Financial_Report.docx');
  const [isFileLoading, setIsFileLoading] = useState<boolean>(false);
  const [loadingMessage, setLoadingMessage] = useState<string>('Loading document...');

  // Atomic history stack for Undo / Redo (preserves both content and authentic OpenXML docxBuffer)
  const [history, setHistory] = useState<DocumentSnapshot[]>([
    { content: SAMPLE_REPORTS[0].content, docxBuffer: null },
  ]);
  const [historyIndex, setHistoryIndex] = useState<number>(0);

  // Configuration (persisted cleanly with custom dictionary)
  const [ruleConfig, setRuleConfig] = useState<RuleConfig>(() => {
    try {
      const saved = typeof window !== 'undefined' ? window.localStorage.getItem('docuverify_rule_config') : null;
      if (saved) {
        return { ...DEFAULT_RULE_CONFIG, ...JSON.parse(saved) };
      }
    } catch {
      // ignore storage errors
    }
    return DEFAULT_RULE_CONFIG;
  });

  useEffect(() => {
    try {
      if (typeof window !== 'undefined') {
        window.localStorage.setItem('docuverify_rule_config', JSON.stringify(ruleConfig));
      }
    } catch {
      // ignore storage errors
    }
  }, [ruleConfig]);

  // Selected issue & explicit jump trigger token
  const [selectedIssueId, setSelectedIssueId] = useState<string | null>(null);
  const [jumpRequestToken, setJumpRequestToken] = useState<number>(0);

  // Strict formatting lock & workspace layout controls
  const [strictFormatting, setStrictFormatting] = useState<boolean>(true);
  const [isSidebarCollapsed, setIsSidebarCollapsed] = useState<boolean>(false);
  const [sidebarWidth, setSidebarWidth] = useState<number>(380);
  const [isFullscreen, setIsFullscreen] = useState<boolean>(false);
  const isResizingRef = useRef<boolean>(false);

  // UI modal state
  const [activeMobileTab, setActiveMobileTab] = useState<'editor' | 'qa'>('editor');
  const [privacyModalOpen, setPrivacyModalOpen] = useState<boolean>(false);
  const [summaryModalOpen, setSummaryModalOpen] = useState<boolean>(false);
  const [settingsModalOpen, setSettingsModalOpen] = useState<boolean>(false);
  const [metricModalOpen, setMetricModalOpen] = useState<boolean>(false);
  const [recentModalOpen, setRecentModalOpen] = useState<boolean>(false);
  const [headerFooterModalOpen, setHeaderFooterModalOpen] = useState<boolean>(false);
  const [exportModalOpen, setExportModalOpen] = useState<boolean>(false);
  const [headerText, setHeaderText] = useState<string>('');
  const [footerText, setFooterText] = useState<string>('');
  const [toastMessage, setToastMessage] = useState<string | null>(null);

  // Original DOCX array buffer & extracted images for authentic Microsoft Word preview and export
  const [docxBuffer, setDocxBuffer] = useState<ArrayBuffer | null>(null);
  const [documentImages, setDocumentImages] = useState<Array<{ name: string; dataUrl: string }>>([]);
  const [inPlacePatchSignal, setInPlacePatchSignal] = useState<DocxInPlacePatchSignal | null>(null);
  const patchTokenRef = useRef<number>(0);

  // Track session resolution metrics for auto-save history
  const [sessionResolvedCount, setSessionResolvedCount] = useState<number>(0);
  const [sessionBaselineTotal, setSessionBaselineTotal] = useState<number>(0);

  // Auto-Save timestamp
  const [autoSaveTimestamp, setAutoSaveTimestamp] = useState<number | null>(null);

  // Native Editor Add-in & Taskpane State
  const [addinModalOpen, setAddinModalOpen] = useState<boolean>(false);
  const [wordSimulatorOpen, setWordSimulatorOpen] = useState<boolean>(false);
  const [githubModalOpen, setGithubModalOpen] = useState<boolean>(false);
  const [intelligenceModalOpen, setIntelligenceModalOpen] = useState<boolean>(false);
  const [isTaskpaneMode, setIsTaskpaneMode] = useState<boolean>(() => {
    if (typeof window !== 'undefined') {
      return (
        window.location.pathname.toLowerCase().includes('taskpane') ||
        window.location.search.includes('taskpane') ||
        window.location.search.includes('addin')
      );
    }
    return false;
  });

  // Recent files state
  const [recentFiles, setRecentFiles] = useState<RecentFileRecord[]>(() => {
    return getRecentWorkedFiles();
  });

  // Track whether initial mount has loaded draft
  const initialMounted = useRef(false);

  // AI Extended Audit & Photo OCR State
  const [isAiScanning, setIsAiScanning] = useState<boolean>(false);
  const [isOcrScanning, setIsOcrScanning] = useState<boolean>(false);
  const [aiStatus, setAiStatus] = useState<AIServiceStatus | null>(null);
  const [aiIssues, setAiIssues] = useState<QAIssue[]>([]);
  const [ocrIssues, setOcrIssues] = useState<QAIssue[]>([]);
  const [loadingPercent, setLoadingPercent] = useState<number | null>(null);

  // Check AI backend capabilities on mount
  useEffect(() => {
    checkAIServerStatus().then((status) => {
      setAiStatus(status);
    });
  }, []);

  // Debounce QA engine execution on heavy documents to guarantee silky-smooth typing with zero frame drops
  const [debouncedContent, setDebouncedContent] = useState(content);
  const [qaResult, setQaResult] = useState<{ issues: QAIssue[]; stats: ReportStats }>(() =>
    runFullDocumentQA(SAMPLE_REPORTS[0].content, ruleConfig)
  );
  const [isQaScanning, setIsQaScanning] = useState<boolean>(false);

  useEffect(() => {
    // Immediate for small documents (< 20,000 characters), smooth debounce (220ms) for massive multi-page documents
    const delay = content.length > 20000 ? 220 : 40;
    const timer = setTimeout(() => {
      setDebouncedContent(content);
    }, delay);
    return () => clearTimeout(timer);
  }, [content]);

  // Execute QA Engine off the main thread in dedicated Web Worker whenever debounced content or config changes
  useEffect(() => {
    let cancelled = false;
    setIsQaScanning(true);

    const job = runQAInBackground(debouncedContent, ruleConfig);
    job.promise
      .then((result) => {
        if (!cancelled && result) {
          setQaResult(result);
        }
      })
      .catch((err) => {
        console.warn('Background QA worker notice:', err);
      })
      .finally(() => {
        if (!cancelled) {
          setIsQaScanning(false);
        }
      });

    return () => {
      cancelled = true;
      job.cancel();
    };
  }, [debouncedContent, ruleConfig]);

  // Combine offline deterministic issues with online AI & Photo OCR findings
  const combinedIssues = useMemo(() => {
    const flaggedTexts = new Set(qaResult.issues.map((i) => i.originalText.trim().toLowerCase()));
    const nonDuplicatedAi = aiIssues.filter((ai) => {
      if (!ai.originalText) return false;
      return !flaggedTexts.has(ai.originalText.trim().toLowerCase()) && debouncedContent.includes(ai.originalText);
    });
    const nonDuplicatedOcr = ocrIssues.filter((ocr) => {
      if (ocr.startOffset < 0) return true;
      return debouncedContent.includes(ocr.originalText);
    });
    return [...qaResult.issues, ...nonDuplicatedAi, ...nonDuplicatedOcr];
  }, [qaResult.issues, aiIssues, ocrIssues, debouncedContent]);

  const issues = combinedIssues;
  const stats = qaResult.stats;

  // Handler for triggering online AI extended scan
  const handleTriggerAiScan = async () => {
    if (isAiScanning) return;
    setIsAiScanning(true);
    showToast('Initiating Gemini 4 Flash extended deep audit...');

    try {
      const res = await runAIExtendedAudit(content, filename);
      if (res.success && res.issues) {
        setAiIssues(res.issues);
        showToast(`AI Extended Scan: ${res.issues.length} intelligent findings flagged!`);
      } else {
        showToast(`AI Scan notice: ${res.error || 'No additional issues found'}`);
      }
    } catch (err: any) {
      showToast(`AI Scan error: ${err.message}`);
    } finally {
      setIsAiScanning(false);
    }
  };

  // Explicit jump-to-phrase or jump-to-photo handler
  const handleJumpToIssue = useCallback((id: string | null) => {
    setSelectedIssueId(id);
    if (id) {
      setJumpRequestToken((t) => t + 1);
      setActiveMobileTab('editor');
    }
  }, []);

  // Handler for OCR extraction & calculation/text cross-checking across document photographs
  const handleTriggerPhotoOcrScan = async (singleImage?: {
    imageIndex: number;
    src: string;
    alt: string;
  }) => {
    if (isOcrScanning) return;
    setIsOcrScanning(true);
    showToast(
      singleImage
        ? `Running OCR cross-check on Photo ${singleImage.imageIndex + 1}...`
        : 'Scanning document photographs with OCR...'
    );

    try {
      const rootEl =
        typeof document !== 'undefined'
          ? (document.querySelector('.word-docx-preview-root') as HTMLElement | null)
          : null;
      const payloads = await collectDocumentImagesForOcr({
        docxBuffer,
        markdownContent: content,
        rootContainer: rootEl,
        singleImage,
      });

      if (payloads.length === 0) {
        showToast('No photographs found in this document to OCR-check.');
        return;
      }

      const res = await runImageOcrCrossCheck(content, payloads, filename);
      if (!res.success) {
        showToast(res.error || 'Could not complete photograph OCR cross-check.');
        return;
      }

      if (singleImage) {
        setOcrIssues((prev) => [
          ...prev.filter((iss) => iss.imageIndex !== singleImage.imageIndex),
          ...res.issues,
        ]);
      } else {
        setOcrIssues(res.issues);
      }

      if (res.issues.length > 0) {
        handleJumpToIssue(res.issues[0].id);
        showToast(`Photo OCR found ${res.issues.length} discrepancy/calculation item(s).`);
      } else {
        const readableCount = res.extractedImages.filter((e) => (e.extractedText || '').trim().length > 0).length;
        showToast(
          readableCount > 0
            ? `Photo OCR verified ${readableCount} photograph(s) — all figures & text match the document.`
            : `Scanned ${payloads.length} photograph(s) — no text or calculation mismatches detected.`
        );
      }
    } catch (err: any) {
      showToast(`Photo OCR error: ${err?.message || 'Unexpected error'}`);
    } finally {
      setIsOcrScanning(false);
    }
  };

  // Initialize baseline total whenever document loads
  useEffect(() => {
    if (issues.length > 0 && sessionBaselineTotal === 0) {
      setSessionBaselineTotal(issues.length);
    }
  }, [issues, sessionBaselineTotal]);

  // Push atomic snapshot state to history stack
  const updateSnapshotWithHistory = useCallback(
    (newContent: string, nextBuffer: ArrayBuffer | null) => {
      setContent(newContent);
      setDocxBuffer(nextBuffer);
      setHistory((prev) => {
        const sliced = prev.slice(0, historyIndex + 1);
        return [...sliced, { content: newContent, docxBuffer: nextBuffer }];
      });
      setHistoryIndex((prev) => prev + 1);
    },
    [historyIndex]
  );

  // Push text change while retaining current docxBuffer
  const updateContentWithHistory = useCallback(
    (newContent: string) => {
      updateSnapshotWithHistory(newContent, docxBuffer);
    },
    [updateSnapshotWithHistory, docxBuffer]
  );



  // Desktop draggable resizer for QA sidebar width
  useEffect(() => {
    const handleMouseMove = (e: MouseEvent) => {
      if (!isResizingRef.current) return;
      const nextWidth = Math.min(620, Math.max(290, window.innerWidth - e.clientX - 16));
      setSidebarWidth(nextWidth);
    };
    const handleMouseUp = () => {
      if (isResizingRef.current) {
        isResizingRef.current = false;
        document.body.style.cursor = '';
        document.body.style.userSelect = '';
      }
    };
    window.addEventListener('mousemove', handleMouseMove);
    window.addEventListener('mouseup', handleMouseUp);
    return () => {
      window.removeEventListener('mousemove', handleMouseMove);
      window.removeEventListener('mouseup', handleMouseUp);
    };
  }, []);

  // Undo / Redo handlers (restore both content and authentic docxBuffer)
  const handleUndo = useCallback(() => {
    if (historyIndex > 0) {
      const newIdx = historyIndex - 1;
      const snap = history[newIdx];
      setHistoryIndex(newIdx);
      setContent(snap.content);
      setDocxBuffer(snap.docxBuffer);
      setSelectedIssueId(null);
      showToast('Action undone');
    }
  }, [historyIndex, history]);

  const handleRedo = useCallback(() => {
    if (historyIndex < history.length - 1) {
      const newIdx = historyIndex + 1;
      const snap = history[newIdx];
      setHistoryIndex(newIdx);
      setContent(snap.content);
      setDocxBuffer(snap.docxBuffer);
      setSelectedIssueId(null);
      showToast('Action redone');
    }
  }, [historyIndex, history]);

  // Keyboard shortcut listener for Ctrl+Z / Ctrl+Y
  useEffect(() => {
    const handleKeyDown = (e: KeyboardEvent) => {
      if ((e.ctrlKey || e.metaKey) && e.key === 'z') {
        if (e.shiftKey) {
          e.preventDefault();
          handleRedo();
        } else {
          e.preventDefault();
          handleUndo();
        }
      } else if ((e.ctrlKey || e.metaKey) && e.key === 'y') {
        e.preventDefault();
        handleRedo();
      }
    };
    window.addEventListener('keydown', handleKeyDown);
    return () => window.removeEventListener('keydown', handleKeyDown);
  }, [handleUndo, handleRedo]);

  const showToast = (msg: string) => {
    setToastMessage(msg);
    setTimeout(() => {
      setToastMessage((cur) => (cur === msg ? null : cur));
    }, 3200);
  };

  // -------------------------------------------------------------
  // AUTO-SAVE: Check and restore on first mount
  // -------------------------------------------------------------
  useEffect(() => {
    if (initialMounted.current) return;
    initialMounted.current = true;

    const savedDraft = loadDraftFromLocalStorage();
    if (savedDraft && savedDraft.content && savedDraft.content.trim().length > 0) {
      // Check if saved draft differs from default sample
      if (savedDraft.content !== SAMPLE_REPORTS[0].content) {
        setContent(savedDraft.content);
        setFilename(savedDraft.filename || 'Restored_Audit_Document.docx');
        if (savedDraft.headerText) setHeaderText(savedDraft.headerText);
        if (savedDraft.footerText) setFooterText(savedDraft.footerText);
        setHistory([{ content: savedDraft.content, docxBuffer: null }]);
        setHistoryIndex(0);
        setSessionResolvedCount(savedDraft.sessionResolvedCount || 0);
        setSessionBaselineTotal(savedDraft.sessionBaselineTotal || 0);
        setAutoSaveTimestamp(savedDraft.timestamp);

        loadAutoSaveDocxBinary()
          .then((storedBuf) => {
            if (storedBuf) {
              setDocxBuffer(storedBuf);
              setHistory((prev) =>
                prev.length === 1 && prev[0].content === savedDraft.content
                  ? [{ ...prev[0], docxBuffer: storedBuf }]
                  : prev
              );
              return;
            }
            return createStandardDocxPackage(savedDraft.content, {
              title: (savedDraft.filename || 'Document').replace(/\.[^/.]+$/, ''),
              headerText: savedDraft.headerText,
              footerText: savedDraft.footerText,
            }).then((buf) => {
              setDocxBuffer(buf);
              setHistory((prev) =>
                prev.length === 1 && prev[0].content === savedDraft.content
                  ? [{ ...prev[0], docxBuffer: buf }]
                  : prev
              );
            });
          })
          .catch(() => {});

        showToast('Auto-saved audit draft restored from your last session');
        return;
      }
    }

    // Seed initial worked file into history if empty
    const currentRecent = getRecentWorkedFiles();
    if (currentRecent.length === 0) {
      const seeded = saveRecentWorkedFile({
        filename: 'Q3_Executive_Financial_Report.docx',
        content: SAMPLE_REPORTS[0].content,
        qualityScore: 88,
        issuesCount: 4,
        resolvedCount: 0,
        format: 'DOCX'
      });
      setRecentFiles(seeded);
    }

    // Generate initial authentic DOCX package for default sample
    createStandardDocxPackage(SAMPLE_REPORTS[0].content, {
      title: SAMPLE_REPORTS[0].title,
      headerText: `${SAMPLE_REPORTS[0].title} | QA Verification Draft`,
      footerText: "Chingham's DocuVerify Quality Assurance Engine",
    }).then((buf) => {
      setDocxBuffer(buf);
      setHistory((prev) =>
        prev.length === 1 && prev[0].content === SAMPLE_REPORTS[0].content
          ? [{ ...prev[0], docxBuffer: buf }]
          : prev
      );
    }).catch(() => {});
  }, []);

  // -------------------------------------------------------------
  // AUTO-SAVE: Debounced persistence on content/metrics/binary updates
  // -------------------------------------------------------------
  useEffect(() => {
    if (!initialMounted.current) return;

    const timer = setTimeout(() => {
      const now = Date.now();
      saveDraftToLocalStorage({
        content,
        filename,
        timestamp: now,
        sessionResolvedCount,
        sessionBaselineTotal,
        headerText,
        footerText,
      });
      void saveAutoSaveDocxBinary(docxBuffer);
      setAutoSaveTimestamp(now);

      // Also keep recent worked files + authentic binary in sync
      const updatedList = saveRecentWorkedFile({
        filename,
        content,
        qualityScore: stats.qualityScore,
        issuesCount: issues.length,
        resolvedCount: sessionResolvedCount,
        format: filename.split('.').pop()?.toUpperCase() || 'DOCX',
        headerText,
        footerText,
        docxBuffer,
      });
      setRecentFiles(updatedList);
    }, 900);

    return () => clearTimeout(timer);
  }, [content, filename, docxBuffer, sessionResolvedCount, sessionBaselineTotal, stats.qualityScore, issues.length, headerText, footerText]);

  // Sample report selection
  const handleSelectSample = (sample: SampleReport) => {
    setContent(sample.content);
    setFilename(`${sample.id}.docx`);
    setHistory([{ content: sample.content, docxBuffer: null }]);
    setHistoryIndex(0);
    setSelectedIssueId(null);
    setAiIssues([]);
    setOcrIssues([]);
    setSessionResolvedCount(0);
    setSessionBaselineTotal(0);

    // Create authentic DOCX package for Word Layout view
    createStandardDocxPackage(sample.content, {
      title: sample.title,
      headerText: `${sample.title} | QA Verification Draft`,
      footerText: "Chingham's DocuVerify Quality Assurance Engine",
    }).then((buf) => {
      setDocxBuffer(buf);
      setHistory((prev) =>
        prev.length === 1 && prev[0].content === sample.content
          ? [{ ...prev[0], docxBuffer: buf }]
          : prev
      );
    }).catch(() => {
      setDocxBuffer(null);
    });

    // Save to recent files
    const updated = saveRecentWorkedFile({
      filename: `${sample.id}.docx`,
      content: sample.content,
      qualityScore: 85,
      issuesCount: 5,
      resolvedCount: 0,
      format: 'DOCX',
    });
    setRecentFiles(updated);
    showToast(`Loaded sample: ${sample.title}`);
  };

  // -------------------------------------------------------------
  // RECENT FILES: Quick Load, Rework, View, Download (preserving authentic .docx binary via IndexedDB)
  // -------------------------------------------------------------
  const handleQuickLoadRecent = async (file: RecentFileRecord) => {
    setContent(file.content);
    setFilename(file.filename);
    if (file.headerText) setHeaderText(file.headerText);
    if (file.footerText) setFooterText(file.footerText);
    setHistory([{ content: file.content, docxBuffer: null }]);
    setHistoryIndex(0);
    setSelectedIssueId(null);
    setAiIssues([]);
    setOcrIssues([]);
    setSessionResolvedCount(file.resolvedCount || 0);
    setSessionBaselineTotal(file.issuesCount || 0);

    try {
      const storedBinary = await loadRecentFileDocxBuffer(file);
      const nextBuf =
        storedBinary ||
        (await createStandardDocxPackage(file.content, {
          title: file.filename.replace(/\.[^/.]+$/, ''),
          headerText: file.headerText,
          footerText: file.footerText,
        }));
      setDocxBuffer(nextBuf);
      setHistory((prev) =>
        prev.length === 1 && prev[0].content === file.content
          ? [{ ...prev[0], docxBuffer: nextBuf }]
          : prev
      );
    } catch {
      // ignore fallback error
    }

    // Bump to top of recent files
    const updated = saveRecentWorkedFile(file);
    setRecentFiles(updated);
    showToast(`Quick loaded: ${file.filename}`);
  };

  const handleReworkRecent = async (file: RecentFileRecord) => {
    setContent(file.content);
    setFilename(file.filename);
    if (file.headerText) setHeaderText(file.headerText);
    if (file.footerText) setFooterText(file.footerText);
    setHistory([{ content: file.content, docxBuffer: null }]);
    setHistoryIndex(0);
    setSelectedIssueId(null);
    setAiIssues([]);
    setOcrIssues([]);
    // Reset resolution counters for a fresh audit pass
    setSessionResolvedCount(0);
    setSessionBaselineTotal(0);

    try {
      const storedBinary = await loadRecentFileDocxBuffer(file);
      const nextBuf =
        storedBinary ||
        (await createStandardDocxPackage(file.content, {
          title: file.filename.replace(/\.[^/.]+$/, ''),
          headerText: file.headerText,
          footerText: file.footerText,
        }));
      setDocxBuffer(nextBuf);
      setHistory((prev) =>
        prev.length === 1 && prev[0].content === file.content
          ? [{ ...prev[0], docxBuffer: nextBuf }]
          : prev
      );
    } catch {
      // ignore fallback error
    }

    const updated = saveRecentWorkedFile(file);
    setRecentFiles(updated);
    setActiveMobileTab('editor');
    showToast(`Rework mode active: Fresh QA audit ready for ${file.filename}`);
  };

  const handleViewRecent = (_file: RecentFileRecord) => {
    setRecentModalOpen(true);
  };

  const handleDownloadRecent = async (file: RecentFileRecord) => {
    const storedBinary = await loadRecentFileDocxBuffer(file);
    await exportToWordDocument(file.content, file.filename, file.headerText, file.footerText, storedBinary);
    showToast(`Downloaded Word document for ${file.filename}`);
  };

  // -------------------------------------------------------------
  // MULTI-FORMAT FILE IMPORT (.docx, .doc, .pdf, .rtf, .html, .csv, .tsv, .json, .txt, .md)
  // -------------------------------------------------------------
  const handleFileUpload = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    // Safety guardrail: Browsers have hard JavaScript heap memory limits.
    // Heavy documents (>50MB) containing high-res uncompressed media can cause tab memory allocation failures.
    const MAX_FILE_SIZE = 50 * 1024 * 1024; // 50MB
    if (file.size > MAX_FILE_SIZE) {
      showToast(`File size (${(file.size / (1024 * 1024)).toFixed(1)} MB) exceeds 50 MB safety threshold. Please compress or select a text/word document.`);
      e.target.value = '';
      return;
    }

    setIsFileLoading(true);
    setLoadingPercent(5);
    setLoadingMessage(`Reading ${file.name} (${(file.size / 1024).toFixed(0)} KB)...`);

    try {
      // Yield to main thread so the loading overlay renders immediately
      await new Promise(resolve => setTimeout(resolve, 50));

      const result = await parseImportedDocument(file, (msg, pct) => {
        setLoadingMessage(msg);
        if (pct !== undefined) setLoadingPercent(pct);
      });

      setLoadingMessage(`Formatting and paginating document structure...`);
      setLoadingPercent(95);
      await new Promise(resolve => setTimeout(resolve, 30));

      const nextBuf = result.rawDocxBuffer || null;
      setContent(result.content);
      setDebouncedContent(result.content);
      setDocxBuffer(nextBuf);
      setHistory([{ content: result.content, docxBuffer: nextBuf }]);
      setHistoryIndex(0);
      setFilename(result.filename);
      setSelectedIssueId(null);
      setAiIssues([]);
      setOcrIssues([]);
      setSessionResolvedCount(0);
      setSessionBaselineTotal(0);

      if (result.images && result.images.length > 0) {
        setDocumentImages(result.images);
      } else {
        setDocumentImages([]);
      }

      // Preserve original running header & footer from imported file
      if (result.headerText) {
        setHeaderText(result.headerText);
      } else {
        setHeaderText('');
      }
      if (result.footerText) {
        setFooterText(result.footerText);
      } else {
        setFooterText('');
      }

      // Track in recent files + retain authentic binary in IndexedDB
      const updated = saveRecentWorkedFile({
        filename: result.filename,
        content: result.content,
        qualityScore: 85,
        issuesCount: 0,
        resolvedCount: 0,
        format: result.format,
        headerText: result.headerText,
        footerText: result.footerText,
        docxBuffer: nextBuf,
      });
      setRecentFiles(updated);

      if (nextBuf) {
        void saveAutoSaveDocxBinary(nextBuf);
      }

      const headerInfo = result.headerText ? ' with original running headers/footers' : '';
      showToast(`Imported ${result.filename} (${result.format}, ${result.wordCount} words)${headerInfo}`);
    } catch (err: any) {
      console.error('File import error:', err);
      showToast('Error reading document file. Please ensure format is valid.');
    } finally {
      setIsFileLoading(false);
      setLoadingPercent(null);
      e.target.value = '';
    }
  };

  // Apply single fix (patches OpenXML and live Word DOM in-place without wiping layout)
  const handleApplyIssue = async (issue: QAIssue) => {
    const updated = applySingleFix(content, issue);
    let nextBuffer = docxBuffer;
    if (docxBuffer && issue.originalText && issue.suggestedText) {
      try {
        const replacements = [{
          oldText: issue.originalText,
          newText: issue.suggestedText,
        }];
        const patched = await patchDocxArrayBuffer(docxBuffer, replacements);
        nextBuffer = patched;
        setInPlacePatchSignal({
          token: ++patchTokenRef.current,
          replacements,
          resultBuffer: patched,
        });
      } catch (e) {
        console.warn('Could not patch docx buffer:', e);
      }
    }
    updateSnapshotWithHistory(updated, nextBuffer);
    setSelectedIssueId(null);
    setSessionResolvedCount((prev) => prev + 1);
    showToast(`Applied fix: "${issue.suggestedText}"`);
  };

  // Apply manual edit directly from the floating box or modal
  const handleApplyManualFix = async (issue: QAIssue, customText: string) => {
    if (issue.startOffset >= 0 && issue.endOffset <= content.length) {
      const updated = content.slice(0, issue.startOffset) + customText + content.slice(issue.endOffset);
      let nextBuffer = docxBuffer;
      if (docxBuffer && issue.originalText) {
        try {
          const replacements = [{
            oldText: issue.originalText,
            newText: customText,
          }];
          const patched = await patchDocxArrayBuffer(docxBuffer, replacements);
          nextBuffer = patched;
          setInPlacePatchSignal({
            token: ++patchTokenRef.current,
            replacements,
            resultBuffer: patched,
          });
        } catch (e) {
          console.warn('Could not patch docx buffer:', e);
        }
      }
      updateSnapshotWithHistory(updated, nextBuffer);
      setSelectedIssueId(null);
      setSessionResolvedCount((prev) => prev + 1);
      showToast(`Applied manual edit: "${customText}"`);
    }
  };

  // Ignore issue
  const [ignoredIds, setIgnoredIds] = useState<Set<string>>(new Set());
  const handleIgnoreIssue = (issueId: string) => {
    setIgnoredIds((prev) => new Set([...prev, issueId]));
    if (selectedIssueId === issueId) {
      setSelectedIssueId(null);
    }
    setSessionResolvedCount((prev) => prev + 1);
    showToast('Alert dismissed');
  };

  const handleAddCustomDictionaryTerm = (term: string) => {
    const cleaned = term.trim();
    if (cleaned.length < 2) return;
    setRuleConfig((prev) => {
      const existing = prev.customIgnoredTerms || [];
      if (existing.some((t) => t.toLowerCase() === cleaned.toLowerCase())) return prev;
      return {
        ...prev,
        customIgnoredTerms: [...existing, cleaned],
      };
    });
    setSelectedIssueId(null);
    showToast(`Added "${cleaned}" to Custom Dictionary`);
  };

  // Filter issues taking ignored into account
  const activeFilteredIssues = useMemo(() => {
    return issues.map(iss => ({
      ...iss,
      ignored: ignoredIds.has(iss.id),
    }));
  }, [issues, ignoredIds]);

  // Master Auto-Apply on User Pass
  const handleApplyAllVerified = async () => {
    const { updatedText, appliedCount, replacements } = applyAllVerifiedFixes(content, activeFilteredIssues);
    if (appliedCount > 0) {
      let nextBuffer = docxBuffer;
      if (docxBuffer && replacements.length > 0) {
        try {
          const patched = await patchDocxArrayBuffer(docxBuffer, replacements);
          nextBuffer = patched;
          setInPlacePatchSignal({
            token: ++patchTokenRef.current,
            replacements,
            resultBuffer: patched,
          });
        } catch (e) {
          console.warn('Could not patch docx buffer:', e);
        }
      }
      updateSnapshotWithHistory(updatedText, nextBuffer);
      setSelectedIssueId(null);
      setSessionResolvedCount((prev) => prev + appliedCount);
      showToast(`Applied ${appliedCount} verified corrections`);
    } else {
      showToast('No auto-applicable fixes remain in the document.');
    }
  };

  // Category Bulk Apply
  const handleApplyCategory = async (category: QACategory) => {
    const { updatedText, appliedCount, replacements } = applyCategoryFixes(content, activeFilteredIssues, category);
    if (appliedCount > 0) {
      let nextBuffer = docxBuffer;
      if (docxBuffer && replacements.length > 0) {
        try {
          const patched = await patchDocxArrayBuffer(docxBuffer, replacements);
          nextBuffer = patched;
          setInPlacePatchSignal({
            token: ++patchTokenRef.current,
            replacements,
            resultBuffer: patched,
          });
        } catch (e) {
          console.warn('Could not patch docx buffer:', e);
        }
      }
      updateSnapshotWithHistory(updatedText, nextBuffer);
      setSelectedIssueId(null);
      setSessionResolvedCount((prev) => prev + appliedCount);
      showToast(`Applied ${appliedCount} ${category} corrections`);
    } else {
      showToast(`No auto-applicable fixes found for ${category}.`);
    }
  };

  // -------------------------------------------------------------
  // MULTI-FORMAT EXPORT HANDLERS
  // -------------------------------------------------------------
  const handleExportWord = async () => {
    await exportToWordDocument(content, filename, headerText, footerText, docxBuffer);
    showToast('Downloaded Microsoft Word document (.docx) with original headers & footers');
  };

  const handleExportPDF = () => {
    exportToPDF(content, filename, headerText, footerText);
    showToast('Print dialog opened for PDF export');
  };

  const handleExportRTF = () => {
    exportToRTF(content, filename);
    showToast('Downloaded Rich Text document (.rtf)');
  };

  const handleExportHTML = () => {
    exportToHTMLDocument(content, filename);
    showToast('Downloaded Standalone HTML document (.html)');
  };

  const handleExportCSV = () => {
    exportToCSVExtract(content, filename);
    showToast('Extracted and downloaded document data tables (.csv)');
  };

  const handleExportMarkdown = () => {
    exportToMarkdownFile(content, filename);
    showToast('Downloaded Markdown document (.md)');
  };

  const handleExportText = () => {
    exportToPlainText(content, filename);
    showToast('Downloaded plain text document (.txt)');
  };

  const handleExportJSON = () => {
    exportToAuditJSON(content, filename, stats, activeFilteredIssues);
    showToast('Downloaded QA Audit package (.json)');
  };

  const handlePrintCertificate = () => {
    printAuditCertificate(stats, activeFilteredIssues, filename);
  };

  // Render standalone taskpane mode when loaded inside Microsoft Word or via ?mode=taskpane
  if (isTaskpaneMode) {
    return (
      <TaskpaneStandaloneView
        onExitTaskpaneMode={() => setIsTaskpaneMode(false)}
        initialContent={content}
        initialFilename={filename}
        initialRuleConfig={ruleConfig}
        onUpdateRuleConfig={setRuleConfig}
        onAddCustomIgnoredTerm={handleAddCustomDictionaryTerm}
      />
    );
  }

  // Reusable QA Sidebar instance for main workspace and fullscreen drawer
  const qaSidebarElement = (
    <QASidebar
      issues={activeFilteredIssues}
      onApplyIssue={handleApplyIssue}
      onIgnoreIssue={handleIgnoreIssue}
      onApplyAllVerified={handleApplyAllVerified}
      onApplyCategory={handleApplyCategory}
      selectedIssueId={selectedIssueId}
      onSelectIssue={handleJumpToIssue}
      onTriggerAiScan={handleTriggerAiScan}
      isAiScanning={isAiScanning}
      onTriggerOcrScan={() => handleTriggerPhotoOcrScan()}
      isOcrScanning={isOcrScanning}
      onAddCustomDictionaryTerm={handleAddCustomDictionaryTerm}
    />
  );

  return (
    <div className="min-h-screen md:h-screen md:overflow-hidden bg-slate-100 flex flex-col font-['Plus_Jakarta_Sans',sans-serif]">
      {/* Top Navigation */}
      <Navbar
        filename={filename}
        stats={stats}
        canUndo={historyIndex > 0}
        canRedo={historyIndex < history.length - 1}
        onUndo={handleUndo}
        onRedo={handleRedo}
        onSelectSample={handleSelectSample}
        onFileUpload={handleFileUpload}
        onExportWord={handleExportWord}
        onExportPDF={handleExportPDF}
        onExportRTF={handleExportRTF}
        onExportHTML={handleExportHTML}
        onExportCSV={handleExportCSV}
        onExportMarkdown={handleExportMarkdown}
        onExportText={handleExportText}
        onExportJSON={handleExportJSON}
        onPrintCertificate={handlePrintCertificate}
        onOpenPrivacyModal={() => setPrivacyModalOpen(true)}
        onOpenSettingsModal={() => setSettingsModalOpen(true)}
        onOpenSummaryModal={() => setSummaryModalOpen(true)}
        onOpenMetricCrossCheckerModal={() => setMetricModalOpen(true)}
        activeMobileTab={activeMobileTab}
        onToggleMobileTab={setActiveMobileTab}
        totalIssuesCount={activeFilteredIssues.filter(i => !i.ignored).length}
        recentFiles={recentFiles}
        onQuickLoadRecent={handleQuickLoadRecent}
        onReworkRecent={handleReworkRecent}
        onViewRecent={handleViewRecent}
        onDownloadRecent={handleDownloadRecent}
        onOpenRecentModal={() => setRecentModalOpen(true)}
        autoSaveTimestamp={autoSaveTimestamp}
        onTriggerAiScan={handleTriggerAiScan}
        isAiScanning={isAiScanning}
        aiAvailable={aiStatus?.aiAvailable ?? true}
        onOpenExportPreview={() => setExportModalOpen(true)}
        onOpenAddinModal={() => setAddinModalOpen(true)}
        onOpenGitHubModal={() => setGithubModalOpen(true)}
        onOpenIntelligenceModal={() => setIntelligenceModalOpen(true)}
      />

      {/* Full-Viewport Expandable Main Workspace */}
      <main className="flex-1 w-full px-3 sm:px-4 py-2.5 flex flex-col md:flex-row min-h-0 overflow-hidden gap-3 md:gap-0">
        {/* Primary: Document Editor Canvas */}
        <div
          className={`flex-1 min-w-0 h-[calc(100vh-5rem)] md:h-full flex flex-col ${
            activeMobileTab === 'editor' ? 'flex' : 'hidden md:flex'
          }`}
        >
          <DocumentEditor
            content={content}
            onChange={updateContentWithHistory}
            issues={activeFilteredIssues.filter(i => !i.ignored)}
            stats={stats}
            selectedIssueId={selectedIssueId}
            jumpRequestToken={jumpRequestToken}
            onSelectIssue={setSelectedIssueId}
            headerText={headerText}
            footerText={footerText}
            docxBuffer={docxBuffer}
            onDocxBufferChange={setDocxBuffer}
            onSnapshotUpdate={updateSnapshotWithHistory}
            inPlacePatchSignal={inPlacePatchSignal}
            onTriggerInPlacePatch={setInPlacePatchSignal}
            images={documentImages}
            onOpenHeaderFooterModal={() => setHeaderFooterModalOpen(true)}
            onApplyFix={handleApplyIssue}
            onApplyManualFix={handleApplyManualFix}
            onIgnoreIssue={handleIgnoreIssue}
            onAddCustomDictionaryTerm={handleAddCustomDictionaryTerm}
            onOpenExportPreview={() => setExportModalOpen(true)}
            filename={filename}
            isQaScanning={isQaScanning}
            strictFormatting={strictFormatting}
            onToggleStrictFormatting={() => setStrictFormatting((prev) => !prev)}
            isSidebarCollapsed={isSidebarCollapsed}
            onToggleSidebar={() => setIsSidebarCollapsed((prev) => !prev)}
            isFullscreen={isFullscreen}
            onToggleFullscreen={() => setIsFullscreen((prev) => !prev)}
            fullscreenIssuesDrawer={qaSidebarElement}
            onOcrCheckPhoto={(imgInfo) => handleTriggerPhotoOcrScan(imgInfo)}
            isOcrScanning={isOcrScanning}
          />
        </div>

        {/* Desktop Draggable Resizer */}
        {!isSidebarCollapsed && (
          <div
            onMouseDown={(e) => {
              e.preventDefault();
              isResizingRef.current = true;
              document.body.style.cursor = 'col-resize';
              document.body.style.userSelect = 'none';
            }}
            title="Drag to resize panels"
            className="hidden md:flex w-3 shrink-0 cursor-col-resize items-center justify-center group select-none"
          >
            <div className="w-1 h-12 rounded-full bg-slate-300 group-hover:bg-blue-500 transition-colors" />
          </div>
        )}

        {/* Secondary: QA Issues Panel */}
        {!isSidebarCollapsed && (
          <div
            className={`w-full md:w-[var(--qa-sidebar-w)] md:shrink-0 h-[calc(100vh-5rem)] md:h-full flex flex-col ${
              activeMobileTab === 'qa' ? 'flex' : 'hidden md:flex'
            }`}
            ref={(el) => {
              if (el) el.style.setProperty('--qa-sidebar-w', `${sidebarWidth}px`);
            }}
          >
            {qaSidebarElement}
          </div>
        )}
      </main>

      {/* Toast Notification */}
      {toastMessage && (
        <div className="fixed bottom-6 right-6 z-50 bg-slate-900 text-white px-4 py-2.5 rounded-xl shadow-xl text-xs font-medium flex items-center gap-2 border border-slate-700 animate-in fade-in slide-in-from-bottom-4 duration-150">
          <CheckCircle2 className="w-4 h-4 text-emerald-400 shrink-0" />
          <span>{toastMessage}</span>
        </div>
      )}

      {/* Modals */}
      <PrivacyModal
        isOpen={privacyModalOpen}
        onClose={() => setPrivacyModalOpen(false)}
      />

      <AuditSummaryModal
        isOpen={summaryModalOpen}
        onClose={() => setSummaryModalOpen(false)}
        stats={stats}
        issues={activeFilteredIssues}
        filename={filename}
        onPrintCertificate={handlePrintCertificate}
        onExportWord={handleExportWord}
        onSelectIssue={(issueId) => {
          handleJumpToIssue(issueId);
          showToast('Jumped to issue in document');
        }}
        content={content}
      />

      <SettingsModal
        isOpen={settingsModalOpen}
        onClose={() => setSettingsModalOpen(false)}
        config={ruleConfig}
        onChangeConfig={setRuleConfig}
      />

      <MetricCrossCheckerModal
        isOpen={metricModalOpen}
        onClose={() => setMetricModalOpen(false)}
        metrics={stats.extractedMetrics || []}
        onSelectOffset={(start, end) => {
          const matchingIssue = activeFilteredIssues.find(i => 
            (i.startOffset <= start && i.endOffset >= start) || 
            (i.startOffset >= start && i.startOffset <= end)
          );
          if (matchingIssue) {
            handleJumpToIssue(matchingIssue.id);
          } else {
            setActiveMobileTab('editor');
          }
          setMetricModalOpen(false);
          showToast('Jumped to metric in document');
        }}
      />

      <HeaderFooterModal
        isOpen={headerFooterModalOpen}
        onClose={() => setHeaderFooterModalOpen(false)}
        headerText={headerText}
        footerText={footerText}
        autoHeader={`Survey & Assessment Report | Ref: SRV-REF-AUTO`}
        autoFooter={`Chingham's DocuVerify QA Audit Engine`}
        onSave={async (h, f) => {
          setHeaderText(h);
          setFooterText(f);
          if (docxBuffer) {
            try {
              const updatedBuf = await updateDocxHeaderFooter(docxBuffer, h, f);
              setDocxBuffer(updatedBuf);
            } catch (err) {
              console.warn('Could not update docx header/footer:', err);
            }
          } else {
            createStandardDocxPackage(content, {
              title: filename.replace(/\.[^/.]+$/, ''),
              headerText: h,
              footerText: f,
            }).then((buf) => {
              setDocxBuffer(buf);
            }).catch(() => {});
          }
          showToast('Updated running header & footer in authentic document');
        }}
      />

      <RecentFilesModal
        isOpen={recentModalOpen}
        onClose={() => setRecentModalOpen(false)}
        recentFiles={recentFiles}
        onLoadFile={handleQuickLoadRecent}
        onReworkFile={handleReworkRecent}
        onDeleteFile={(id) => setRecentFiles(deleteRecentWorkedFile(id))}
        onClearAll={() => {
          clearAllRecentFiles();
          setRecentFiles([]);
          showToast('Cleared recent files history');
        }}
      />

      <ExportPreviewModal
        isOpen={exportModalOpen}
        onClose={() => setExportModalOpen(false)}
        content={content}
        filename={filename}
        stats={stats}
        issues={activeFilteredIssues}
        headerText={headerText}
        footerText={footerText}
        docxBuffer={docxBuffer}
        onShowToast={showToast}
        onOpenAddinModal={() => {
          setExportModalOpen(false);
          setAddinModalOpen(true);
        }}
      />

      {/* Native Editor Add-in Suite Hub (MS Word, Excel, Acrobat, Google Docs) */}
      <NativeAddinModal
        isOpen={addinModalOpen}
        onClose={() => setAddinModalOpen(false)}
        onLaunchWordSimulator={() => setWordSimulatorOpen(true)}
        onLaunchLiveTaskpane={() => setIsTaskpaneMode(true)}
      />

      {/* Interactive Microsoft Word Environment Simulator */}
      <WordTaskpaneSimulator
        isOpen={wordSimulatorOpen}
        onClose={() => setWordSimulatorOpen(false)}
        documentContent={content}
        filename={filename}
        issues={activeFilteredIssues.filter((i) => !i.ignored)}
        stats={stats}
        onApplyFix={(issueId) => {
          const target = activeFilteredIssues.find(i => i.id === issueId);
          if (target) handleApplyIssue(target);
        }}
        onApplyAllFixes={handleApplyAllVerified}
        onIgnoreTerm={handleAddCustomDictionaryTerm}
        onOpenAddinModal={() => {
          setWordSimulatorOpen(false);
          setAddinModalOpen(true);
        }}
      />

      {/* GitHub Repository & GitHub Pages Deployment Guide */}
      <GitHubDeployModal
        isOpen={githubModalOpen}
        onClose={() => setGithubModalOpen(false)}
      />

      {/* Document Intelligence & Precision Center Modal */}
      <DocumentIntelligenceModal
        isOpen={intelligenceModalOpen}
        onClose={() => setIntelligenceModalOpen(false)}
        stats={stats}
        issues={activeFilteredIssues}
        onSelectIssue={(id) => {
          handleJumpToIssue(id);
        }}
        onApplyFix={handleApplyIssue}
      />

      {/* Document Loading & Processing Overlay */}
      {isFileLoading && (
        <div className="fixed inset-0 bg-slate-900/40 backdrop-blur-xs flex items-center justify-center z-50 animate-fadeIn">
          <div className="bg-white rounded-2xl p-6 max-w-sm w-full mx-4 shadow-2xl border border-slate-200 flex flex-col items-center text-center">
            <div className="w-12 h-12 rounded-full bg-blue-50 text-blue-600 flex items-center justify-center mb-3">
              <Loader2 className="w-6 h-6 animate-spin text-blue-600" />
            </div>
            <h3 className="font-bold text-slate-800 text-base mb-1">
              Processing Document
            </h3>
            <p className="text-xs text-slate-500 mb-3 min-h-[32px] flex items-center justify-center">
              {loadingMessage}
            </p>
            <div className="w-full bg-slate-100 rounded-full h-2 overflow-hidden mb-1.5">
              {loadingPercent !== null ? (
                <div 
                  className="bg-blue-600 h-full transition-all duration-200 rounded-full"
                  style={{ width: `${Math.min(100, Math.max(8, loadingPercent))}%` }}
                />
              ) : (
                <div className="bg-blue-600 h-full w-2/3 animate-pulse rounded-full" />
              )}
            </div>
            {loadingPercent !== null && (
              <span className="text-[11px] font-mono font-semibold text-slate-400">
                {loadingPercent}% Complete
              </span>
            )}
          </div>
        </div>
      )}
    </div>
  );
}
