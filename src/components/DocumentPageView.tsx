import React, { useState, useEffect, useRef, useMemo } from 'react';
import { QAIssue, ReportStats } from '../types';
import {
  FileText,
  Check,
  X,
  Edit3,
  Maximize2,
  Image as ImageIcon,
  Sliders,
  ChevronLeft,
  ChevronRight,
  Layers,
  Scissors,
  Columns2,
  Plus,
  Search,
  Replace,
  Download,
  Minus,
} from 'lucide-react';
import { FloatingFixBox } from './FloatingFixBox';
import {
  InlinePhotoFormatBar,
  InlinePhotoOverlayBox,
  InlinePhotoToolMode,
  CropAspectPreset,
  PhotoAdjustmentState,
  PhotoAnnotation,
  PhotoRectBox,
  DEFAULT_PHOTO_ADJUSTMENTS,
  renderTransformedPhotoToDataUrl,
} from './InlinePhotoEditor';
import { WordDocumentViewer, DocxInPlacePatchSignal, TargetRectBox } from './WordDocumentViewer';
import {
  createStandardDocxPackage,
  downloadDocxFile,
  patchDocxArrayBuffer,
} from '../services/docxEngineService';

export type WordViewMode = 'print-layout' | 'read-mode' | 'web-layout';

export interface DocumentPageViewProps {
  content: string;
  onChange: (newContent: string) => void;
  issues: QAIssue[];
  stats: ReportStats;
  selectedIssueId: string | null;
  jumpRequestToken?: number;
  onSelectIssue: (id: string | null) => void;
  headerText?: string;
  footerText?: string;
  docxBuffer?: ArrayBuffer | null;
  onDocxBufferChange?: (buffer: ArrayBuffer) => void;
  onSnapshotUpdate?: (updatedContent: string, updatedBuffer: ArrayBuffer | null) => void;
  inPlacePatchSignal?: DocxInPlacePatchSignal | null;
  onTriggerInPlacePatch?: (signal: DocxInPlacePatchSignal) => void;
  images?: Array<{ name: string; dataUrl: string }>;
  onOpenHeaderFooterModal?: () => void;
  onApplyFix?: (issue: QAIssue) => void;
  onApplyManualFix?: (issue: QAIssue, replacement: string) => void;
  onIgnoreIssue?: (issueId: string) => void;
  onAddCustomDictionaryTerm?: (term: string) => void;
  onJumpToEditor?: (issue: QAIssue) => void;
  filename?: string;
  strictFormatting?: boolean;
  onToggleStrictFormatting?: () => void;
  compactHeader?: boolean;
  onOcrCheckPhoto?: (imageInfo: {
    imageIndex: number;
    src: string;
    alt: string;
  }) => void;
  isOcrScanning?: boolean;
}

export interface DocumentPageItem {
  pageNumber: number;
  content: string;
  startOffset: number;
  endOffset: number;
  startLine: number;
  endLine: number;
  title: string;
  breakType?: 'explicit' | 'overflow' | 'heading' | 'end';
  lineCount: number;
  wordCount: number;
  isOverflow: boolean;
}

function splitContentIntoPages(fullContent: string, linesPerPage: number = 44): DocumentPageItem[] {
  if (!fullContent || fullContent.trim().length === 0) {
    return [{
      pageNumber: 1,
      content: '',
      startOffset: 0,
      endOffset: 0,
      startLine: 1,
      endLine: 1,
      title: 'Page 1',
      lineCount: 0,
      wordCount: 0,
      isOverflow: false,
      breakType: 'end',
    }];
  }

  const lines = fullContent.split('\n');
  const pages: DocumentPageItem[] = [];

  let currentPageLines: string[] = [];
  let currentPageStartOffset = 0;
  let currentPageStartLine = 1;
  let currentTitle = '';

  let currentLineNumber = 1;
  let currentOffset = 0;
  let inTable = false;
  let inCodeBlock = false;

  for (let i = 0; i < lines.length; i++) {
    const rawLine = lines[i];
    const trimmed = rawLine.trim();

    if (trimmed.startsWith('```')) {
      inCodeBlock = !inCodeBlock;
    }
    if (trimmed.includes('|')) {
      inTable = true;
    } else if (trimmed.length === 0) {
      inTable = false;
    }

    const isExplicitBreak = trimmed === '---' || trimmed === '***' || trimmed === '___';
    const isMajorHeading = (trimmed.startsWith('# ') || trimmed.startsWith('## ')) && currentPageLines.length >= 22;
    const isPageOverflow = currentPageLines.length >= linesPerPage && !inTable && !inCodeBlock && trimmed.length === 0;

    if ((isExplicitBreak || isMajorHeading || isPageOverflow) && currentPageLines.length > 0) {
      const pageContent = currentPageLines.join('\n');
      const pageEndOffset = currentOffset > 0 ? currentOffset - 1 : 0;
      const bType: 'explicit' | 'overflow' | 'heading' = isExplicitBreak ? 'explicit' : isMajorHeading ? 'heading' : 'overflow';
      const linesCount = currentPageLines.length;
      const wordsCount = pageContent.split(/\s+/).filter(Boolean).length;

      pages.push({
        pageNumber: pages.length + 1,
        content: pageContent,
        startOffset: currentPageStartOffset,
        endOffset: Math.max(currentPageStartOffset, pageEndOffset),
        startLine: currentPageStartLine,
        endLine: currentLineNumber - 1,
        title: currentTitle || `Page ${pages.length + 1}`,
        breakType: bType,
        lineCount: linesCount,
        wordCount: wordsCount,
        isOverflow: linesCount > linesPerPage,
      });

      currentPageLines = [];
      currentPageStartOffset = currentOffset + (isExplicitBreak ? rawLine.length + 1 : 0);
      currentPageStartLine = currentLineNumber + (isExplicitBreak ? 1 : 0);
      currentTitle = '';

      if (isExplicitBreak) {
        currentOffset += rawLine.length + 1;
        currentLineNumber++;
        continue;
      }
    }

    if (trimmed.startsWith('#') && !currentTitle) {
      currentTitle = trimmed.replace(/^#+\s*/, '').slice(0, 32);
    }

    currentPageLines.push(rawLine);
    currentOffset += rawLine.length + 1;
    currentLineNumber++;
  }

  if (currentPageLines.length > 0 || pages.length === 0) {
    const pageContent = currentPageLines.join('\n');
    const linesCount = currentPageLines.length;
    const wordsCount = pageContent.split(/\s+/).filter(Boolean).length;

    pages.push({
      pageNumber: pages.length + 1,
      content: pageContent,
      startOffset: currentPageStartOffset,
      endOffset: fullContent.length,
      startLine: currentPageStartLine,
      endLine: currentLineNumber,
      title: currentTitle || `Page ${pages.length + 1}`,
      breakType: 'end',
      lineCount: linesCount,
      wordCount: wordsCount,
      isOverflow: linesCount > linesPerPage,
    });
  }

  return pages;
}

export const DocumentPageView: React.FC<DocumentPageViewProps> = ({
  content,
  onChange,
  issues,
  stats,
  selectedIssueId,
  jumpRequestToken = 0,
  onSelectIssue,
  headerText,
  footerText,
  docxBuffer,
  onDocxBufferChange,
  onSnapshotUpdate,
  inPlacePatchSignal,
  onTriggerInPlacePatch,
  onOpenHeaderFooterModal,
  onApplyFix,
  onApplyManualFix,
  onIgnoreIssue,
  onAddCustomDictionaryTerm,
  onJumpToEditor,
  filename = 'Document.docx',
  strictFormatting = true,
  onToggleStrictFormatting,
  onOcrCheckPhoto,
  isOcrScanning = false,
}) => {
  const [viewMode, setViewMode] = useState<WordViewMode>('print-layout');
  const [paperSize, setPaperSize] = useState<'letter' | 'a4'>('letter');
  const [margins, setMargins] = useState<'normal' | 'narrow' | 'moderate'>('normal');
  const [fontFamily, setFontFamily] = useState<string>('Calibri');
  const [fontSize, setFontSize] = useState<number>(11);
  const [zoomLevel, setZoomLevel] = useState<number>(100);
  const [showRuler, setShowRuler] = useState<boolean>(false);
  const [showBreakGuides, setShowBreakGuides] = useState<boolean>(true);
  const [currentPage, setCurrentPage] = useState<number>(1);
  const [docxTotalPages, setDocxTotalPages] = useState<number>(1);
  const [docxNaturalWidth, setDocxNaturalWidth] = useState<number>(816);
  const [spreadIndex, setSpreadIndex] = useState<number>(0);

  // In-Page Direct Editing State (for non-DOCX documents)
  const [editMode, setEditMode] = useState<boolean>(false);
  const [editedText, setEditedText] = useState<string>(content);

  // Find & Replace State
  const [showFindReplace, setShowFindReplace] = useState<boolean>(false);
  const [findQuery, setFindQuery] = useState<string>('');
  const [replaceQuery, setReplaceQuery] = useState<string>('');
  const [findMatchCount, setFindMatchCount] = useState<number>(0);
  const [notification, setNotification] = useState<string | null>(null);

  // Popover Fix Box state
  const [activePopoverIssue, setActivePopoverIssue] = useState<QAIssue | null>(null);
  const [targetRect, setTargetRect] = useState<TargetRectBox | null>(null);

  // In-pane photo editing state for non-DOCX / Markdown pages (no popup modal)
  const [activePhoto, setActivePhoto] = useState<{
    imgEl?: HTMLImageElement | null;
    src: string;
    alt: string;
    caption?: string;
    imageIndex: number;
    widthPx: number;
    heightPx: number;
  } | null>(null);
  const [photoOverlayRect, setPhotoOverlayRect] = useState<PhotoRectBox | null>(null);
  const [photoToolMode, setPhotoToolMode] = useState<InlinePhotoToolMode>('resize');
  const [lockPhotoAspect, setLockPhotoAspect] = useState<boolean>(true);
  const [cropAspect, setCropAspect] = useState<CropAspectPreset>('free');
  const [cropNorm, setCropNorm] = useState<{ x: number; y: number; w: number; h: number }>({
    x: 0.08,
    y: 0.08,
    w: 0.84,
    h: 0.84,
  });
  const [photoAnnotations, setPhotoAnnotations] = useState<PhotoAnnotation[]>([]);
  const [photoAdjustments, setPhotoAdjustments] = useState<PhotoAdjustmentState>(DEFAULT_PHOTO_ADJUSTMENTS);
  const [photoSizeOverrides, setPhotoSizeOverrides] = useState<Record<string, { width: number; height: number }>>({});

  const pageContainerRef = useRef<HTMLDivElement>(null);
  const nonDocxStageRef = useRef<HTMLDivElement>(null);
  const inPageEditorRef = useRef<HTMLTextAreaElement>(null);
  const rulerScrollRef = useRef<HTMLDivElement>(null);
  const patchTokenRef = useRef<number>(1000);
  const clickedFromPageRef = useRef<string | null>(null);

  useEffect(() => {
    setEditedText(content);
  }, [content]);

  const handleSelectNonDocxPhoto = (photo: {
    src: string;
    alt: string;
    caption?: string;
    imgEl?: HTMLImageElement | null;
  }) => {
    const stageEl = nonDocxStageRef.current;
    let imageIndex = 0;
    let widthPx = photoSizeOverrides[photo.src]?.width || 400;
    let heightPx = photoSizeOverrides[photo.src]?.height || 300;
    let overlayRect: PhotoRectBox | null = null;

    if (photo.imgEl && stageEl) {
      const allImgs = Array.from(stageEl.querySelectorAll<HTMLImageElement>('img'));
      const foundIdx = allImgs.indexOf(photo.imgEl);
      if (foundIdx >= 0) imageIndex = foundIdx;
      const imgR = photo.imgEl.getBoundingClientRect();
      const stR = stageEl.getBoundingClientRect();
      const safeScale = Math.max(0.25, zoomLevel / 100);
      widthPx = Math.max(24, Math.round(imgR.width / safeScale));
      heightPx = Math.max(24, Math.round(imgR.height / safeScale));
      overlayRect = {
        left: (imgR.left - stR.left) / safeScale,
        top: (imgR.top - stR.top) / safeScale,
        width: imgR.width / safeScale,
        height: imgR.height / safeScale,
      };
    }

    setPhotoToolMode('resize');
    setPhotoAnnotations([]);
    setPhotoAdjustments(DEFAULT_PHOTO_ADJUSTMENTS);
    setActivePhoto({
      imgEl: photo.imgEl,
      src: photo.src,
      alt: photo.alt,
      caption: photo.caption,
      imageIndex,
      widthPx,
      heightPx,
    });
    setPhotoOverlayRect(overlayRect);
  };

  const titleMatch = content.match(/^#\s+([^\n\r]+)/m);
  const docTitle = titleMatch ? titleMatch[1].trim() : 'Document Report';

  const refMatch = content.match(/\b(?:survey\s*ref(?:erence)?(?:\s*no\.?|#)?|ref(?:erence)?\s*(?:no\.?|#)?)\s*[:=–-]?\s*([A-Za-z0-9\/\-\.]{4,30})\b/i);
  const surveyRef = refMatch ? refMatch[1].trim() : 'REF-001';

  const effectiveHeader = (headerText && headerText.trim()) ? headerText : `${docTitle} | ${surveyRef}`;
  const effectiveFooter = (footerText && footerText.trim()) ? footerText : '';

  const linesPerPage = useMemo(() => {
    let base = paperSize === 'a4' ? 46 : 42;
    if (margins === 'narrow') base += 6;
    if (margins === 'moderate') base += 2;
    return base;
  }, [paperSize, margins]);

  const isAuthenticDocxView = Boolean(docxBuffer && (strictFormatting || viewMode === 'print-layout'));

  const pages = useMemo(() => {
    if (isAuthenticDocxView) {
      return [{
        pageNumber: 1,
        content: '',
        startOffset: 0,
        endOffset: content.length,
        startLine: 1,
        endLine: 1,
        title: 'Document',
        lineCount: 0,
        wordCount: stats.wordCount,
        isOverflow: false,
      }];
    }
    return splitContentIntoPages(content, linesPerPage);
  }, [content, linesPerPage, isAuthenticDocxView, stats.wordCount]);

  const spreadPairs = useMemo(() => {
    const pairs: Array<[DocumentPageItem, DocumentPageItem | null]> = [];
    for (let i = 0; i < pages.length; i += 2) {
      pairs.push([pages[i], pages[i + 1] || null]);
    }
    return pairs;
  }, [pages]);

  const paperDimensions = useMemo(() => {
    if (paperSize === 'a4') {
      return { width: 794, minHeight: 1123 };
    }
    return { width: 816, minHeight: 1056 };
  }, [paperSize]);

  const scale = zoomLevel / 100;
  const effectiveDocWidth = isAuthenticDocxView ? docxNaturalWidth : paperDimensions.width;
  const scaledWidth = Math.round(effectiveDocWidth * scale);

  // Keep in-pane photo overlay synced after zoom, image transform, or DOM re-render
  useEffect(() => {
    if (!activePhoto || isAuthenticDocxView) return;
    const raf = requestAnimationFrame(() => {
      const stageEl = nonDocxStageRef.current;
      if (!stageEl) return;
      const imgs = Array.from(stageEl.querySelectorAll<HTMLImageElement>('img'));
      const targetImg = imgs[activePhoto.imageIndex] || activePhoto.imgEl;
      if (!targetImg) return;
      const imgR = targetImg.getBoundingClientRect();
      const stR = stageEl.getBoundingClientRect();
      const safeScale = Math.max(0.25, scale);
      setPhotoOverlayRect({
        left: (imgR.left - stR.left) / safeScale,
        top: (imgR.top - stR.top) / safeScale,
        width: imgR.width / safeScale,
        height: imgR.height / safeScale,
      });
    });
    return () => cancelAnimationFrame(raf);
  }, [activePhoto?.src, activePhoto?.imageIndex, activePhoto?.widthPx, activePhoto?.heightPx, scale, content, viewMode, isAuthenticDocxView]);

  const handlePageContainerScroll = (e: React.UIEvent<HTMLDivElement>) => {
    if (rulerScrollRef.current) {
      rulerScrollRef.current.scrollLeft = e.currentTarget.scrollLeft;
    }
  };

  const handleFitToWidth = () => {
    const containerEl = pageContainerRef.current;
    const availWidth = containerEl ? containerEl.clientWidth - 48 : 760;
    const optimalZoom = Math.min(140, Math.max(60, Math.floor((availWidth / effectiveDocWidth) * 100)));
    setZoomLevel(optimalZoom);
  };

  const marginPadding = useMemo(() => {
    if (margins === 'narrow') return { top: 48, bottom: 48, left: 48, right: 48 };
    if (margins === 'moderate') return { top: 96, bottom: 96, left: 72, right: 72 };
    return { top: 96, bottom: 96, left: 96, right: 96 };
  }, [margins]);

  const showStatusNotice = (msg: string) => {
    setNotification(msg);
    setTimeout(() => setNotification((prev) => (prev === msg ? null : prev)), 2800);
  };

  // Auto-detect current page on scroll (fallback view)
  useEffect(() => {
    const container = pageContainerRef.current;
    if (!container || viewMode === 'web-layout' || isAuthenticDocxView) return;

    const handleScroll = () => {
      const containerTop = container.getBoundingClientRect().top;
      for (let p = 1; p <= pages.length; p++) {
        const pageEl = document.getElementById(`doc-word-sheet-${p}`);
        if (pageEl) {
          const rect = pageEl.getBoundingClientRect();
          if (rect.bottom > containerTop + 80) {
            setCurrentPage(p);
            break;
          }
        }
      }
    };

    container.addEventListener('scroll', handleScroll, { passive: true });
    return () => container.removeEventListener('scroll', handleScroll);
  }, [pages.length, viewMode, isAuthenticDocxView]);

  // Jump to selected issue in non-DOCX rendered page sheets
  useEffect(() => {
    if (isAuthenticDocxView) {
      if (!selectedIssueId) {
        setActivePopoverIssue(null);
        setTargetRect(null);
      }
      return;
    }

    if (!selectedIssueId) {
      setActivePopoverIssue(null);
      setTargetRect(null);
      return;
    }

    const issue = issues.find((i) => i.id === selectedIssueId);
    if (!issue) return;

    const fromInsidePage = clickedFromPageRef.current === selectedIssueId;
    clickedFromPageRef.current = null;
    setActivePopoverIssue(issue);

    const targetPage = pages.find((p) => issue.startOffset >= p.startOffset && issue.startOffset <= p.endOffset);
    if (targetPage) {
      setCurrentPage(targetPage.pageNumber);
      if (viewMode === 'read-mode') {
        setSpreadIndex(Math.floor((targetPage.pageNumber - 1) / 2));
      }
    }

    if (fromInsidePage) return;

    const timer = setTimeout(() => {
      const el = document.getElementById(`page-issue-tag-${selectedIssueId}`);
      if (el) {
        el.scrollIntoView({ behavior: 'smooth', block: 'center', inline: 'nearest' });
        el.classList.add('word-qa-jump-pulse');
        setTimeout(() => el.classList.remove('word-qa-jump-pulse'), 2200);
        setTimeout(() => {
          if (el.isConnected) {
            const rect = el.getBoundingClientRect();
            setTargetRect({
              top: rect.top,
              bottom: rect.bottom,
              left: rect.left,
              right: rect.right,
              width: rect.width,
              height: rect.height,
            });
          }
        }, 250);
      } else if (typeof issue.imageIndex === 'number' && nonDocxStageRef.current) {
        const imgs = Array.from(nonDocxStageRef.current.querySelectorAll<HTMLImageElement>('img')) as HTMLImageElement[];
        const targetImg = imgs[issue.imageIndex];
        if (targetImg) {
          targetImg.scrollIntoView({ behavior: 'smooth', block: 'center', inline: 'nearest' });
          targetImg.classList.add('word-qa-jump-pulse');
          setTimeout(() => targetImg.classList.remove('word-qa-jump-pulse'), 2200);
          setTimeout(() => {
            if (targetImg.isConnected) {
              const rect = targetImg.getBoundingClientRect();
              setTargetRect({
                top: rect.top,
                bottom: rect.bottom,
                left: rect.left,
                right: rect.right,
                width: rect.width,
                height: rect.height,
              });
            }
          }, 260);
        } else {
          setTargetRect(null);
        }
      } else if (targetPage) {
        const sheetEl = document.getElementById(`doc-word-sheet-${targetPage.pageNumber}`);
        sheetEl?.scrollIntoView({ behavior: 'smooth', block: 'center' });
        setTargetRect(null);
      }
    }, 45);

    return () => clearTimeout(timer);
  }, [selectedIssueId, jumpRequestToken, issues, pages, isAuthenticDocxView, viewMode]);

  const scrollToPage = (pageNum: number) => {
    const total = isAuthenticDocxView ? docxTotalPages : pages.length;
    const clamped = Math.max(1, Math.min(pageNum, total));
    setCurrentPage(clamped);

    if (isAuthenticDocxView && pageContainerRef.current) {
      const sec = pageContainerRef.current.querySelectorAll('section.docx')[clamped - 1] as HTMLElement | undefined;
      sec?.scrollIntoView({ behavior: 'smooth', block: 'start' });
      return;
    }

    const el = document.getElementById(`doc-word-sheet-${clamped}`);
    if (el) {
      el.scrollIntoView({ behavior: 'smooth', block: 'start' });
    }
  };

  // Find & Replace match counter
  useEffect(() => {
    if (!findQuery) {
      setFindMatchCount(0);
      return;
    }
    try {
      const escaped = findQuery.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
      const regex = new RegExp(escaped, 'gi');
      const matches = content.match(regex);
      setFindMatchCount(matches ? matches.length : 0);
    } catch {
      setFindMatchCount(0);
    }
  }, [findQuery, content]);

  const handleReplaceAll = async () => {
    if (!findQuery) return;
    try {
      const escaped = findQuery.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
      const regex = new RegExp(escaped, 'gi');
      const updated = content.replace(regex, replaceQuery);

      if (docxBuffer) {
        const replacements = [{ oldText: findQuery, newText: replaceQuery }];
        const patched = await patchDocxArrayBuffer(docxBuffer, replacements);
        const signal: DocxInPlacePatchSignal = {
          token: ++patchTokenRef.current,
          replacements,
          resultBuffer: patched,
        };
        onTriggerInPlacePatch?.(signal);
        if (onSnapshotUpdate) {
          onSnapshotUpdate(updated, patched);
        } else {
          onDocxBufferChange?.(patched);
          onChange(updated);
        }
      } else {
        onChange(updated);
      }

      showStatusNotice(`Replaced ${findMatchCount} matches`);
    } catch (err) {
      console.error(err);
    }
  };

  const handleApplyFixInternal = (issue: QAIssue) => {
    if (onApplyFix) {
      onApplyFix(issue);
    } else if (issue.startOffset >= 0 && issue.endOffset <= content.length) {
      const updated = content.slice(0, issue.startOffset) + issue.suggestedText + content.slice(issue.endOffset);
      onChange(updated);
    }
    setActivePopoverIssue(null);
    setTargetRect(null);
    onSelectIssue(null);
  };

  const handleApplyManualFixInternal = (issue: QAIssue, replacement: string) => {
    if (onApplyManualFix) {
      onApplyManualFix(issue, replacement);
    } else if (issue.startOffset >= 0 && issue.endOffset <= content.length) {
      const updated = content.slice(0, issue.startOffset) + replacement + content.slice(issue.endOffset);
      onChange(updated);
    }
    setActivePopoverIssue(null);
    setTargetRect(null);
    onSelectIssue(null);
  };

  const handleCommitEdit = () => {
    onChange(editedText);
    setEditMode(false);
    showStatusNotice('Edits applied');
  };

  const handleCancelEdit = () => {
    setEditedText(content);
    setEditMode(false);
  };

  const handleDownloadWordDirect = async () => {
    if (docxBuffer && docxBuffer.byteLength > 0) {
      downloadDocxFile(docxBuffer, filename);
      showStatusNotice(`Downloaded ${filename} with original formatting`);
      return;
    }
    const buf = await createStandardDocxPackage(content, {
      title: docTitle,
      headerText: effectiveHeader,
      footerText: effectiveFooter,
    });
    downloadDocxFile(buf, filename);
    showStatusNotice(`Downloaded ${filename}`);
  };

  return (
    <div className="flex flex-col h-full w-full bg-[#ecebe9] text-[#323130] overflow-hidden select-text relative">
      {/* Slim Unified Page Controls Strip (Only real document controls, zero faux chrome) */}
      <div className="bg-white border-b border-slate-200 px-3 py-1.5 flex items-center justify-between gap-2 text-xs select-none shrink-0 z-10 flex-wrap">
        <div className="flex items-center gap-2 flex-wrap">
          {/* Fallback formatting options (only visible when not in strict authentic .docx mode) */}
          {!isAuthenticDocxView && (
            <>
              <select
                value={fontFamily}
                onChange={(e) => setFontFamily(e.target.value)}
                className="bg-slate-50 border border-slate-200 rounded px-2 py-1 text-xs text-slate-700 outline-hidden"
                title="Font Family"
              >
                <option value="Calibri">Calibri</option>
                <option value="Arial">Arial</option>
                <option value="Times New Roman">Times New Roman</option>
                <option value="Georgia">Georgia</option>
              </select>
              <select
                value={fontSize}
                onChange={(e) => setFontSize(Number(e.target.value))}
                className="bg-slate-50 border border-slate-200 rounded px-1.5 py-1 text-xs text-slate-700 outline-hidden w-14"
                title="Font Size (pt)"
              >
                {[10, 11, 12, 14, 16].map((size) => (
                  <option key={size} value={size}>{size}pt</option>
                ))}
              </select>
              <select
                value={paperSize}
                onChange={(e) => setPaperSize(e.target.value as 'letter' | 'a4')}
                className="bg-slate-50 border border-slate-200 rounded px-2 py-1 text-xs text-slate-700 outline-hidden hidden sm:block"
                title="Paper Size"
              >
                <option value="letter">Letter</option>
                <option value="a4">A4</option>
              </select>
              <select
                value={margins}
                onChange={(e) => setMargins(e.target.value as 'normal' | 'narrow' | 'moderate')}
                className="bg-slate-50 border border-slate-200 rounded px-2 py-1 text-xs text-slate-700 outline-hidden hidden md:block"
                title="Page Margins"
              >
                <option value="normal">Normal Margins</option>
                <option value="moderate">Moderate Margins</option>
                <option value="narrow">Narrow Margins</option>
              </select>
            </>
          )}

          {/* Layout selector for non-strict or Markdown documents */}
          {!isAuthenticDocxView && (
            <div className="flex items-center bg-slate-100 rounded p-0.5 border border-slate-200">
              <button
                type="button"
                onClick={() => setViewMode('print-layout')}
                className={`px-2 py-0.5 rounded text-[11px] font-medium flex items-center gap-1 transition ${
                  viewMode === 'print-layout' ? 'bg-white text-blue-700 shadow-2xs' : 'text-slate-600 hover:text-slate-900'
                }`}
                title="Single Page Sheets"
              >
                <FileText className="w-3 h-3" />
                <span>Pages</span>
              </button>
              <button
                type="button"
                onClick={() => setViewMode('read-mode')}
                className={`px-2 py-0.5 rounded text-[11px] font-medium flex items-center gap-1 transition ${
                  viewMode === 'read-mode' ? 'bg-white text-blue-700 shadow-2xs' : 'text-slate-600 hover:text-slate-900'
                }`}
                title="Two-Page Spread"
              >
                <Columns2 className="w-3 h-3" />
                <span>Spread</span>
              </button>
              <button
                type="button"
                onClick={() => setViewMode('web-layout')}
                className={`px-2 py-0.5 rounded text-[11px] font-medium flex items-center gap-1 transition ${
                  viewMode === 'web-layout' ? 'bg-white text-blue-700 shadow-2xs' : 'text-slate-600 hover:text-slate-900'
                }`}
                title="Continuous View"
              >
                <Layers className="w-3 h-3" />
                <span>Continuous</span>
              </button>
            </div>
          )}

          <button
            type="button"
            onClick={() => setShowFindReplace((prev) => !prev)}
            className={`px-2 py-1 rounded border text-xs font-medium flex items-center gap-1 transition ${
              showFindReplace
                ? 'bg-blue-50 text-blue-700 border-blue-300'
                : 'bg-white hover:bg-slate-50 text-slate-700 border-slate-200'
            }`}
            title="Find & Replace in document"
          >
            <Search className="w-3.5 h-3.5" />
            <span>Find</span>
          </button>

          {!isAuthenticDocxView && (
            <>
              <button
                type="button"
                onClick={() => setShowRuler((prev) => !prev)}
                className={`px-2 py-1 rounded border text-xs font-medium transition hidden sm:inline-flex ${
                  showRuler ? 'bg-blue-50 text-blue-700 border-blue-300' : 'bg-white text-slate-600 border-slate-200 hover:bg-slate-50'
                }`}
              >
                Ruler
              </button>
              <button
                type="button"
                onClick={() => (editMode ? handleCommitEdit() : setEditMode(true))}
                className={`px-2 py-1 rounded border text-xs font-medium flex items-center gap-1 transition ${
                  editMode ? 'bg-emerald-600 text-white border-emerald-600' : 'bg-white text-slate-700 border-slate-200 hover:bg-slate-50'
                }`}
              >
                {editMode ? <Check className="w-3.5 h-3.5" /> : <Edit3 className="w-3.5 h-3.5" />}
                <span>{editMode ? 'Save Page Text' : 'Edit Page'}</span>
              </button>
              {editMode && (
                <button
                  type="button"
                  onClick={handleCancelEdit}
                  className="px-2 py-1 rounded border border-slate-200 bg-white text-slate-600 hover:bg-slate-50 text-xs"
                >
                  Cancel
                </button>
              )}
            </>
          )}
        </div>

        {/* Right: Zoom Controls & Direct .docx Download */}
        <div className="flex items-center gap-2">
          <div className="flex items-center gap-1">
            <button
              type="button"
              onClick={() => setZoomLevel((prev) => Math.max(60, prev - 10))}
              className="p-1 text-slate-600 hover:text-slate-900 rounded hover:bg-slate-100"
              title="Zoom Out"
            >
              <Minus className="w-3.5 h-3.5" />
            </button>
            <input
              type="range"
              min={60}
              max={150}
              step={5}
              value={zoomLevel}
              onChange={(e) => setZoomLevel(Number(e.target.value))}
              className="w-16 sm:w-20 accent-blue-600 h-1.5 bg-slate-200 rounded cursor-pointer"
              title={`Zoom: ${zoomLevel}%`}
            />
            <button
              type="button"
              onClick={() => setZoomLevel((prev) => Math.min(150, prev + 10))}
              className="p-1 text-slate-600 hover:text-slate-900 rounded hover:bg-slate-100"
              title="Zoom In"
            >
              <Plus className="w-3.5 h-3.5" />
            </button>
            <button
              type="button"
              onClick={() => setZoomLevel(100)}
              className="font-mono text-[11px] font-semibold text-slate-700 bg-slate-100 hover:bg-slate-200 px-1.5 py-0.5 rounded tabular-nums"
              title="Reset zoom to 100%"
            >
              {zoomLevel}%
            </button>
            <button
              type="button"
              onClick={handleFitToWidth}
              className="px-2 py-0.5 bg-white border border-slate-200 hover:border-blue-400 text-slate-700 rounded text-[11px] font-medium flex items-center gap-1 transition"
              title="Fit to pane width"
            >
              <Maximize2 className="w-3 h-3 text-slate-500" />
              <span>Fit</span>
            </button>
          </div>

          <button
            type="button"
            onClick={handleDownloadWordDirect}
            className="px-2.5 py-1 bg-slate-900 hover:bg-slate-800 text-white rounded text-[11px] font-medium flex items-center gap-1 transition whitespace-nowrap"
            title="Download Word (.docx)"
          >
            <Download className="w-3 h-3" />
            <span className="hidden sm:inline">Download .docx</span>
          </button>
        </div>
      </div>

      {/* Find & Replace Bar */}
      {showFindReplace && (
        <div className="px-4 py-2 border-b border-slate-200 bg-slate-50 flex flex-wrap items-center gap-2 text-xs z-10">
          <div className="flex items-center gap-1.5 bg-white border border-slate-300 rounded px-2 py-1">
            <Search className="w-3.5 h-3.5 text-slate-400" />
            <input
              type="text"
              placeholder="Find phrase..."
              value={findQuery}
              onChange={(e) => setFindQuery(e.target.value)}
              className="outline-hidden text-slate-800 w-36 sm:w-48 text-xs"
              autoFocus
            />
            {findQuery && (
              <span className="text-[10px] text-slate-500 font-mono tabular-nums">
                {findMatchCount}
              </span>
            )}
          </div>

          <div className="flex items-center gap-1.5 bg-white border border-slate-300 rounded px-2 py-1">
            <Replace className="w-3.5 h-3.5 text-slate-400" />
            <input
              type="text"
              placeholder="Replace with..."
              value={replaceQuery}
              onChange={(e) => setReplaceQuery(e.target.value)}
              className="outline-hidden text-slate-800 w-36 sm:w-48 text-xs"
            />
          </div>

          <button
            type="button"
            onClick={handleReplaceAll}
            disabled={!findQuery || findMatchCount === 0}
            className="px-3 py-1 bg-blue-600 hover:bg-blue-700 text-white rounded font-medium text-xs transition disabled:opacity-50"
          >
            Replace All
          </button>

          <button
            type="button"
            onClick={() => setShowFindReplace(false)}
            className="p-1 text-slate-400 hover:text-slate-700 ml-auto"
          >
            <X className="w-4 h-4" />
          </button>
        </div>
      )}

      {/* Notification Toast */}
      {notification && (
        <div className="px-4 py-1.5 bg-emerald-50 border-b border-emerald-200 text-xs text-emerald-800 flex items-center gap-2 z-10">
          <Check className="w-3.5 h-3.5 text-emerald-600 shrink-0" />
          <span>{notification}</span>
        </div>
      )}

      {/* Ruler (non-DOCX view when toggled on) */}
      {showRuler && !isAuthenticDocxView && (
        <div
          ref={rulerScrollRef}
          className="w-full bg-[#f3f2f1] border-b border-[#d2d0ce] overflow-x-hidden select-none shrink-0 z-10 py-0.5"
        >
          <div style={{ minWidth: `${scaledWidth + 48}px` }} className="w-full flex justify-center">
            <div style={{ width: `${scaledWidth}px`, minWidth: `${scaledWidth}px` }} className="relative overflow-hidden">
              <div
                style={{ width: `${paperDimensions.width}px`, transform: `scale(${scale})`, transformOrigin: 'top left' }}
                className="h-5 bg-white border border-[#d2d0ce] relative flex items-center text-[9px] font-mono text-slate-600"
              >
                <div style={{ width: marginPadding.left }} className="h-full bg-[#e1dfdd] border-r border-[#8a8886]" />
                <div className="flex-1 h-full bg-white relative flex items-center">
                  {Array.from({ length: 8 }).map((_, inchIdx) => (
                    <div
                      key={`inch-${inchIdx}`}
                      style={{ left: `${(inchIdx + 1) * 96}px` }}
                      className="absolute top-0 bottom-0 flex flex-col items-center justify-between"
                    >
                      <span className="text-[9px] font-semibold text-slate-700 leading-none pt-0.5">{inchIdx + 1}</span>
                      <div className="w-px h-2 bg-slate-400" />
                    </div>
                  ))}
                </div>
                <div style={{ width: marginPadding.right }} className="h-full bg-[#e1dfdd] border-l border-[#8a8886]" />
              </div>
            </div>
          </div>
        </div>
      )}

      {/* Main Document Canvas */}
      {isAuthenticDocxView ? (
        <div
          ref={pageContainerRef}
          className="flex-1 overflow-hidden bg-[#ecebe9] relative flex flex-col select-text"
          onClick={() => {
            if (activePopoverIssue) {
              setActivePopoverIssue(null);
              setTargetRect(null);
              onSelectIssue(null);
            }
          }}
        >
          <WordDocumentViewer
            docxBuffer={docxBuffer || null}
            onDocxBufferChange={onDocxBufferChange}
            onSnapshotUpdate={onSnapshotUpdate}
            inPlacePatchSignal={inPlacePatchSignal}
            issues={issues}
            selectedIssueId={selectedIssueId}
            jumpRequestToken={jumpRequestToken}
            onSelectIssue={(issue, rect) => {
              clickedFromPageRef.current = issue.id;
              onSelectIssue(issue.id);
              setActivePopoverIssue(issue);
              setTargetRect(rect);
            }}
            onJumpRectResolved={(issue, rect) => {
              setActivePopoverIssue(issue);
              setTargetRect(rect);
            }}
            zoomLevel={zoomLevel}
            onPageChange={(curr, total) => {
              setCurrentPage(curr);
              setDocxTotalPages(total);
            }}
            onNaturalWidthDetected={setDocxNaturalWidth}
            onContentChange={onChange}
            onOpenHeaderFooterModal={onOpenHeaderFooterModal}
            onApplyFix={handleApplyFixInternal}
            headerText={headerText}
            footerText={footerText}
            isEditable={true}
            strictFormatting={strictFormatting}
            onToggleStrictFormatting={onToggleStrictFormatting}
            onOcrCheckPhoto={onOcrCheckPhoto}
            isOcrScanning={isOcrScanning}
            onPhotoEdited={(oldSrc, saved, nextBuffer) => {
              const escapedOld = oldSrc.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
              const updatedContent = oldSrc
                ? content.replace(new RegExp(`!\\[[^\\]]*\\]\\(${escapedOld}\\)`, 'g'), `![${saved.alt}](${saved.dataUrl})`)
                : content;
              if (onSnapshotUpdate) {
                onSnapshotUpdate(updatedContent, nextBuffer);
              } else {
                onDocxBufferChange?.(nextBuffer);
                if (updatedContent !== content) onChange(updatedContent);
              }
            }}
          />
        </div>
      ) : (
        <div className="flex-1 flex flex-col overflow-hidden bg-[#ecebe9] relative">
          {activePhoto && (
            <InlinePhotoFormatBar
              imageLabel={`Photo ${activePhoto.imageIndex + 1}`}
              widthPx={activePhoto.widthPx}
              heightPx={activePhoto.heightPx}
              altText={activePhoto.alt}
              lockAspect={lockPhotoAspect}
              onToggleLockAspect={() => setLockPhotoAspect((p) => !p)}
              onNumericResize={async (w, h) => {
                if (activePhoto.imgEl) {
                  activePhoto.imgEl.style.width = `${w}px`;
                  activePhoto.imgEl.style.height = `${h}px`;
                  activePhoto.imgEl.style.maxHeight = 'none';
                }
                setPhotoSizeOverrides((prev) => ({ ...prev, [activePhoto.src]: { width: w, height: h } }));
                setActivePhoto((prev) => (prev ? { ...prev, widthPx: w, heightPx: h } : null));
              }}
              onAltChange={(nextAlt) => {
                const escapedOld = activePhoto.src.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
                const updatedContent = content.replace(
                  new RegExp(`!\\[[^\\]]*\\]\\(${escapedOld}\\)`, 'g'),
                  `![${nextAlt}](${activePhoto.src})`
                );
                setActivePhoto((p) => (p ? { ...p, alt: nextAlt } : null));
                if (updatedContent !== content) onChange(updatedContent);
              }}
              toolMode={photoToolMode}
              onChangeToolMode={(mode) => {
                setPhotoToolMode(mode);
                if (mode === 'crop') setCropNorm({ x: 0.08, y: 0.08, w: 0.84, h: 0.84 });
                else if (mode === 'resize') setPhotoAnnotations([]);
              }}
              cropAspect={cropAspect}
              onChangeCropAspect={setCropAspect}
              hasPendingCropOrAnnotations={photoToolMode === 'crop' || photoAnnotations.length > 0}
              onApplyPendingOverlay={async () => {
                const out = await renderTransformedPhotoToDataUrl({
                  src: activePhoto.src,
                  cropNorm: photoToolMode === 'crop' ? cropNorm : null,
                  annotations: photoAnnotations,
                });
                setPhotoAnnotations([]);
                setPhotoToolMode('resize');
                const escapedOld = activePhoto.src.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
                const updatedContent = content.replace(
                  new RegExp(`!\\[[^\\]]*\\]\\(${escapedOld}\\)`, 'g'),
                  `![${activePhoto.alt}](${out.dataUrl})`
                );
                setActivePhoto((p) =>
                  p ? { ...p, src: out.dataUrl, widthPx: Math.min(600, out.width), heightPx: Math.round(Math.min(600, out.width) * (out.height / Math.max(1, out.width))) } : null
                );
                if (updatedContent !== content) onChange(updatedContent);
              }}
              onCancelPendingOverlay={() => {
                setPhotoAnnotations([]);
                setPhotoToolMode('resize');
              }}
              onRotate={async (deg) => {
                const out = await renderTransformedPhotoToDataUrl({
                  src: activePhoto.src,
                  rotationDeg: deg,
                });
                const escapedOld = activePhoto.src.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
                const updatedContent = content.replace(
                  new RegExp(`!\\[[^\\]]*\\]\\(${escapedOld}\\)`, 'g'),
                  `![${activePhoto.alt}](${out.dataUrl})`
                );
                setActivePhoto((p) => (p ? { ...p, src: out.dataUrl } : null));
                if (updatedContent !== content) onChange(updatedContent);
              }}
              onFlip={async (axis) => {
                const out = await renderTransformedPhotoToDataUrl({
                  src: activePhoto.src,
                  flipH: axis === 'h',
                  flipV: axis === 'v',
                });
                const escapedOld = activePhoto.src.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
                const updatedContent = content.replace(
                  new RegExp(`!\\[[^\\]]*\\]\\(${escapedOld}\\)`, 'g'),
                  `![${activePhoto.alt}](${out.dataUrl})`
                );
                setActivePhoto((p) => (p ? { ...p, src: out.dataUrl } : null));
                if (updatedContent !== content) onChange(updatedContent);
              }}
              adjustments={photoAdjustments}
              onPreviewAdjustments={(next) => {
                setPhotoAdjustments(next);
                if (activePhoto.imgEl) {
                  activePhoto.imgEl.style.filter = `brightness(${next.brightness}%) contrast(${next.contrast}%) saturate(${next.saturation}%) ${next.grayscale ? 'grayscale(100%)' : ''}`;
                }
              }}
              onCommitAdjustments={async (next) => {
                setPhotoAdjustments(DEFAULT_PHOTO_ADJUSTMENTS);
                if (activePhoto.imgEl) activePhoto.imgEl.style.filter = 'none';
                const out = await renderTransformedPhotoToDataUrl({
                  src: activePhoto.src,
                  adjustments: next,
                });
                const escapedOld = activePhoto.src.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
                const updatedContent = content.replace(
                  new RegExp(`!\\[[^\\]]*\\]\\(${escapedOld}\\)`, 'g'),
                  `![${activePhoto.alt}](${out.dataUrl})`
                );
                setActivePhoto((p) => (p ? { ...p, src: out.dataUrl } : null));
                if (updatedContent !== content) onChange(updatedContent);
              }}
              onResetAdjustments={() => {
                setPhotoAdjustments(DEFAULT_PHOTO_ADJUSTMENTS);
                if (activePhoto.imgEl) activePhoto.imgEl.style.filter = 'none';
              }}
              onReplaceFile={(file) => {
                const reader = new FileReader();
                reader.onload = () => {
                  if (typeof reader.result === 'string') {
                    const nextUrl = reader.result;
                    const escapedOld = activePhoto.src.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
                    const updatedContent = content.replace(
                      new RegExp(`!\\[[^\\]]*\\]\\(${escapedOld}\\)`, 'g'),
                      `![${activePhoto.alt}](${nextUrl})`
                    );
                    setActivePhoto((p) => (p ? { ...p, src: nextUrl } : null));
                    if (updatedContent !== content) onChange(updatedContent);
                  }
                };
                reader.readAsDataURL(file);
              }}
              onDownloadPhoto={() => {
                const a = document.createElement('a');
                a.href = activePhoto.src;
                a.download = `${(activePhoto.alt || 'photo').replace(/[^a-z0-9_-]+/gi, '_')}.png`;
                a.click();
              }}
              onOcrCheckPhoto={
                onOcrCheckPhoto
                  ? () =>
                      onOcrCheckPhoto({
                        imageIndex: activePhoto.imageIndex,
                        src: activePhoto.src,
                        alt: activePhoto.alt,
                      })
                  : undefined
              }
              isOcrScanning={isOcrScanning}
              onClose={() => {
                if (activePhoto.imgEl) activePhoto.imgEl.style.filter = 'none';
                setActivePhoto(null);
                setPhotoOverlayRect(null);
                setPhotoAnnotations([]);
                setPhotoToolMode('resize');
              }}
            />
          )}
        <div
          ref={pageContainerRef}
          onScroll={handlePageContainerScroll}
          className="flex-1 overflow-x-auto overflow-y-auto p-3 sm:p-5 scroll-smooth bg-[#ecebe9] relative select-text"
          onClick={() => {
            if (activePopoverIssue) {
              setActivePopoverIssue(null);
              setTargetRect(null);
              onSelectIssue(null);
            }
            if (activePhoto) {
              setActivePhoto(null);
              setPhotoOverlayRect(null);
            }
          }}
        >
          <div style={{ minWidth: `${scaledWidth + 48}px` }} className="w-full min-h-full flex flex-col items-center pb-20">
            <div style={{ width: `${scaledWidth}px`, minWidth: `${scaledWidth}px` }} className="flex flex-col items-center relative">
              <div
                ref={nonDocxStageRef}
                style={{ transform: `scale(${scale})`, transformOrigin: 'top left', width: `${paperDimensions.width}px` }}
                className="transition-transform duration-150 flex flex-col items-center relative"
              >
                {viewMode === 'read-mode' ? (
                  <div className="space-y-6 max-w-6xl w-full">
                    <div className="bg-white p-2 rounded-lg border border-slate-200 flex items-center justify-between text-xs">
                      <div className="flex items-center gap-2">
                        <button
                          type="button"
                          onClick={() => setSpreadIndex((prev) => Math.max(0, prev - 1))}
                          disabled={spreadIndex === 0}
                          className="px-2.5 py-1 rounded border border-slate-200 text-slate-700 disabled:opacity-40 flex items-center gap-1"
                        >
                          <ChevronLeft className="w-3.5 h-3.5" />
                          <span>Prev</span>
                        </button>
                        <span className="font-mono text-xs font-semibold text-slate-700 px-2 tabular-nums">
                          Spread {spreadIndex + 1} / {spreadPairs.length}
                        </span>
                        <button
                          type="button"
                          onClick={() => setSpreadIndex((prev) => Math.min(spreadPairs.length - 1, prev + 1))}
                          disabled={spreadIndex >= spreadPairs.length - 1}
                          className="px-2.5 py-1 rounded border border-slate-200 text-slate-700 disabled:opacity-40 flex items-center gap-1"
                        >
                          <span>Next</span>
                          <ChevronRight className="w-3.5 h-3.5" />
                        </button>
                      </div>
                      <span className="text-slate-500 tabular-nums">
                        Pages {spreadPairs[spreadIndex]?.[0]?.pageNumber} – {spreadPairs[spreadIndex]?.[1]?.pageNumber || spreadPairs[spreadIndex]?.[0]?.pageNumber} of {pages.length}
                      </span>
                    </div>

                    {spreadPairs[spreadIndex] && (
                      <div className="grid grid-cols-1 md:grid-cols-2 gap-6 items-start">
                        {spreadPairs[spreadIndex].map((pageItem, pIdx) =>
                          pageItem ? (
                            <div
                              key={`spread-${pageItem.pageNumber}`}
                              id={`doc-word-sheet-${pageItem.pageNumber}`}
                              className="bg-white rounded-xs shadow-md border border-[#d2d0ce] min-h-[950px] p-8 sm:p-12 flex flex-col relative text-[#1e293b]"
                              style={{ fontFamily }}
                            >
                              <div className="border-b border-slate-200 pb-2 mb-6 flex items-center justify-between text-[11px] text-slate-500">
                                <span className="font-semibold text-slate-700 truncate max-w-[70%]">{effectiveHeader}</span>
                                <span className="font-mono">Page {pageItem.pageNumber}</span>
                              </div>
                              <div className="flex-1 text-[14.6px] leading-[1.3]">
                                <RenderDocumentPageStructure
                                  content={pageItem.content}
                                  pageBaseOffset={pageItem.startOffset}
                                  issues={issues.filter((iss) => iss.startOffset < pageItem.endOffset && iss.endOffset >= pageItem.startOffset)}
                                  selectedIssueId={selectedIssueId}
                                  fontFamily={fontFamily}
                                  fontSize={fontSize}
                                  onSelectIssue={(issue, rect) => {
                                    clickedFromPageRef.current = issue.id;
                                    onSelectIssue(issue.id);
                                    setActivePopoverIssue(issue);
                                    setTargetRect(rect);
                                  }}
                                  onPhotoClick={handleSelectNonDocxPhoto}
                                  photoSizeOverrides={photoSizeOverrides}
                                />
                              </div>
                              <div className="border-t border-slate-200 pt-2.5 mt-8 flex items-center justify-between text-[11px] text-slate-500">
                                <span className="truncate max-w-[70%]">{effectiveFooter}</span>
                                <span className="font-mono">Page {pageItem.pageNumber}</span>
                              </div>
                            </div>
                          ) : (
                            <div
                              key={`spread-blank-${pIdx}`}
                              className="bg-slate-50/70 rounded-xs border border-dashed border-slate-300 min-h-[950px] p-8 flex items-center justify-center text-slate-400 text-xs"
                            >
                              End of document
                            </div>
                          )
                        )}
                      </div>
                    )}
                  </div>
                ) : viewMode === 'web-layout' ? (
                  <div
                    style={{ width: paperDimensions.width, fontFamily }}
                    className="bg-white rounded-xs shadow-md border border-[#d2d0ce] min-h-[1050px] p-8 sm:p-14 flex flex-col relative text-[#1e293b]"
                  >
                    <div className="border-b border-slate-200 pb-2.5 mb-8 flex items-center justify-between text-[11px] text-slate-500 select-none">
                      <span className="font-semibold text-slate-700 truncate max-w-[75%]">{effectiveHeader}</span>
                      <span className="font-mono">{stats.wordCount.toLocaleString()} words</span>
                    </div>
                    <div className="flex-1 text-[14.6px] leading-[1.3]">
                      <RenderDocumentPageStructure
                        content={content}
                        pageBaseOffset={0}
                        issues={issues}
                        selectedIssueId={selectedIssueId}
                        fontFamily={fontFamily}
                        fontSize={fontSize}
                        onSelectIssue={(issue, rect) => {
                          clickedFromPageRef.current = issue.id;
                          onSelectIssue(issue.id);
                          setActivePopoverIssue(issue);
                          setTargetRect(rect);
                        }}
                        onPhotoClick={handleSelectNonDocxPhoto}
                        photoSizeOverrides={photoSizeOverrides}
                      />
                    </div>
                    {effectiveFooter && (
                      <div className="border-t border-slate-200 pt-3 mt-12 text-[11px] text-slate-500 select-none">
                        {effectiveFooter}
                      </div>
                    )}
                  </div>
                ) : (
                  <div className="space-y-6 flex flex-col items-center">
                    {pages.map((page, pageIdx) => {
                      const pageIssues = issues.filter(
                        (iss) => iss.startOffset < page.endOffset && iss.endOffset >= page.startOffset
                      );

                      return (
                        <React.Fragment key={`doc-word-fragment-${page.pageNumber}`}>
                          <div
                            id={`doc-word-sheet-${page.pageNumber}`}
                            style={{
                              width: paperDimensions.width,
                              minHeight: paperDimensions.minHeight,
                              paddingTop: `${marginPadding.top}px`,
                              paddingBottom: `${marginPadding.bottom}px`,
                              paddingLeft: `${marginPadding.left}px`,
                              paddingRight: `${marginPadding.right}px`,
                              fontFamily,
                            }}
                            className="bg-white rounded-xs shadow-md border border-[#d2d0ce] flex flex-col relative text-[#1e293b]"
                          >
                            {/* Running Header */}
                            <div
                              style={{ top: '24px', left: `${marginPadding.left}px`, right: `${marginPadding.right}px` }}
                              onClick={() => onOpenHeaderFooterModal?.()}
                              className="absolute flex items-center justify-between text-[11px] text-slate-500 select-none border-b border-slate-200 pb-1.5 cursor-pointer hover:bg-slate-50 rounded px-1"
                              title="Click to edit Running Header"
                            >
                              <span className="font-semibold text-slate-700 truncate max-w-[75%]">{effectiveHeader}</span>
                              {onOpenHeaderFooterModal && (
                                <span className="text-[10px] text-blue-600 font-medium">Edit</span>
                              )}
                            </div>

                            {/* Body */}
                            <div className="flex-1 text-[14.6px] leading-[1.3] relative z-1">
                              {editMode && currentPage === page.pageNumber ? (
                                <textarea
                                  ref={inPageEditorRef}
                                  value={editedText}
                                  onChange={(e) => setEditedText(e.target.value)}
                                  onKeyDown={(e) => {
                                    if ((e.ctrlKey || e.metaKey) && (e.key === 's' || e.key === 'S')) {
                                      e.preventDefault();
                                      handleCommitEdit();
                                    } else if (e.key === 'Escape') {
                                      handleCancelEdit();
                                    }
                                  }}
                                  className="w-full h-full p-3 border border-blue-300 rounded font-sans text-slate-800 text-[14.6px] leading-relaxed outline-hidden focus:ring-2 focus:ring-blue-500 resize-none min-h-[640px] bg-white"
                                  spellCheck={false}
                                  autoFocus
                                />
                              ) : (
                                <RenderDocumentPageStructure
                                  content={page.content}
                                  pageBaseOffset={page.startOffset}
                                  issues={pageIssues}
                                  selectedIssueId={selectedIssueId}
                                  fontFamily={fontFamily}
                                  fontSize={fontSize}
                                  onSelectIssue={(issue, rect) => {
                                    clickedFromPageRef.current = issue.id;
                                    onSelectIssue(issue.id);
                                    setActivePopoverIssue(issue);
                                    setTargetRect(rect);
                                  }}
                                  onPhotoClick={handleSelectNonDocxPhoto}
                                  photoSizeOverrides={photoSizeOverrides}
                                />
                              )}
                            </div>

                            {/* Running Footer */}
                            <div
                              style={{ bottom: '24px', left: `${marginPadding.left}px`, right: `${marginPadding.right}px` }}
                              onClick={() => onOpenHeaderFooterModal?.()}
                              className="absolute flex items-center justify-between text-[11px] text-slate-500 select-none border-t border-slate-200 pt-1.5 cursor-pointer hover:bg-slate-50 rounded px-1"
                              title="Click to edit Running Footer"
                            >
                              <span className="truncate max-w-[70%]">{effectiveFooter}</span>
                              <span className="font-mono text-slate-600 tabular-nums">
                                Page {page.pageNumber} of {pages.length}
                              </span>
                            </div>
                          </div>

                          {/* Subtle Page Divider */}
                          {showBreakGuides && pageIdx < pages.length - 1 && (
                            <div style={{ width: paperDimensions.width }} className="flex items-center gap-3 text-[11px] text-slate-400 select-none">
                              <div className="h-px bg-slate-300 flex-1" />
                              <span className="font-mono">Page {page.pageNumber + 1}</span>
                              <div className="h-px bg-slate-300 flex-1" />
                            </div>
                          )}
                        </React.Fragment>
                      );
                    })}
                  </div>
                )}
                {activePhoto && photoOverlayRect && (
                  <InlinePhotoOverlayBox
                    rect={photoOverlayRect}
                    zoomScale={scale}
                    lockAspect={lockPhotoAspect}
                    toolMode={photoToolMode}
                    cropAspect={cropAspect}
                    cropNorm={cropNorm}
                    onCropNormChange={setCropNorm}
                    annotations={photoAnnotations}
                    onAddAnnotation={(ann) => setPhotoAnnotations((p) => [...p, ann])}
                    onLiveResize={(nextW, nextH) => {
                      if (activePhoto.imgEl && nonDocxStageRef.current) {
                        activePhoto.imgEl.style.width = `${nextW}px`;
                        activePhoto.imgEl.style.height = `${nextH}px`;
                        activePhoto.imgEl.style.maxHeight = 'none';
                        const imgR = activePhoto.imgEl.getBoundingClientRect();
                        const stR = nonDocxStageRef.current.getBoundingClientRect();
                        setPhotoOverlayRect({
                          left: (imgR.left - stR.left) / Math.max(0.25, scale),
                          top: (imgR.top - stR.top) / Math.max(0.25, scale),
                          width: imgR.width / Math.max(0.25, scale),
                          height: imgR.height / Math.max(0.25, scale),
                        });
                      }
                      setActivePhoto((prev) => (prev ? { ...prev, widthPx: nextW, heightPx: nextH } : null));
                    }}
                    onCommitResize={(finalW, finalH) => {
                      setPhotoSizeOverrides((prev) => ({ ...prev, [activePhoto.src]: { width: finalW, height: finalH } }));
                      setActivePhoto((prev) => (prev ? { ...prev, widthPx: finalW, heightPx: finalH } : null));
                    }}
                  />
                )}
              </div>
            </div>
          </div>
        </div>
        </div>
      )}

      {/* Floating Fix Box on Clicked or Jumped Issue */}
      {activePopoverIssue && (
        <FloatingFixBox
          issue={activePopoverIssue}
          targetRect={targetRect}
          onApplyFix={handleApplyFixInternal}
          onApplyManualFix={handleApplyManualFixInternal}
          onIgnoreIssue={(id) => {
            if (onIgnoreIssue) onIgnoreIssue(id);
            setActivePopoverIssue(null);
            setTargetRect(null);
            onSelectIssue(null);
          }}
          onAddCustomDictionaryTerm={onAddCustomDictionaryTerm}
          onClose={() => {
            setActivePopoverIssue(null);
            setTargetRect(null);
            onSelectIssue(null);
          }}
          onJumpToEditor={onJumpToEditor ? () => onJumpToEditor(activePopoverIssue) : undefined}
        />
      )}

      {/* Minimal Bottom Page Navigator */}
      <div className="bg-white border-t border-slate-200 px-3 py-1 flex items-center justify-between text-[11px] text-slate-600 select-none shrink-0 z-10">
        <div className="flex items-center gap-3 tabular-nums">
          <div className="flex items-center gap-1">
            <button
              type="button"
              onClick={() => scrollToPage(currentPage - 1)}
              disabled={currentPage <= 1}
              className="p-0.5 rounded text-slate-600 hover:bg-slate-100 disabled:opacity-35"
              title="Previous Page"
            >
              <ChevronLeft className="w-3.5 h-3.5" />
            </button>
            <span className="font-medium text-slate-700 px-1">
              Page {currentPage} of {isAuthenticDocxView ? docxTotalPages : pages.length}
            </span>
            <button
              type="button"
              onClick={() => scrollToPage(currentPage + 1)}
              disabled={currentPage >= (isAuthenticDocxView ? docxTotalPages : pages.length)}
              className="p-0.5 rounded text-slate-600 hover:bg-slate-100 disabled:opacity-35"
              title="Next Page"
            >
              <ChevronRight className="w-3.5 h-3.5" />
            </button>
          </div>

          <span className="text-slate-300">|</span>
          <span>{stats.wordCount.toLocaleString()} words</span>
        </div>

        <div className="flex items-center gap-2">
          {!isAuthenticDocxView && (
            <button
              type="button"
              onClick={() => setShowBreakGuides((prev) => !prev)}
              className="text-[11px] text-slate-500 hover:text-slate-800 flex items-center gap-1"
            >
              <Scissors className="w-3 h-3" />
              <span>{showBreakGuides ? 'Hide dividers' : 'Show dividers'}</span>
            </button>
          )}
        </div>
      </div>
    </div>
  );
};

// =============================================================================
// Fallback Page Structure Renderer (Markdown / PDF / Text)
// =============================================================================
function RenderDocumentPageStructure({
  content,
  pageBaseOffset = 0,
  issues,
  selectedIssueId,
  fontFamily = 'Calibri',
  fontSize = 11,
  onSelectIssue,
  onPhotoClick,
  photoSizeOverrides = {},
}: {
  content: string;
  pageBaseOffset?: number;
  issues: QAIssue[];
  selectedIssueId: string | null;
  fontFamily?: string;
  fontSize?: number;
  onSelectIssue: (issue: QAIssue, rect: TargetRectBox) => void;
  onPhotoClick: (photo: {
    src: string;
    alt: string;
    caption?: string;
    imgEl?: HTMLImageElement | null;
  }) => void;
  photoSizeOverrides?: Record<string, { width: number; height: number }>;
}) {
  const lines = content.split('\n');
  const elements: React.ReactNode[] = [];

  let i = 0;
  let lineOffsetTracker = 0;

  while (i < lines.length) {
    const rawLine = lines[i];
    const leadingSpaces = rawLine.length - rawLine.trimStart().length;
    const line = rawLine.trim();
    const currentLineStart = pageBaseOffset + lineOffsetTracker;

    const imgMatch = line.match(/^!\[(.*?)\]\((.*?)\)$/);
    if (imgMatch) {
      const alt = imgMatch[1] || 'Document Image';
      const src = imgMatch[2];
      const overrideSize = photoSizeOverrides[src];

      elements.push(
        <div
          key={`img-plate-${i}`}
          className="group relative my-5 p-3 bg-slate-50 border border-slate-200 rounded text-center cursor-pointer hover:border-blue-400 transition"
          onClick={(e) => {
            e.stopPropagation();
            const imgNode = e.currentTarget.querySelector('img');
            onPhotoClick({ src, alt, imgEl: imgNode });
          }}
          title="Click to resize, crop, rotate, adjust, redact, or OCR-check directly inside the page"
        >
          <img
            src={src}
            alt={alt}
            style={overrideSize ? { width: `${overrideSize.width}px`, height: `${overrideSize.height}px`, maxHeight: 'none' } : undefined}
            className={`${overrideSize ? '' : 'max-h-[340px] max-w-full object-contain'} rounded mx-auto`}
            loading="lazy"
          />
          <div className="mt-2 flex items-center justify-center gap-1.5 text-xs text-slate-600">
            <ImageIcon className="w-3.5 h-3.5 text-blue-600" />
            <span>{alt}</span>
          </div>
        </div>
      );

      lineOffsetTracker += rawLine.length + 1;
      i++;
      continue;
    }

    if (line === '---' || line === '***' || line === '___') {
      elements.push(<hr key={`hr-${i}`} className="my-5 border-slate-300" />);
      lineOffsetTracker += rawLine.length + 1;
      i++;
      continue;
    }

    if (line.includes('|') && i + 1 < lines.length && /^\s*\|?\s*[-:]+[-| :]*\|?\s*$/.test(lines[i + 1])) {
      const tableRows: string[] = [];
      const tableStartOffset = currentLineStart;

      while (i < lines.length && lines[i].includes('|') && lines[i].trim().length > 0) {
        tableRows.push(lines[i]);
        lineOffsetTracker += lines[i].length + 1;
        i++;
      }

      elements.push(
        <div key={`table-${tableStartOffset}`} className="my-4 overflow-x-auto">
          <table className="w-full border-collapse border border-slate-300 text-[13px]">
            <thead>
              <tr className="bg-slate-100 text-slate-900 border-b-2 border-slate-400">
                {tableRows[0].replace(/^\|/, '').replace(/\|$/, '').split('|').map((col, cIdx) => (
                  <th key={`th-${cIdx}`} className="border border-slate-300 p-2 text-left font-bold text-xs text-slate-800">
                    <WordFormattedInline text={col.trim()} />
                  </th>
                ))}
              </tr>
            </thead>
            <tbody>
              {tableRows.slice(2).map((row, rIdx) => {
                const cells = row.replace(/^\|/, '').replace(/\|$/, '').split('|').map((c) => c.trim());
                return (
                  <tr key={`tr-${rIdx}`} className={rIdx % 2 === 0 ? 'bg-white' : 'bg-slate-50/50'}>
                    {cells.map((cell, cIdx) => {
                      const isNumeric = /^[$€£¥₹]?\s*-?\d+(?:,\d{2,3})*(?:\.\d+)?%?$/.test(cell);
                      return (
                        <td
                          key={`td-${cIdx}`}
                          className={`border border-slate-300 p-2 text-slate-800 ${isNumeric ? 'text-right font-mono' : 'text-left'}`}
                        >
                          <WordFormattedInline text={cell} />
                        </td>
                      );
                    })}
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>
      );
      continue;
    }

    if (line.startsWith('> ')) {
      elements.push(
        <div key={`quote-${i}`} className="my-3 pl-4 py-2 border-l-4 border-blue-600 bg-blue-50/50 rounded-r text-slate-700 italic text-[14px]">
          <RenderTextWithWordTags
            text={line.slice(2)}
            lineStartOffset={currentLineStart + leadingSpaces + 2}
            issues={issues}
            selectedIssueId={selectedIssueId}
            onSelectIssue={onSelectIssue}
          />
        </div>
      );
      lineOffsetTracker += rawLine.length + 1;
      i++;
      continue;
    }

    if (line.startsWith('# ')) {
      elements.push(
        <h1
          key={`h1-${i}`}
          className="font-bold text-slate-900 border-b border-slate-200 pb-1.5 mt-5 mb-3 tracking-tight"
          style={{ fontSize: '18pt', fontFamily }}
        >
          <RenderTextWithWordTags
            text={line.slice(2)}
            lineStartOffset={currentLineStart + leadingSpaces + 2}
            issues={issues}
            selectedIssueId={selectedIssueId}
            onSelectIssue={onSelectIssue}
          />
        </h1>
      );
    } else if (line.startsWith('## ')) {
      elements.push(
        <h2
          key={`h2-${i}`}
          className="font-bold text-slate-800 border-b border-slate-100 pb-1 mt-4 mb-2 tracking-tight"
          style={{ fontSize: '13.5pt', fontFamily }}
        >
          <RenderTextWithWordTags
            text={line.slice(3)}
            lineStartOffset={currentLineStart + leadingSpaces + 3}
            issues={issues}
            selectedIssueId={selectedIssueId}
            onSelectIssue={onSelectIssue}
          />
        </h2>
      );
    } else if (line.startsWith('### ')) {
      elements.push(
        <h3 key={`h3-${i}`} className="font-bold text-slate-800 mt-3 mb-1.5" style={{ fontSize: '12pt', fontFamily }}>
          <RenderTextWithWordTags
            text={line.slice(4)}
            lineStartOffset={currentLineStart + leadingSpaces + 4}
            issues={issues}
            selectedIssueId={selectedIssueId}
            onSelectIssue={onSelectIssue}
          />
        </h3>
      );
    } else if (line.startsWith('- ') || line.startsWith('* ')) {
      elements.push(
        <li key={`li-${i}`} className="ml-6 list-disc text-slate-800 my-1 leading-[1.35]" style={{ fontSize: `${fontSize}pt` }}>
          <RenderTextWithWordTags
            text={line.slice(2)}
            lineStartOffset={currentLineStart + leadingSpaces + 2}
            issues={issues}
            selectedIssueId={selectedIssueId}
            onSelectIssue={onSelectIssue}
          />
        </li>
      );
    } else if (/^\d+\.\s+/.test(line)) {
      const match = line.match(/^(\d+\.\s+)(.*)$/);
      elements.push(
        <li key={`oli-${i}`} className="ml-6 list-decimal text-slate-800 my-1 leading-[1.35]" style={{ fontSize: `${fontSize}pt` }}>
          <RenderTextWithWordTags
            text={match ? match[2] : line}
            lineStartOffset={currentLineStart + leadingSpaces + (match ? match[1].length : 0)}
            issues={issues}
            selectedIssueId={selectedIssueId}
            onSelectIssue={onSelectIssue}
          />
        </li>
      );
    } else if (line.length === 0) {
      elements.push(<div key={`blank-${i}`} className="h-2.5" />);
    } else {
      elements.push(
        <p key={`p-${i}`} className="text-slate-800 my-1.5 leading-[1.35]" style={{ fontSize: `${fontSize}pt` }}>
          <RenderTextWithWordTags
            text={rawLine}
            lineStartOffset={currentLineStart}
            issues={issues}
            selectedIssueId={selectedIssueId}
            onSelectIssue={onSelectIssue}
          />
        </p>
      );
    }

    lineOffsetTracker += rawLine.length + 1;
    i++;
  }

  return <div>{elements}</div>;
}

function RenderTextWithWordTags({
  text,
  lineStartOffset,
  issues,
  selectedIssueId,
  onSelectIssue,
}: {
  text: string;
  lineStartOffset: number;
  issues: QAIssue[];
  selectedIssueId: string | null;
  onSelectIssue: (issue: QAIssue, rect: TargetRectBox) => void;
}) {
  const lineEndOffset = lineStartOffset + text.length;
  const lineIssues = issues.filter(
    (issue) => issue.startOffset < lineEndOffset && issue.endOffset > lineStartOffset
  );

  if (lineIssues.length === 0) {
    return <WordFormattedInline text={text} />;
  }

  const segments: React.ReactNode[] = [];
  let currentPos = 0;
  const sortedIssues = [...lineIssues].sort((a, b) => a.startOffset - b.startOffset);

  for (const issue of sortedIssues) {
    const relStart = Math.max(0, issue.startOffset - lineStartOffset);
    const relEnd = Math.min(text.length, issue.endOffset - lineStartOffset);

    if (relStart < currentPos) continue;

    if (relStart > currentPos) {
      segments.push(<WordFormattedInline key={`plain-${currentPos}`} text={text.slice(currentPos, relStart)} />);
    }

    const isSelected = issue.id === selectedIssueId;
    const isCritical = issue.severity === 'critical';
    const isWarning = issue.severity === 'warning';

    segments.push(
      <mark
        key={`issue-tag-${issue.id}`}
        id={`page-issue-tag-${issue.id}`}
        data-issue-id={issue.id}
        onClick={(e) => {
          e.stopPropagation();
          const domRect = e.currentTarget.getBoundingClientRect();
          onSelectIssue(issue, {
            top: domRect.top,
            bottom: domRect.bottom,
            left: domRect.left,
            right: domRect.right,
            width: domRect.width,
            height: domRect.height,
          });
        }}
        className={`cursor-pointer rounded-xs px-0.5 transition ${
          isCritical
            ? 'bg-rose-100 text-rose-950 border-b-2 border-rose-500 hover:bg-rose-200'
            : isWarning
            ? 'bg-amber-100 text-amber-950 border-b-2 border-amber-500 hover:bg-amber-200'
            : 'bg-blue-100 text-blue-950 border-b-2 border-blue-500 hover:bg-blue-200'
        } ${isSelected ? 'ring-2 ring-blue-600' : ''}`}
        title={`${issue.title}: ${issue.description}`}
      >
        {text.slice(relStart, relEnd)}
      </mark>
    );

    currentPos = relEnd;
  }

  if (currentPos < text.length) {
    segments.push(<WordFormattedInline key="plain-end" text={text.slice(currentPos)} />);
  }

  return <span>{segments}</span>;
}

const WordFormattedInline: React.FC<{ text: string }> = ({ text }) => {
  if (!text) return null;

  const parts: React.ReactNode[] = [];
  const regex = /(\*\*\*[\s\S]+?\*\*\*|\*\*[\s\S]+?\*\*|__[\s\S]+?__|<u>[\s\S]+?<\/u>|~~[\s\S]+?~~|<del>[\s\S]+?<\/del>|<s>[\s\S]+?<\/s>|<mark>[\s\S]+?<\/mark>|==[\s\S]+?==|`[^`]+?`|<code>[\s\S]+?<\/code>|<sub>[\s\S]+?<\/sub>|<sup>[\s\S]+?<\/sup>|\*[^*]+?\*)/g;
  let lastIndex = 0;
  let match;

  while ((match = regex.exec(text)) !== null) {
    if (match.index > lastIndex) {
      parts.push(text.slice(lastIndex, match.index));
    }
    const token = match[0];
    const key = match.index;

    if (token.startsWith('***') && token.endsWith('***') && token.length >= 6) {
      parts.push(<strong key={key} className="font-bold"><em className="italic">{token.slice(3, -3)}</em></strong>);
    } else if (token.startsWith('**') && token.endsWith('**') && token.length >= 4) {
      parts.push(<strong key={key} className="font-bold">{token.slice(2, -2)}</strong>);
    } else if ((token.startsWith('<u>') && token.endsWith('</u>') && token.length >= 7) || (token.startsWith('__') && token.endsWith('__') && token.length >= 4)) {
      const inner = token.startsWith('<u>') ? token.slice(3, -4) : token.slice(2, -2);
      parts.push(<u key={key} className="underline underline-offset-2">{inner}</u>);
    } else if ((token.startsWith('~~') && token.endsWith('~~') && token.length >= 4) || (token.startsWith('<del>') && token.endsWith('</del>') && token.length >= 11) || (token.startsWith('<s>') && token.endsWith('</s>') && token.length >= 7)) {
      const inner = token.startsWith('~~') ? token.slice(2, -2) : token.startsWith('<del>') ? token.slice(5, -6) : token.slice(3, -4);
      parts.push(<del key={key} className="line-through text-slate-500">{inner}</del>);
    } else if ((token.startsWith('<mark>') && token.endsWith('</mark>') && token.length >= 13) || (token.startsWith('==') && token.endsWith('==') && token.length >= 4)) {
      const inner = token.startsWith('<mark>') ? token.slice(6, -7) : token.slice(2, -2);
      parts.push(<mark key={key} className="bg-amber-200/90 px-1 py-0.5 rounded-2xs">{inner}</mark>);
    } else if ((token.startsWith('`') && token.endsWith('`') && token.length >= 2) || (token.startsWith('<code>') && token.endsWith('</code>') && token.length >= 13)) {
      const inner = token.startsWith('`') ? token.slice(1, -1) : token.slice(6, -7);
      parts.push(<code key={key} className="font-mono text-[12.5px] bg-slate-100 px-1 py-0.5 rounded">{inner}</code>);
    } else if (token.startsWith('<sub>') && token.endsWith('</sub>') && token.length >= 11) {
      parts.push(<sub key={key} className="text-[10px]">{token.slice(5, -6)}</sub>);
    } else if (token.startsWith('<sup>') && token.endsWith('</sup>') && token.length >= 11) {
      parts.push(<sup key={key} className="text-[10px]">{token.slice(5, -6)}</sup>);
    } else if (token.startsWith('*') && token.endsWith('*') && token.length >= 2) {
      parts.push(<em key={key} className="italic">{token.slice(1, -1)}</em>);
    } else {
      parts.push(token);
    }

    lastIndex = regex.lastIndex;
  }

  if (lastIndex < text.length) {
    parts.push(text.slice(lastIndex));
  }

  return <span>{parts.length > 0 ? parts : text}</span>;
};
