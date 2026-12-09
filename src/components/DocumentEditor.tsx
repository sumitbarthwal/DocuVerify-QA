import React, { useState, useRef, useEffect } from 'react';
import {
  Bold,
  Italic,
  Heading1,
  Heading2,
  List,
  Table as TableIcon,
  Search,
  Replace,
  Eye,
  Edit3,
  Clock,
  FileText,
  Wand2,
  Check,
  X,
  Maximize2,
  Minimize2,
  PanelRightClose,
  PanelRightOpen,
  Image as ImageIcon,
  Scissors,
  Columns2,
  AlertCircle,
  ImagePlus,
} from 'lucide-react';
import { QAIssue, ReportStats } from '../types';
import { autoFormatDocumentText } from '../services/uniformityRules';
import { patchDocxArrayBuffer, insertImageIntoDocx } from '../services/docxEngineService';
import { DocumentPageView } from './DocumentPageView';
import { WordDocumentViewer, DocxInPlacePatchSignal, TargetRectBox } from './WordDocumentViewer';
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
  loadImageElement,
} from './InlinePhotoEditor';

interface DocumentEditorProps {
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
  onOpenExportPreview?: () => void;
  filename?: string;
  isQaScanning?: boolean;
  strictFormatting?: boolean;
  onToggleStrictFormatting?: () => void;
  isSidebarCollapsed?: boolean;
  onToggleSidebar?: () => void;
  isFullscreen?: boolean;
  onToggleFullscreen?: () => void;
  fullscreenIssuesDrawer?: React.ReactNode;
  onOcrCheckPhoto?: (imageInfo: {
    imageIndex: number;
    src: string;
    alt: string;
  }) => void;
  isOcrScanning?: boolean;
}

/**
 * Computes exact pixel Y offset of `charIndex` inside a wrapped <textarea> using an offscreen mirror.
 */
function scrollTextareaToOffset(textarea: HTMLTextAreaElement, fullText: string, charIndex: number) {
  try {
    const cs = window.getComputedStyle(textarea);
    const mirror = document.createElement('div');
    mirror.style.position = 'fixed';
    mirror.style.top = '-9999px';
    mirror.style.left = '-9999px';
    mirror.style.visibility = 'hidden';
    mirror.style.whiteSpace = 'pre-wrap';
    mirror.style.wordWrap = 'break-word';
    mirror.style.boxSizing = cs.boxSizing;
    mirror.style.width = `${textarea.clientWidth}px`;
    mirror.style.paddingTop = cs.paddingTop;
    mirror.style.paddingRight = cs.paddingRight;
    mirror.style.paddingBottom = cs.paddingBottom;
    mirror.style.paddingLeft = cs.paddingLeft;
    mirror.style.fontFamily = cs.fontFamily;
    mirror.style.fontSize = cs.fontSize;
    mirror.style.lineHeight = cs.lineHeight;
    mirror.style.letterSpacing = cs.letterSpacing;
    mirror.textContent = fullText.slice(0, charIndex);

    const marker = document.createElement('span');
    marker.textContent = '|';
    mirror.appendChild(marker);
    document.body.appendChild(mirror);

    const targetY = marker.offsetTop;
    document.body.removeChild(mirror);

    textarea.scrollTop = Math.max(0, targetY - textarea.clientHeight * 0.4);
  } catch {
    const textBefore = fullText.slice(0, charIndex);
    const line = (textBefore.match(/\n/g) || []).length;
    textarea.scrollTop = Math.max(0, line * 24 - 120);
  }
}

export const DocumentEditor: React.FC<DocumentEditorProps> = ({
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
  images,
  onOpenHeaderFooterModal,
  onApplyFix,
  onApplyManualFix,
  onIgnoreIssue,
  onAddCustomDictionaryTerm,
  onOpenExportPreview,
  filename,
  isQaScanning,
  strictFormatting = true,
  onToggleStrictFormatting,
  isSidebarCollapsed = false,
  onToggleSidebar,
  isFullscreen = false,
  onToggleFullscreen,
  fullscreenIssuesDrawer,
  onOcrCheckPhoto,
  isOcrScanning = false,
}) => {
  const [viewMode, setViewMode] = useState<'page' | 'split' | 'edit' | 'preview'>('page');
  const [showFindReplace, setShowFindReplace] = useState(false);
  const [findQuery, setFindQuery] = useState('');
  const [replaceQuery, setReplaceQuery] = useState('');
  const [matchCount, setMatchCount] = useState(0);
  const [formatNotice, setFormatNotice] = useState<string | null>(null);
  const [showFullscreenDrawer, setShowFullscreenDrawer] = useState(false);

  // Floating fix box state in Audit Overlay Mode
  const [overlayActiveIssue, setOverlayActiveIssue] = useState<QAIssue | null>(null);
  const [overlayTargetRect, setOverlayTargetRect] = useState<TargetRectBox | null>(null);

  // In-pane photo editing state for Audit Mode (non-DOCX)
  const [auditPhoto, setAuditPhoto] = useState<{
    imgEl?: HTMLImageElement | null;
    src: string;
    alt: string;
    imageIndex: number;
    widthPx: number;
    heightPx: number;
  } | null>(null);
  const [auditPhotoOverlayRect, setAuditPhotoOverlayRect] = useState<PhotoRectBox | null>(null);
  const [auditPhotoToolMode, setAuditPhotoToolMode] = useState<InlinePhotoToolMode>('resize');
  const [auditLockAspect, setAuditLockAspect] = useState(true);
  const [auditCropAspect, setAuditCropAspect] = useState<CropAspectPreset>('free');
  const [auditCropNorm, setAuditCropNorm] = useState({ x: 0.08, y: 0.08, w: 0.84, h: 0.84 });
  const [auditAnnotations, setAuditAnnotations] = useState<PhotoAnnotation[]>([]);
  const [auditAdjustments, setAuditAdjustments] = useState<PhotoAdjustmentState>(DEFAULT_PHOTO_ADJUSTMENTS);
  const [auditPhotoSizes, setAuditPhotoSizes] = useState<Record<string, { width: number; height: number }>>({});

  const textareaRef = useRef<HTMLTextAreaElement>(null);
  const previewContainerRef = useRef<HTMLDivElement>(null);
  const auditStageRef = useRef<HTMLDivElement>(null);
  const lineNumbersRef = useRef<HTMLDivElement>(null);
  const insertPhotoInputRef = useRef<HTMLInputElement>(null);
  const patchTokenRef = useRef<number>(2000);
  const overlayClickRef = useRef<string | null>(null);

  const handleScroll = (e: React.UIEvent<HTMLTextAreaElement>) => {
    if (lineNumbersRef.current) {
      lineNumbersRef.current.scrollTop = e.currentTarget.scrollTop;
    }
  };

  // Escape exits full-screen mode when no floating box is active
  useEffect(() => {
    if (!isFullscreen || !onToggleFullscreen) return;
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape' && !overlayActiveIssue && !auditPhoto) {
        onToggleFullscreen();
      }
    };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, [isFullscreen, onToggleFullscreen, overlayActiveIssue, auditPhoto]);

  // Format actions helper (for Source/Split textarea)
  const insertFormatting = (prefix: string, suffix: string = '') => {
    const textarea = textareaRef.current;
    if (!textarea) return;

    const start = textarea.selectionStart;
    const end = textarea.selectionEnd;
    const selected = content.slice(start, end);

    const newText = content.slice(0, start) + prefix + (selected || 'Text') + suffix + content.slice(end);
    onChange(newText);

    setTimeout(() => {
      textarea.focus();
      textarea.setSelectionRange(start + prefix.length, end + prefix.length + (selected ? 0 : 4));
    }, 10);
  };

  const handleInsertTable = () => {
    const tableTemplate = `\n| Metric Name | Baseline | Target | Actual |\n|---|---|---|---|\n| Item 1 | 100 | 110 | 108 |\n`;
    insertFormatting(tableTemplate);
  };

  const handleAutoFormat = () => {
    if (docxBuffer && strictFormatting) {
      setFormatNotice('Strict Formatting is active — original Word styles and layout are locked');
      setTimeout(() => setFormatNotice(null), 3000);
      return;
    }
    const formatted = autoFormatDocumentText(content);
    onChange(formatted);
    setFormatNotice('Document whitespace and table columns aligned');
    setTimeout(() => setFormatNotice(null), 3000);
  };

  const handleInsertPageBreak = () => {
    insertFormatting('\n\n---\n\n');
    setFormatNotice('Page break inserted');
    setTimeout(() => setFormatNotice(null), 2200);
  };

  // Find and replace operations
  useEffect(() => {
    if (!findQuery) {
      setMatchCount(0);
      return;
    }
    try {
      const regex = new RegExp(escapeRegExp(findQuery), 'gi');
      const matches = content.match(regex);
      setMatchCount(matches ? matches.length : 0);
    } catch {
      setMatchCount(0);
    }
  }, [findQuery, content]);

  const handleInsertPhotoSelected = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = async () => {
      if (typeof reader.result === 'string') {
        const dataUrl = reader.result;
        const cleanName = file.name.replace(/\.[^/.]+$/, '').replace(/[_-]+/g, ' ') || 'Inserted Photo';
        let widthPx = 440;
        let heightPx = 300;
        try {
          const img = await loadImageElement(dataUrl);
          const ratio = img.naturalHeight / Math.max(1, img.naturalWidth);
          widthPx = Math.min(540, Math.max(120, img.naturalWidth || 440));
          heightPx = Math.max(60, Math.round(widthPx * ratio));
        } catch {
          // keep sensible defaults
        }

        const mdSnippet = `\n\n![${cleanName}](${dataUrl})\n\n`;
        let updatedContent = content;
        if (textareaRef.current && (viewMode === 'edit' || viewMode === 'split')) {
          const pos = textareaRef.current.selectionStart ?? content.length;
          updatedContent = content.slice(0, pos) + mdSnippet + content.slice(pos);
        } else {
          updatedContent = `${content.trimEnd()}${mdSnippet}`;
        }

        let nextBuffer = docxBuffer || null;
        if (docxBuffer) {
          nextBuffer = await insertImageIntoDocx(docxBuffer, {
            imageDataUrl: dataUrl,
            altText: cleanName,
            widthPx,
            heightPx,
          });
        }
        if (onSnapshotUpdate) {
          onSnapshotUpdate(updatedContent, nextBuffer);
        } else {
          if (nextBuffer && onDocxBufferChange) onDocxBufferChange(nextBuffer);
          onChange(updatedContent);
        }
        setFormatNotice(`Inserted "${cleanName}" — click the photograph in Word View to resize or edit directly`);
        setTimeout(() => setFormatNotice(null), 3200);
      }
    };
    reader.readAsDataURL(file);
    e.target.value = '';
  };

  const handleSelectAuditPhoto = (photo: { src: string; alt: string; imgEl?: HTMLImageElement | null }) => {
    const stageEl = auditStageRef.current;
    let imageIndex = 0;
    let widthPx = auditPhotoSizes[photo.src]?.width || 360;
    let heightPx = auditPhotoSizes[photo.src]?.height || 240;
    let rect: PhotoRectBox | null = null;
    if (photo.imgEl && stageEl) {
      const imgs = Array.from(stageEl.querySelectorAll('img'));
      const foundIdx = imgs.indexOf(photo.imgEl);
      if (foundIdx >= 0) imageIndex = foundIdx;
      const imgR = photo.imgEl.getBoundingClientRect();
      const stR = stageEl.getBoundingClientRect();
      widthPx = Math.max(24, Math.round(imgR.width));
      heightPx = Math.max(24, Math.round(imgR.height));
      rect = {
        left: imgR.left - stR.left,
        top: imgR.top - stR.top,
        width: imgR.width,
        height: imgR.height,
      };
    }
    setAuditPhotoToolMode('resize');
    setAuditAnnotations([]);
    setAuditAdjustments(DEFAULT_PHOTO_ADJUSTMENTS);
    setAuditPhoto({
      imgEl: photo.imgEl,
      src: photo.src,
      alt: photo.alt,
      imageIndex,
      widthPx,
      heightPx,
    });
    setAuditPhotoOverlayRect(rect);
  };

  useEffect(() => {
    if (!auditPhoto || viewMode !== 'preview' || docxBuffer) return;
    const raf = requestAnimationFrame(() => {
      const stageEl = auditStageRef.current;
      if (!stageEl) return;
      const imgs = Array.from(stageEl.querySelectorAll('img'));
      const targetImg = imgs[auditPhoto.imageIndex] || auditPhoto.imgEl;
      if (!targetImg) return;
      const imgR = targetImg.getBoundingClientRect();
      const stR = stageEl.getBoundingClientRect();
      setAuditPhotoOverlayRect({
        left: imgR.left - stR.left,
        top: imgR.top - stR.top,
        width: imgR.width,
        height: imgR.height,
      });
    });
    return () => cancelAnimationFrame(raf);
  }, [auditPhoto?.src, auditPhoto?.imageIndex, auditPhoto?.widthPx, auditPhoto?.heightPx, viewMode, docxBuffer, content]);

  const handleReplaceAll = async () => {
    if (!findQuery) return;
    try {
      const regex = new RegExp(escapeRegExp(findQuery), 'gi');
      const updated = content.replace(regex, replaceQuery);

      if (docxBuffer) {
        const replacements = [{ oldText: findQuery, newText: replaceQuery }];
        const patched = await patchDocxArrayBuffer(docxBuffer, replacements);
        onTriggerInPlacePatch?.({
          token: ++patchTokenRef.current,
          replacements,
          resultBuffer: patched,
        });
        if (onSnapshotUpdate) {
          onSnapshotUpdate(updated, patched);
        } else {
          onDocxBufferChange?.(patched);
          onChange(updated);
        }
      } else {
        onChange(updated);
      }
    } catch (err) {
      console.error(err);
    }
  };

  const lineCount = React.useMemo(() => Math.max(1, (content.match(/\n/g) || []).length + 1), [content]);
  const lineNumbers = React.useMemo(() => {
    if (viewMode !== 'edit' && viewMode !== 'split') return [];
    const cap = viewMode === 'split' ? Math.min(lineCount, 300) : Math.min(lineCount, 4000);
    return Array.from({ length: cap }, (_, i) => i + 1);
  }, [lineCount, viewMode]);

  const jumpToIssueInEditor = (issue: QAIssue) => {
    setViewMode('edit');
    setTimeout(() => {
      if (textareaRef.current && issue.startOffset >= 0) {
        textareaRef.current.focus();
        textareaRef.current.setSelectionRange(issue.startOffset, issue.endOffset);
        scrollTextareaToOffset(textareaRef.current, content, issue.startOffset);
      }
    }, 50);
  };

  // Scroll to selected issue phrase in Split, Source Editor, or Audit Overlay
  useEffect(() => {
    if (!selectedIssueId) {
      setOverlayActiveIssue(null);
      setOverlayTargetRect(null);
      return;
    }

    const issue = issues.find((i) => i.id === selectedIssueId);
    if (!issue) return;

    if (viewMode === 'preview' && !docxBuffer) {
      const fromOverlay = overlayClickRef.current === selectedIssueId;
      overlayClickRef.current = null;
      setOverlayActiveIssue(issue);

      if (fromOverlay) return;

      const el = document.getElementById(`issue-highlight-${selectedIssueId}`);
      if (el) {
        el.scrollIntoView({ behavior: 'smooth', block: 'center', inline: 'nearest' });
        el.classList.add('word-qa-jump-pulse');
        setTimeout(() => {
          if (el.isConnected) {
            const rect = el.getBoundingClientRect();
            setOverlayTargetRect({
              top: rect.top,
              bottom: rect.bottom,
              left: rect.left,
              right: rect.right,
              width: rect.width,
              height: rect.height,
            });
          }
          el.classList.remove('word-qa-jump-pulse');
        }, 250);
      } else if (typeof issue.imageIndex === 'number' && auditStageRef.current) {
        const imgs = Array.from(auditStageRef.current.querySelectorAll<HTMLImageElement>('img')) as HTMLImageElement[];
        const targetImg = imgs[issue.imageIndex];
        if (targetImg) {
          targetImg.scrollIntoView({ behavior: 'smooth', block: 'center', inline: 'nearest' });
          targetImg.classList.add('word-qa-jump-pulse');
          setTimeout(() => {
            if (targetImg.isConnected) {
              const rect = targetImg.getBoundingClientRect();
              setOverlayTargetRect({
                top: rect.top,
                bottom: rect.bottom,
                left: rect.left,
                right: rect.right,
                width: rect.width,
                height: rect.height,
              });
            }
            targetImg.classList.remove('word-qa-jump-pulse');
          }, 260);
        } else {
          setOverlayTargetRect(null);
        }
      } else {
        setOverlayTargetRect(null);
      }
    } else if ((viewMode === 'edit' || viewMode === 'split') && textareaRef.current) {
      if (issue.startOffset >= 0 && issue.endOffset <= content.length) {
        textareaRef.current.focus();
        textareaRef.current.setSelectionRange(issue.startOffset, issue.endOffset);
        scrollTextareaToOffset(textareaRef.current, content, issue.startOffset);
      } else if (issue.originalText) {
        const idx = content.toLowerCase().indexOf(issue.originalText.trim().toLowerCase());
        if (idx !== -1) {
          textareaRef.current.focus();
          textareaRef.current.setSelectionRange(idx, idx + issue.originalText.trim().length);
          scrollTextareaToOffset(textareaRef.current, content, idx);
        }
      }
    }
  }, [selectedIssueId, jumpRequestToken, viewMode, issues, content, docxBuffer]);

  const showRawSourceTools = viewMode === 'edit' || viewMode === 'split' || !docxBuffer;

  return (
    <div
      className={
        isFullscreen
          ? 'fixed inset-0 z-50 bg-white flex flex-col overflow-hidden select-text'
          : 'flex flex-col h-full w-full bg-white rounded-xl border border-slate-200 shadow-xs overflow-hidden relative select-text'
      }
    >
      {/* Clean Single Top Toolbar */}
      <div className="px-3 py-2 border-b border-slate-200 bg-white flex flex-wrap items-center justify-between gap-2 select-none shrink-0">
        <div className="flex items-center gap-1 flex-wrap">
          {showRawSourceTools && (
            <>
              <button
                type="button"
                onClick={() => insertFormatting('**', '**')}
                className="p-1.5 text-slate-600 hover:text-slate-900 hover:bg-slate-100 rounded transition"
                title="Bold"
              >
                <Bold className="w-4 h-4" />
              </button>
              <button
                type="button"
                onClick={() => insertFormatting('*', '*')}
                className="p-1.5 text-slate-600 hover:text-slate-900 hover:bg-slate-100 rounded transition"
                title="Italic"
              >
                <Italic className="w-4 h-4" />
              </button>
              <button
                type="button"
                onClick={() => insertFormatting('# ')}
                className="p-1.5 text-slate-600 hover:text-slate-900 hover:bg-slate-100 rounded transition"
                title="Heading 1"
              >
                <Heading1 className="w-4 h-4" />
              </button>
              <button
                type="button"
                onClick={() => insertFormatting('## ')}
                className="p-1.5 text-slate-600 hover:text-slate-900 hover:bg-slate-100 rounded transition"
                title="Heading 2"
              >
                <Heading2 className="w-4 h-4" />
              </button>
              <button
                type="button"
                onClick={() => insertFormatting('- ')}
                className="p-1.5 text-slate-600 hover:text-slate-900 hover:bg-slate-100 rounded transition"
                title="Bullet List"
              >
                <List className="w-4 h-4" />
              </button>
              <button
                type="button"
                onClick={handleInsertTable}
                className="p-1.5 text-slate-600 hover:text-slate-900 hover:bg-slate-100 rounded transition"
                title="Insert Table"
              >
                <TableIcon className="w-4 h-4" />
              </button>
              <button
                type="button"
                onClick={handleInsertPageBreak}
                className="px-2 py-1 text-slate-700 hover:bg-slate-100 border border-slate-200 rounded transition flex items-center gap-1 text-xs font-medium"
                title="Insert page break"
              >
                <Scissors className="w-3.5 h-3.5 text-slate-500" />
                <span className="hidden lg:inline">Break</span>
              </button>
              <div className="h-4 w-px bg-slate-200 mx-1" />
            </>
          )}

          {!docxBuffer && (
            <button
              type="button"
              onClick={handleAutoFormat}
              className="px-2 py-1 text-slate-700 hover:bg-slate-100 border border-slate-200 rounded transition flex items-center gap-1 text-xs font-medium"
              title="Clean spacing and align tables"
            >
              <Wand2 className="w-3.5 h-3.5 text-slate-600" />
              <span className="hidden sm:inline">Format</span>
            </button>
          )}

          <button
            type="button"
            onClick={() => insertPhotoInputRef.current?.click()}
            className="px-2 py-1 text-slate-700 hover:bg-slate-100 border border-slate-200 rounded transition flex items-center gap-1 text-xs font-medium"
            title="Insert and edit a new photograph in the document"
          >
            <ImagePlus className="w-3.5 h-3.5 text-slate-600" />
            <span className="hidden sm:inline">Photo</span>
          </button>
          <input
            ref={insertPhotoInputRef}
            type="file"
            accept="image/*"
            onChange={handleInsertPhotoSelected}
            className="hidden"
          />

          <button
            type="button"
            onClick={() => setShowFindReplace(!showFindReplace)}
            className={`px-2 py-1 rounded transition flex items-center gap-1 text-xs font-medium border ${
              showFindReplace
                ? 'bg-blue-50 text-blue-700 border-blue-200'
                : 'text-slate-600 border-transparent hover:bg-slate-100'
            }`}
            title="Find and Replace"
          >
            <Search className="w-3.5 h-3.5" />
            <span className="hidden sm:inline">Find</span>
          </button>
        </div>

        {/* View Mode Switcher & Pane Expand / Full-Screen Controls */}
        <div className="flex items-center gap-1.5 flex-wrap">
          <div className="flex items-center gap-0.5 bg-slate-100 p-0.5 rounded-lg text-xs font-medium border border-slate-200">
            <button
              type="button"
              onClick={() => {
                setViewMode('page');
                setOverlayActiveIssue(null);
              }}
              className={`px-2.5 py-1 rounded-md flex items-center gap-1.5 transition whitespace-nowrap ${
                viewMode === 'page'
                  ? 'bg-white text-slate-900 font-semibold shadow-2xs'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              <FileText className="w-3.5 h-3.5" />
              <span>Word View</span>
            </button>

            <button
              type="button"
              onClick={() => {
                setViewMode('split');
                setOverlayActiveIssue(null);
              }}
              className={`px-2.5 py-1 rounded-md flex items-center gap-1.5 transition whitespace-nowrap ${
                viewMode === 'split'
                  ? 'bg-white text-slate-900 font-semibold shadow-2xs'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              <Columns2 className="w-3.5 h-3.5" />
              <span>Split</span>
            </button>

            <button
              type="button"
              onClick={() => {
                setViewMode('preview');
                setOverlayActiveIssue(null);
              }}
              className={`px-2.5 py-1 rounded-md flex items-center gap-1.5 transition whitespace-nowrap ${
                viewMode === 'preview'
                  ? 'bg-white text-slate-900 font-semibold shadow-2xs'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              <Eye className="w-3.5 h-3.5" />
              <span>Audit</span>
            </button>

            <button
              type="button"
              onClick={() => {
                setViewMode('edit');
                setOverlayActiveIssue(null);
              }}
              className={`px-2.5 py-1 rounded-md flex items-center gap-1.5 transition whitespace-nowrap ${
                viewMode === 'edit'
                  ? 'bg-white text-slate-900 font-semibold shadow-2xs'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              <Edit3 className="w-3.5 h-3.5" />
              <span>Source</span>
            </button>
          </div>

          {onOpenExportPreview && (
            <button
              type="button"
              onClick={onOpenExportPreview}
              className="px-2.5 py-1 text-xs font-medium text-slate-700 bg-white hover:bg-slate-50 border border-slate-200 rounded-lg transition hidden xl:inline-flex items-center gap-1 whitespace-nowrap"
              title="Export Preview"
            >
              <Eye className="w-3.5 h-3.5 text-slate-500" />
              <span>Preview</span>
            </button>
          )}

          {/* In Fullscreen Mode: Toggle Slide-Over Issues Drawer */}
          {isFullscreen && fullscreenIssuesDrawer && (
            <button
              type="button"
              onClick={() => setShowFullscreenDrawer((prev) => !prev)}
              className={`px-2.5 py-1 text-xs font-semibold rounded-lg border transition flex items-center gap-1.5 whitespace-nowrap ${
                showFullscreenDrawer
                  ? 'bg-blue-600 text-white border-blue-600'
                  : 'bg-slate-50 text-slate-700 border-slate-300 hover:bg-slate-100'
              }`}
              title="Toggle QA Issues Panel"
            >
              <AlertCircle className="w-3.5 h-3.5" />
              <span>Issues ({issues.length})</span>
            </button>
          )}

          {/* Expand Edit Pane (Collapse / Restore QA Sidebar) */}
          {!isFullscreen && onToggleSidebar && (
            <button
              type="button"
              onClick={onToggleSidebar}
              className={`hidden md:inline-flex items-center gap-1 px-2.5 py-1 text-xs font-medium rounded-lg border transition whitespace-nowrap ${
                isSidebarCollapsed
                  ? 'bg-blue-50 text-blue-700 border-blue-200'
                  : 'bg-white text-slate-700 border-slate-200 hover:bg-slate-50'
              }`}
              title={isSidebarCollapsed ? 'Show QA Panel' : 'Expand Document Pane'}
            >
              {isSidebarCollapsed ? (
                <PanelRightOpen className="w-3.5 h-3.5" />
              ) : (
                <PanelRightClose className="w-3.5 h-3.5" />
              )}
              <span className="hidden lg:inline">{isSidebarCollapsed ? 'Show QA' : 'Expand'}</span>
            </button>
          )}

          {/* Full Screen Edit Mode */}
          {onToggleFullscreen && (
            <button
              type="button"
              onClick={onToggleFullscreen}
              className={`inline-flex items-center gap-1 px-2.5 py-1 text-xs font-semibold rounded-lg border transition whitespace-nowrap ${
                isFullscreen
                  ? 'bg-slate-900 text-white border-slate-900'
                  : 'bg-white text-slate-700 border-slate-200 hover:bg-slate-50'
              }`}
              title={isFullscreen ? 'Exit Full Screen (Esc)' : 'Full Screen Edit Mode'}
            >
              {isFullscreen ? (
                <Minimize2 className="w-3.5 h-3.5" />
              ) : (
                <Maximize2 className="w-3.5 h-3.5" />
              )}
              <span>{isFullscreen ? 'Exit Full Screen' : 'Full Screen'}</span>
            </button>
          )}
        </div>
      </div>

      {/* Find & Replace Bar */}
      {showFindReplace && (
        <div className="px-4 py-2 border-b border-slate-200 bg-slate-50 flex flex-wrap items-center gap-2 text-xs">
          <div className="flex items-center gap-1.5 bg-white border border-slate-300 rounded-md px-2 py-1">
            <Search className="w-3.5 h-3.5 text-slate-400" />
            <input
              type="text"
              placeholder="Find text..."
              value={findQuery}
              onChange={(e) => setFindQuery(e.target.value)}
              className="outline-hidden text-slate-800 w-32 sm:w-44"
              autoFocus
            />
            {findQuery && (
              <span className="text-[10px] text-slate-400 font-mono tabular-nums">{matchCount}</span>
            )}
          </div>

          <div className="flex items-center gap-1.5 bg-white border border-slate-300 rounded-md px-2 py-1">
            <Replace className="w-3.5 h-3.5 text-slate-400" />
            <input
              type="text"
              placeholder="Replace with..."
              value={replaceQuery}
              onChange={(e) => setReplaceQuery(e.target.value)}
              className="outline-hidden text-slate-800 w-32 sm:w-44"
            />
          </div>

          <button
            type="button"
            onClick={handleReplaceAll}
            disabled={!findQuery || matchCount === 0}
            className="px-3 py-1 bg-blue-600 hover:bg-blue-700 text-white rounded-md font-medium transition disabled:opacity-50"
          >
            Replace All
          </button>

          <button
            type="button"
            onClick={() => setShowFindReplace(false)}
            className="p-1 text-slate-400 hover:text-slate-600 ml-auto"
          >
            <X className="w-4 h-4" />
          </button>
        </div>
      )}

      {formatNotice && (
        <div className="px-4 py-1.5 bg-emerald-50 border-b border-emerald-200 text-xs text-emerald-800 flex items-center gap-2">
          <Check className="w-3.5 h-3.5 text-emerald-600" />
          <span>{formatNotice}</span>
        </div>
      )}

      {/* Main Content Canvas (+ optional fullscreen slide-over drawer) */}
      <div className="flex-1 relative flex overflow-hidden min-h-0">
        <div className="flex-1 relative flex overflow-hidden min-w-0">
          {viewMode === 'page' ? (
            <DocumentPageView
              content={content}
              onChange={onChange}
              issues={issues}
              stats={stats}
              selectedIssueId={selectedIssueId}
              jumpRequestToken={jumpRequestToken}
              onSelectIssue={onSelectIssue}
              headerText={headerText}
              footerText={footerText}
              docxBuffer={docxBuffer}
              onDocxBufferChange={onDocxBufferChange}
              onSnapshotUpdate={onSnapshotUpdate}
              inPlacePatchSignal={inPlacePatchSignal}
              onTriggerInPlacePatch={onTriggerInPlacePatch}
              images={images}
              onOpenHeaderFooterModal={onOpenHeaderFooterModal}
              onApplyFix={onApplyFix}
              onApplyManualFix={onApplyManualFix}
              onIgnoreIssue={onIgnoreIssue}
              onAddCustomDictionaryTerm={onAddCustomDictionaryTerm}
              onJumpToEditor={jumpToIssueInEditor}
              filename={filename}
              strictFormatting={strictFormatting}
              onToggleStrictFormatting={onToggleStrictFormatting}
              onOcrCheckPhoto={onOcrCheckPhoto}
              isOcrScanning={isOcrScanning}
            />
          ) : viewMode === 'split' ? (
            <div className="flex-1 flex flex-col md:flex-row overflow-hidden divide-y md:divide-y-0 md:divide-x divide-slate-200">
              {/* Left Column: Text Editor */}
              <div className="w-full md:w-[42%] h-1/2 md:h-full flex flex-col bg-white overflow-hidden min-w-0">
                <div className="flex-1 relative flex overflow-hidden">
                  <div
                    ref={lineNumbersRef}
                    className="w-10 bg-slate-50 border-r border-slate-200/80 py-3 select-none overflow-hidden text-right pr-2 font-mono text-xs text-slate-400 tabular-nums"
                  >
                    {lineNumbers.map((num) => (
                      <div key={num} className="leading-6">
                        {num}
                      </div>
                    ))}
                  </div>
                  <textarea
                    ref={textareaRef}
                    value={content}
                    onChange={(e) => onChange(e.target.value)}
                    onScroll={handleScroll}
                    placeholder="Edit document source..."
                    className="w-full h-full p-3 outline-hidden resize-none font-sans text-slate-800 text-[14px] leading-6 bg-white overflow-y-auto selection:bg-blue-100"
                    spellCheck={false}
                  />
                </div>
              </div>

              {/* Right Column: Live Word Page View */}
              <div className="w-full md:w-[58%] h-1/2 md:h-full flex flex-col overflow-hidden bg-[#ecebe9] min-w-0">
                <DocumentPageView
                  content={content}
                  onChange={onChange}
                  issues={issues}
                  stats={stats}
                  selectedIssueId={selectedIssueId}
                  jumpRequestToken={jumpRequestToken}
                  onSelectIssue={onSelectIssue}
                  headerText={headerText}
                  footerText={footerText}
                  docxBuffer={docxBuffer}
                  onDocxBufferChange={onDocxBufferChange}
                  onSnapshotUpdate={onSnapshotUpdate}
                  inPlacePatchSignal={inPlacePatchSignal}
                  onTriggerInPlacePatch={onTriggerInPlacePatch}
                  images={images}
                  onOpenHeaderFooterModal={onOpenHeaderFooterModal}
                  onApplyFix={onApplyFix}
                  onApplyManualFix={onApplyManualFix}
                  onIgnoreIssue={onIgnoreIssue}
                  onAddCustomDictionaryTerm={onAddCustomDictionaryTerm}
                  onJumpToEditor={jumpToIssueInEditor}
                  filename={filename}
                  strictFormatting={strictFormatting}
                  onToggleStrictFormatting={onToggleStrictFormatting}
                  onOcrCheckPhoto={onOcrCheckPhoto}
                  isOcrScanning={isOcrScanning}
                />
              </div>
            </div>
          ) : viewMode === 'edit' ? (
            <>
              <div
                ref={lineNumbersRef}
                className="hidden sm:block w-12 bg-slate-50 border-r border-slate-200/80 py-4 select-none overflow-hidden text-right pr-3 font-mono text-xs text-slate-400 tabular-nums"
              >
                {lineNumbers.map((num) => (
                  <div key={num} className="leading-6">
                    {num}
                  </div>
                ))}
              </div>
              <textarea
                ref={textareaRef}
                id="document-editor-textarea"
                value={content}
                onChange={(e) => onChange(e.target.value)}
                onScroll={handleScroll}
                placeholder="Paste, write, or upload your document here..."
                className="w-full flex-1 p-4 sm:p-6 outline-hidden resize-none font-sans text-slate-800 text-[15px] leading-6 bg-white overflow-y-auto selection:bg-blue-100"
                spellCheck={false}
              />
            </>
          ) : docxBuffer ? (
            <div
              className="flex-1 flex flex-col overflow-hidden bg-[#ecebe9] relative"
              onClick={() => {
                if (overlayActiveIssue) {
                  setOverlayActiveIssue(null);
                  setOverlayTargetRect(null);
                  onSelectIssue(null);
                }
              }}
            >
              <WordDocumentViewer
                docxBuffer={docxBuffer}
                onDocxBufferChange={onDocxBufferChange}
                onSnapshotUpdate={onSnapshotUpdate}
                inPlacePatchSignal={inPlacePatchSignal}
                issues={issues}
                selectedIssueId={selectedIssueId}
                jumpRequestToken={jumpRequestToken}
                onSelectIssue={(issue, rect) => {
                  onSelectIssue(issue.id);
                  setOverlayActiveIssue(issue);
                  setOverlayTargetRect(rect);
                }}
                onJumpRectResolved={(issue, rect) => {
                  setOverlayActiveIssue(issue);
                  setOverlayTargetRect(rect);
                }}
                zoomLevel={100}
                onContentChange={onChange}
                onOpenHeaderFooterModal={onOpenHeaderFooterModal}
                headerText={headerText}
                footerText={footerText}
                isEditable={false}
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
            <div className="flex-1 flex flex-col overflow-hidden bg-white relative">
              {auditPhoto && (
                <InlinePhotoFormatBar
                  imageLabel={`Photo ${auditPhoto.imageIndex + 1}`}
                  widthPx={auditPhoto.widthPx}
                  heightPx={auditPhoto.heightPx}
                  altText={auditPhoto.alt}
                  lockAspect={auditLockAspect}
                  onToggleLockAspect={() => setAuditLockAspect((p) => !p)}
                  onNumericResize={(w, h) => {
                    if (auditPhoto.imgEl) {
                      auditPhoto.imgEl.style.width = `${w}px`;
                      auditPhoto.imgEl.style.height = `${h}px`;
                      auditPhoto.imgEl.style.maxHeight = 'none';
                    }
                    setAuditPhotoSizes((p) => ({ ...p, [auditPhoto.src]: { width: w, height: h } }));
                    setAuditPhoto((p) => (p ? { ...p, widthPx: w, heightPx: h } : null));
                  }}
                  onAltChange={(nextAlt) => {
                    const escapedOld = auditPhoto.src.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
                    const updatedContent = content.replace(
                      new RegExp(`!\\[[^\\]]*\\]\\(${escapedOld}\\)`, 'g'),
                      `![${nextAlt}](${auditPhoto.src})`
                    );
                    setAuditPhoto((p) => (p ? { ...p, alt: nextAlt } : null));
                    if (updatedContent !== content) onChange(updatedContent);
                  }}
                  toolMode={auditPhotoToolMode}
                  onChangeToolMode={(mode) => {
                    setAuditPhotoToolMode(mode);
                    if (mode === 'crop') setAuditCropNorm({ x: 0.08, y: 0.08, w: 0.84, h: 0.84 });
                    else if (mode === 'resize') setAuditAnnotations([]);
                  }}
                  cropAspect={auditCropAspect}
                  onChangeCropAspect={setAuditCropAspect}
                  hasPendingCropOrAnnotations={auditPhotoToolMode === 'crop' || auditAnnotations.length > 0}
                  onApplyPendingOverlay={async () => {
                    const out = await renderTransformedPhotoToDataUrl({
                      src: auditPhoto.src,
                      cropNorm: auditPhotoToolMode === 'crop' ? auditCropNorm : null,
                      annotations: auditAnnotations,
                    });
                    setAuditAnnotations([]);
                    setAuditPhotoToolMode('resize');
                    const escapedOld = auditPhoto.src.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
                    const updatedContent = content.replace(
                      new RegExp(`!\\[[^\\]]*\\]\\(${escapedOld}\\)`, 'g'),
                      `![${auditPhoto.alt}](${out.dataUrl})`
                    );
                    setAuditPhoto((p) => (p ? { ...p, src: out.dataUrl } : null));
                    if (updatedContent !== content) onChange(updatedContent);
                  }}
                  onCancelPendingOverlay={() => {
                    setAuditAnnotations([]);
                    setAuditPhotoToolMode('resize');
                  }}
                  onRotate={async (deg) => {
                    const out = await renderTransformedPhotoToDataUrl({ src: auditPhoto.src, rotationDeg: deg });
                    const escapedOld = auditPhoto.src.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
                    const updatedContent = content.replace(
                      new RegExp(`!\\[[^\\]]*\\]\\(${escapedOld}\\)`, 'g'),
                      `![${auditPhoto.alt}](${out.dataUrl})`
                    );
                    setAuditPhoto((p) => (p ? { ...p, src: out.dataUrl } : null));
                    if (updatedContent !== content) onChange(updatedContent);
                  }}
                  onFlip={async (axis) => {
                    const out = await renderTransformedPhotoToDataUrl({
                      src: auditPhoto.src,
                      flipH: axis === 'h',
                      flipV: axis === 'v',
                    });
                    const escapedOld = auditPhoto.src.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
                    const updatedContent = content.replace(
                      new RegExp(`!\\[[^\\]]*\\]\\(${escapedOld}\\)`, 'g'),
                      `![${auditPhoto.alt}](${out.dataUrl})`
                    );
                    setAuditPhoto((p) => (p ? { ...p, src: out.dataUrl } : null));
                    if (updatedContent !== content) onChange(updatedContent);
                  }}
                  adjustments={auditAdjustments}
                  onPreviewAdjustments={(next) => {
                    setAuditAdjustments(next);
                    if (auditPhoto.imgEl) {
                      auditPhoto.imgEl.style.filter = `brightness(${next.brightness}%) contrast(${next.contrast}%) saturate(${next.saturation}%) ${next.grayscale ? 'grayscale(100%)' : ''}`;
                    }
                  }}
                  onCommitAdjustments={async (next) => {
                    setAuditAdjustments(DEFAULT_PHOTO_ADJUSTMENTS);
                    if (auditPhoto.imgEl) auditPhoto.imgEl.style.filter = 'none';
                    const out = await renderTransformedPhotoToDataUrl({ src: auditPhoto.src, adjustments: next });
                    const escapedOld = auditPhoto.src.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
                    const updatedContent = content.replace(
                      new RegExp(`!\\[[^\\]]*\\]\\(${escapedOld}\\)`, 'g'),
                      `![${auditPhoto.alt}](${out.dataUrl})`
                    );
                    setAuditPhoto((p) => (p ? { ...p, src: out.dataUrl } : null));
                    if (updatedContent !== content) onChange(updatedContent);
                  }}
                  onResetAdjustments={() => {
                    setAuditAdjustments(DEFAULT_PHOTO_ADJUSTMENTS);
                    if (auditPhoto.imgEl) auditPhoto.imgEl.style.filter = 'none';
                  }}
                  onReplaceFile={(file) => {
                    const reader = new FileReader();
                    reader.onload = () => {
                      if (typeof reader.result === 'string') {
                        const nextUrl = reader.result;
                        const escapedOld = auditPhoto.src.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
                        const updatedContent = content.replace(
                          new RegExp(`!\\[[^\\]]*\\]\\(${escapedOld}\\)`, 'g'),
                          `![${auditPhoto.alt}](${nextUrl})`
                        );
                        setAuditPhoto((p) => (p ? { ...p, src: nextUrl } : null));
                        if (updatedContent !== content) onChange(updatedContent);
                      }
                    };
                    reader.readAsDataURL(file);
                  }}
                  onDownloadPhoto={() => {
                    const a = document.createElement('a');
                    a.href = auditPhoto.src;
                    a.download = `${(auditPhoto.alt || 'photo').replace(/[^a-z0-9_-]+/gi, '_')}.png`;
                    a.click();
                  }}
                  onOcrCheckPhoto={
                    onOcrCheckPhoto
                      ? () =>
                          onOcrCheckPhoto({
                            imageIndex: auditPhoto.imageIndex,
                            src: auditPhoto.src,
                            alt: auditPhoto.alt,
                          })
                      : undefined
                  }
                  isOcrScanning={isOcrScanning}
                  onClose={() => {
                    if (auditPhoto.imgEl) auditPhoto.imgEl.style.filter = 'none';
                    setAuditPhoto(null);
                    setAuditPhotoOverlayRect(null);
                    setAuditAnnotations([]);
                    setAuditPhotoToolMode('resize');
                  }}
                />
              )}
              <div
                ref={previewContainerRef}
                className="flex-1 p-6 overflow-y-auto bg-white text-slate-800 text-[15px] leading-relaxed relative"
                onClick={() => {
                  if (overlayActiveIssue) {
                    setOverlayActiveIssue(null);
                    setOverlayTargetRect(null);
                    onSelectIssue(null);
                  }
                  if (auditPhoto) {
                    setAuditPhoto(null);
                    setAuditPhotoOverlayRect(null);
                  }
                }}
              >
                <div ref={auditStageRef} className="max-w-4xl mx-auto relative">
                  <RenderHighlightedText
                    text={content}
                    issues={issues}
                    selectedIssueId={selectedIssueId}
                    onSelectIssue={(issue, rect) => {
                      overlayClickRef.current = issue.id;
                      onSelectIssue(issue.id);
                      setOverlayActiveIssue(issue);
                      setOverlayTargetRect(rect);
                    }}
                    onPhotoClick={handleSelectAuditPhoto}
                    photoSizes={auditPhotoSizes}
                  />
                  {auditPhoto && auditPhotoOverlayRect && (
                    <InlinePhotoOverlayBox
                      rect={auditPhotoOverlayRect}
                      zoomScale={1}
                      lockAspect={auditLockAspect}
                      toolMode={auditPhotoToolMode}
                      cropAspect={auditCropAspect}
                      cropNorm={auditCropNorm}
                      onCropNormChange={setAuditCropNorm}
                      annotations={auditAnnotations}
                      onAddAnnotation={(ann) => setAuditAnnotations((p) => [...p, ann])}
                      onLiveResize={(nextW, nextH) => {
                        if (auditPhoto.imgEl && auditStageRef.current) {
                          auditPhoto.imgEl.style.width = `${nextW}px`;
                          auditPhoto.imgEl.style.height = `${nextH}px`;
                          auditPhoto.imgEl.style.maxHeight = 'none';
                          const imgR = auditPhoto.imgEl.getBoundingClientRect();
                          const stR = auditStageRef.current.getBoundingClientRect();
                          setAuditPhotoOverlayRect({
                            left: imgR.left - stR.left,
                            top: imgR.top - stR.top,
                            width: imgR.width,
                            height: imgR.height,
                          });
                        }
                        setAuditPhoto((p) => (p ? { ...p, widthPx: nextW, heightPx: nextH } : null));
                      }}
                      onCommitResize={(finalW, finalH) => {
                        setAuditPhotoSizes((p) => ({ ...p, [auditPhoto.src]: { width: finalW, height: finalH } }));
                        setAuditPhoto((p) => (p ? { ...p, widthPx: finalW, heightPx: finalH } : null));
                      }}
                    />
                  )}
                </div>
              </div>
            </div>
          )}
        </div>

        {/* Fullscreen Slide-Over QA Drawer */}
        {isFullscreen && showFullscreenDrawer && fullscreenIssuesDrawer && (
          <div className="w-[360px] max-w-[90vw] border-l border-slate-200 bg-white h-full overflow-hidden shrink-0 flex flex-col shadow-xl">
            {fullscreenIssuesDrawer}
          </div>
        )}
      </div>

      {/* Floating Fix Box in Audit Overlay Mode */}
      {viewMode === 'preview' && overlayActiveIssue && (
        <FloatingFixBox
          issue={overlayActiveIssue}
          targetRect={overlayTargetRect}
          onApplyFix={(issue) => {
            if (onApplyFix) {
              onApplyFix(issue);
            } else if (issue.startOffset >= 0 && issue.endOffset <= content.length) {
              const updated = content.slice(0, issue.startOffset) + issue.suggestedText + content.slice(issue.endOffset);
              onChange(updated);
            }
            setOverlayActiveIssue(null);
            setOverlayTargetRect(null);
            onSelectIssue(null);
          }}
          onApplyManualFix={(issue, replacement) => {
            if (onApplyManualFix) {
              onApplyManualFix(issue, replacement);
            } else if (issue.startOffset >= 0 && issue.endOffset <= content.length) {
              const updated = content.slice(0, issue.startOffset) + replacement + content.slice(issue.endOffset);
              onChange(updated);
            }
            setOverlayActiveIssue(null);
            setOverlayTargetRect(null);
            onSelectIssue(null);
          }}
          onIgnoreIssue={(id) => {
            if (onIgnoreIssue) onIgnoreIssue(id);
            setOverlayActiveIssue(null);
            setOverlayTargetRect(null);
            onSelectIssue(null);
          }}
          onAddCustomDictionaryTerm={onAddCustomDictionaryTerm}
          onClose={() => {
            setOverlayActiveIssue(null);
            setOverlayTargetRect(null);
            onSelectIssue(null);
          }}
          onJumpToEditor={() => jumpToIssueInEditor(overlayActiveIssue)}
        />
      )}



      {/* Slim Bottom Stats Strip */}
      <div className="px-3 py-1.5 border-t border-slate-200 bg-slate-50 text-xs text-slate-500 flex flex-wrap items-center justify-between gap-3 select-none shrink-0">
        <div className="flex items-center gap-3 tabular-nums">
          <span>
            <strong className="text-slate-700">{stats.wordCount.toLocaleString()}</strong> words
          </span>
          <span className="flex items-center gap-1">
            <Clock className="w-3.5 h-3.5 text-slate-400" />
            <span>{stats.readingTimeMinutes} min</span>
          </span>
          {isQaScanning && <span className="text-blue-700 font-medium">Checking...</span>}
        </div>

        <div className="flex items-center gap-3 tabular-nums text-[11px]">
          <span className="text-rose-700 font-medium">{issues.filter((i) => i.severity === 'critical').length} Critical</span>
          <span className="text-amber-700 font-medium">{issues.filter((i) => i.severity === 'warning').length} Warnings</span>
          <span className="text-blue-700 font-medium">{issues.filter((i) => i.severity === 'suggestion').length} Suggestions</span>
        </div>
      </div>
    </div>
  );
};

function RenderHighlightedText({
  text,
  issues,
  selectedIssueId,
  onSelectIssue,
  onPhotoClick,
  photoSizes = {},
}: {
  text: string;
  issues: QAIssue[];
  selectedIssueId: string | null;
  onSelectIssue: (issue: QAIssue, rect: TargetRectBox) => void;
  onPhotoClick: (photo: { src: string; alt: string; caption?: string; imgEl?: HTMLImageElement | null }) => void;
  photoSizes?: Record<string, { width: number; height: number }>;
}) {
  const lines = text.split('\n');
  const renderedLines: React.ReactNode[] = [];
  let charOffset = 0;

  for (let idx = 0; idx < lines.length; idx++) {
    const rawLine = lines[idx];
    const trimmed = rawLine.trim();
    const lineStart = charOffset;
    const lineEnd = charOffset + rawLine.length;

    const imgMatch = trimmed.match(/^!\[(.*?)\]\((.*?)\)$/);
    if (imgMatch) {
      const alt = imgMatch[1] || 'Document Image';
      const src = imgMatch[2];
      const overrideSize = photoSizes[src];
      renderedLines.push(
        <div
          key={`preview-img-${idx}`}
          className="group relative my-4 p-3 bg-slate-50 border border-slate-200 rounded-lg text-center cursor-pointer hover:border-blue-400 transition"
          onClick={(e) => {
            e.stopPropagation();
            const imgNode = e.currentTarget.querySelector('img');
            onPhotoClick({ src, alt, imgEl: imgNode });
          }}
          title="Click to resize, crop, rotate, adjust, redact, or OCR-check inside pane"
        >
          <span className="opacity-0 group-hover:opacity-100 transition-opacity absolute top-4 right-4 px-2 py-1 bg-slate-900/90 text-white text-[11px] font-medium rounded shadow flex items-center gap-1">
            <ImageIcon className="w-3 h-3" />
            <span>Edit Photo</span>
          </span>
          <img
            src={src}
            alt={alt}
            style={overrideSize ? { width: `${overrideSize.width}px`, height: `${overrideSize.height}px`, maxHeight: 'none' } : undefined}
            className={`${overrideSize ? '' : 'max-h-60 max-w-full'} rounded mx-auto`}
            loading="lazy"
          />
          <div className="mt-2 text-xs text-slate-500 flex items-center justify-center gap-1.5">
            <ImageIcon className="w-3.5 h-3.5 text-blue-600" />
            <span>{alt}</span>
          </div>
        </div>
      );
      charOffset += rawLine.length + 1;
      continue;
    }

    const lineIssues = issues.filter(
      (i) => i.startOffset < lineEnd && i.endOffset > lineStart && i.startOffset < i.endOffset
    );

    if (lineIssues.length === 0) {
      renderedLines.push(
        <div key={`line-${idx}`} className="min-h-[1.5rem]">
          {rawLine}
        </div>
      );
    } else {
      const segments: React.ReactNode[] = [];
      let lastRel = 0;
      const sorted = [...lineIssues].sort((a, b) => a.startOffset - b.startOffset);

      for (const issue of sorted) {
        const relStart = Math.max(0, issue.startOffset - lineStart);
        const relEnd = Math.min(rawLine.length, issue.endOffset - lineStart);
        if (relStart < lastRel) continue;
        if (relStart > lastRel) {
          segments.push(<span key={`plain-${lastRel}`}>{rawLine.slice(lastRel, relStart)}</span>);
        }

        const isSelected = issue.id === selectedIssueId;
        let badgeColor = 'bg-rose-100 text-rose-900 border-rose-300 hover:bg-rose-200';
        if (issue.severity === 'warning') {
          badgeColor = 'bg-amber-100 text-amber-900 border-amber-300 hover:bg-amber-200';
        } else if (issue.severity === 'suggestion') {
          badgeColor = 'bg-blue-100 text-blue-900 border-blue-300 hover:bg-blue-200';
        }

        segments.push(
          <mark
            key={`issue-${issue.id}`}
            id={`issue-highlight-${issue.id}`}
            onClick={(e) => {
              e.stopPropagation();
              const rect = e.currentTarget.getBoundingClientRect();
              onSelectIssue(issue, {
                top: rect.top,
                bottom: rect.bottom,
                left: rect.left,
                right: rect.right,
                width: rect.width,
                height: rect.height,
              });
            }}
            className={`px-1 py-0.5 mx-0.5 rounded cursor-pointer border border-dashed transition inline-block ${badgeColor} ${
              isSelected ? 'ring-2 ring-blue-600 font-medium' : ''
            }`}
            title={`${issue.title}: ${issue.description}`}
          >
            {rawLine.slice(relStart, relEnd)}
          </mark>
        );
        lastRel = relEnd;
      }

      if (lastRel < rawLine.length) {
        segments.push(<span key="plain-end">{rawLine.slice(lastRel)}</span>);
      }

      renderedLines.push(
        <div key={`line-${idx}`} className="min-h-[1.5rem]">
          {segments}
        </div>
      );
    }

    charOffset += rawLine.length + 1;
  }

  return <div className="font-sans space-y-0.5">{renderedLines}</div>;
}

function escapeRegExp(str: string): string {
  return str.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}
