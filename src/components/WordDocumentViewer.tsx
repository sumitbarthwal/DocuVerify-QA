import React, { useEffect, useRef, useState, useCallback } from 'react';
import { QAIssue } from '../types';
import {
  renderDocxInContainer,
  repairDocxRenderedImages,
  syncParagraphEditsInDocx,
  findDocxMediaByImageSrc,
  replaceDocxMediaImage,
  resizeDocxMediaImage,
} from '../services/docxEngineService';
import {
  InlinePhotoFormatBar,
  InlinePhotoOverlayBox,
  InlinePhotoToolMode,
  CropAspectPreset,
  PhotoAdjustmentState,
  PhotoAnnotation,
  PhotoRectBox,
  SavedPhotoPayload,
  DEFAULT_PHOTO_ADJUSTMENTS,
  renderTransformedPhotoToDataUrl,
} from './InlinePhotoEditor';
import {
  FileText,
  Loader2,
  Edit3,
  Check,
  Lock,
  Unlock,
  Bold,
  Italic,
  Underline,
  Strikethrough,
  AlignLeft,
  AlignCenter,
  AlignRight,
  List,
  ListOrdered,
} from 'lucide-react';

export interface DocxInPlacePatchSignal {
  token: number;
  replacements: Array<{ oldText: string; newText: string }>;
  resultBuffer?: ArrayBuffer | null;
}

export interface TargetRectBox {
  top: number;
  bottom: number;
  left: number;
  right: number;
  width: number;
  height: number;
}

interface WordDocumentViewerProps {
  docxBuffer: ArrayBuffer | null;
  onDocxBufferChange?: (buffer: ArrayBuffer) => void;
  onSnapshotUpdate?: (updatedContent: string, updatedBuffer: ArrayBuffer | null) => void;
  inPlacePatchSignal?: DocxInPlacePatchSignal | null;
  issues: QAIssue[];
  selectedIssueId: string | null;
  jumpRequestToken?: number;
  onSelectIssue: (issue: QAIssue, rect: TargetRectBox) => void;
  onJumpRectResolved?: (issue: QAIssue, rect: TargetRectBox) => void;
  zoomLevel: number;
  onPageChange?: (current: number, total: number) => void;
  onNaturalWidthDetected?: (widthPx: number) => void;
  onContentChange?: (updatedContent: string) => void;
  onOpenHeaderFooterModal?: () => void;
  onApplyFix?: (issue: QAIssue) => void;
  headerText?: string;
  footerText?: string;
  isEditable?: boolean;
  strictFormatting?: boolean;
  onToggleStrictFormatting?: () => void;
  onPhotoEdited?: (
    oldSrc: string,
    saved: SavedPhotoPayload,
    updatedBuffer: ArrayBuffer,
    imageIndex: number
  ) => void;
  onOcrCheckPhoto?: (imageInfo: {
    imageIndex: number;
    src: string;
    alt: string;
  }) => void;
  isOcrScanning?: boolean;
}

/**
 * Normalizes invisible spacing & smart typography 1:1 (preserving exact string length)
 * so character indices map identically back to DOM Text nodes.
 */
function normalizeComparable1To1(str: string): string {
  return str
    .replace(/\u00A0/g, ' ')
    .replace(/[\u2018\u2019]/g, "'")
    .replace(/[\u201C\u201D]/g, '"')
    .replace(/[\u2013\u2014]/g, '-');
}

/**
 * Collapses whitespace while recording each compacted character's original index in `source`.
 */
function buildWhitespaceCompactMap(source: string): { compact: string; indexMap: number[] } {
  let compact = '';
  const indexMap: number[] = [];
  let prevSpace = false;
  for (let i = 0; i < source.length; i++) {
    const ch = source[i];
    if (/\s/.test(ch)) {
      if (!prevSpace && compact.length > 0) {
        compact += ' ';
        indexMap.push(i);
        prevSpace = true;
      }
    } else {
      compact += ch;
      indexMap.push(i);
      prevSpace = false;
    }
  }
  return { compact, indexMap };
}

/**
 * Finds `[start, end)` range of `needle` inside `haystack` (case-insensitive),
 * supporting both 1:1 normalized matches and whitespace-collapsed matches across runs.
 */
function findRangeInNormalizedText(haystack: string, needle: string): { start: number; end: number } | null {
  const cleanNeedle = needle.trim();
  if (cleanNeedle.length < 2) return null;

  const normHay = normalizeComparable1To1(haystack).toLowerCase();
  const normNeedle = normalizeComparable1To1(cleanNeedle).toLowerCase();

  const exactIdx = normHay.indexOf(normNeedle);
  if (exactIdx !== -1) {
    return { start: exactIdx, end: exactIdx + normNeedle.length };
  }

  const compactNeedle = normNeedle.replace(/\s+/g, ' ').trim();
  if (compactNeedle.length < 2) return null;

  const { compact, indexMap } = buildWhitespaceCompactMap(normHay);
  const compactIdx = compact.indexOf(compactNeedle);
  if (compactIdx !== -1) {
    const start = indexMap[compactIdx];
    const end = indexMap[compactIdx + compactNeedle.length - 1] + 1;
    return { start, end };
  }

  return null;
}

/**
 * Wraps a phrase inside a block element across multiple adjacent Text nodes (`<span>` runs)
 * WITHOUT altering parent run typography, inline fonts, weights, colors, or margins.
 */
function wrapPhraseAcrossTextNodes(
  blockEl: Element,
  issue: QAIssue,
  isSelected: boolean
): HTMLElement | null {
  const walker = document.createTreeWalker(blockEl, NodeFilter.SHOW_TEXT, {
    acceptNode: (node) => {
      if (node.parentElement?.closest('header, footer, .docx-comment, mark.word-qa-mark')) {
        return NodeFilter.FILTER_REJECT;
      }
      if (!node.nodeValue || node.nodeValue.length === 0) {
        return NodeFilter.FILTER_REJECT;
      }
      return NodeFilter.FILTER_ACCEPT;
    },
  });

  const textSegments: Array<{ node: Text; start: number; end: number }> = [];
  let joinedText = '';
  let curr = walker.nextNode();
  while (curr) {
    const tNode = curr as Text;
    const val = tNode.nodeValue || '';
    textSegments.push({
      node: tNode,
      start: joinedText.length,
      end: joinedText.length + val.length,
    });
    joinedText += val;
    curr = walker.nextNode();
  }

  if (textSegments.length === 0) return null;

  const range = findRangeInNormalizedText(joinedText, issue.originalText);
  if (!range) return null;

  let firstMarkEl: HTMLElement | null = null;

  // Replace intersecting Text nodes from right to left so DOM order stays deterministic
  for (let i = textSegments.length - 1; i >= 0; i--) {
    const seg = textSegments[i];
    if (seg.end <= range.start || seg.start >= range.end) continue;

    const parent = seg.node.parentNode;
    if (!parent) continue;

    const nodeText = seg.node.nodeValue || '';
    const sliceStart = Math.max(0, range.start - seg.start);
    const sliceEnd = Math.min(nodeText.length, range.end - seg.start);
    if (sliceEnd <= sliceStart) continue;

    const beforeText = nodeText.slice(0, sliceStart);
    const matchedText = nodeText.slice(sliceStart, sliceEnd);
    const afterText = nodeText.slice(sliceEnd);

    const mark = document.createElement('mark');
    mark.className = `word-qa-mark word-qa-${issue.severity.toLowerCase()}${
      isSelected ? ' is-selected' : ''
    }`;
    mark.setAttribute('data-issue-id', issue.id);
    mark.textContent = matchedText;

    const fragment = document.createDocumentFragment();
    if (beforeText) fragment.appendChild(document.createTextNode(beforeText));
    fragment.appendChild(mark);
    if (afterText) fragment.appendChild(document.createTextNode(afterText));

    parent.replaceChild(fragment, seg.node);
    firstMarkEl = mark;
  }

  if (firstMarkEl) {
    firstMarkEl.id = `page-issue-tag-${issue.id}`;
  }

  return firstMarkEl;
}

export function WordDocumentViewer({
  docxBuffer,
  onDocxBufferChange,
  onSnapshotUpdate,
  inPlacePatchSignal,
  issues,
  selectedIssueId,
  jumpRequestToken = 0,
  onSelectIssue,
  onJumpRectResolved,
  zoomLevel,
  onPageChange,
  onNaturalWidthDetected,
  onContentChange,
  onOpenHeaderFooterModal,
  isEditable = true,
  strictFormatting = true,
  onToggleStrictFormatting,
  onPhotoEdited,
  onOcrCheckPhoto,
  isOcrScanning = false,
}: WordDocumentViewerProps) {
  const rootWrapperRef = useRef<HTMLDivElement>(null);
  const containerRef = useRef<HTMLDivElement>(null);
  const scaledStageRef = useRef<HTMLDivElement>(null);
  const scrollWrapperRef = useRef<HTMLDivElement>(null);
  const [isRendering, setIsRendering] = useState<boolean>(false);
  const [renderError, setRenderError] = useState<string | null>(null);
  const [pageCount, setPageCount] = useState<number>(1);
  const [currentPage, setCurrentPage] = useState<number>(1);
  const [naturalPageWidth, setNaturalPageWidth] = useState<number>(816);
  const [naturalStageHeight, setNaturalStageHeight] = useState<number>(0);
  const [saveStatus, setSaveStatus] = useState<'idle' | 'saving' | 'saved'>('idle');

  // In-pane photo selection & editing state (no popup modal)
  const [selectedPhoto, setSelectedPhoto] = useState<{
    imgEl: HTMLImageElement;
    src: string;
    alt: string;
    imageIndex: number;
    mediaPath?: string;
    preferredMime: 'image/jpeg' | 'image/png';
    widthPx: number;
    heightPx: number;
    history: Array<{ src: string; widthPx: number; heightPx: number; alt: string }>;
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

  const syncTimeoutRef = useRef<ReturnType<typeof setTimeout> | null>(null);
  const typingCooldownRef = useRef<ReturnType<typeof setTimeout> | null>(null);
  const isUserTypingRef = useRef<boolean>(false);
  const skipRenderBuffersRef = useRef<WeakSet<ArrayBuffer>>(new WeakSet());
  const latestBufferRef = useRef<ArrayBuffer | null>(docxBuffer);
  const highlightRunIdRef = useRef<number>(0);
  const lastProcessedPatchTokenRef = useRef<number>(0);
  const internalMarkClickRef = useRef<string | null>(null);

  latestBufferRef.current = docxBuffer;

  const extractCleanElementText = (el: Element): string => {
    return (el.textContent || '').replace(/\u00A0/g, ' ').trim();
  };

  /**
   * Captures baseline text on rendered paragraphs/cells so manual edits can be diffed
   * and synced back into the underlying .docx XML without flattening styles.
   */
  const snapshotEditableBlocks = (root: HTMLElement) => {
    const blocks = root.querySelectorAll(
      'section.docx article p, section.docx article li, section.docx article td, section.docx article th, section.docx article h1, section.docx article h2, section.docx article h3, section.docx article h4'
    );
    blocks.forEach((blk) => {
      const el = blk as HTMLElement;
      if (!el.dataset.origDocxText) {
        el.dataset.origDocxText = extractCleanElementText(el);
      }
    });
  };

  /**
   * Extracts lightweight audit markdown representation from live Word DOM while preserving lists, tables, and headings.
   */
  const extractAuditTextFromRoot = (root: HTMLElement): string => {
    const articles = root.querySelectorAll('section.docx article, section.docx');
    const textLines: string[] = [];

    const appendNodeLines = (el: HTMLElement) => {
      const tag = el.tagName.toLowerCase();
      if (tag === 'header' || tag === 'footer') return;

      if (tag === 'table') {
        const rows = el.querySelectorAll('tr');
        rows.forEach((tr, rIdx) => {
          const cells = Array.from(tr.querySelectorAll('th, td')).map((c) =>
            (c.textContent || '').trim()
          );
          if (cells.length > 0) {
            textLines.push(`| ${cells.join(' | ')} |`);
            if (rIdx === 0) {
              textLines.push(`| ${cells.map(() => '---').join(' | ')} |`);
            }
          }
        });
        textLines.push('');
        return;
      }

      if (tag === 'ul' || tag === 'ol') {
        const items = el.querySelectorAll(':scope > li');
        items.forEach((li, idx) => {
          const liText = (li.textContent || '').trim();
          if (liText) {
            textLines.push(tag === 'ol' ? `${idx + 1}. ${liText}` : `- ${liText}`);
          }
        });
        textLines.push('');
        return;
      }

      const text = (el.textContent || '').trim();
      if (text) {
        if (tag === 'h1') textLines.push(`# ${text}`);
        else if (tag === 'h2') textLines.push(`## ${text}`);
        else if (tag === 'h3') textLines.push(`### ${text}`);
        else textLines.push(text);
        textLines.push('');
      }
    };

    articles.forEach((art) => {
      art.childNodes.forEach((node) => {
        if (node.nodeType !== Node.ELEMENT_NODE) return;
        appendNodeLines(node as HTMLElement);
      });
    });

    return textLines.join('\n').trim();
  };

  /**
   * Handles user input inside the contenteditable Word pages.
   * Diffs modified paragraphs and patches docxBuffer in-place without triggering a full DOM re-render.
   */
  const handleDocumentInput = useCallback(() => {
    setSaveStatus('saving');
    isUserTypingRef.current = true;

    if (typingCooldownRef.current) {
      clearTimeout(typingCooldownRef.current);
    }
    typingCooldownRef.current = setTimeout(() => {
      isUserTypingRef.current = false;
    }, 900);

    if (syncTimeoutRef.current) {
      clearTimeout(syncTimeoutRef.current);
    }

    syncTimeoutRef.current = setTimeout(async () => {
      const root = containerRef.current;
      if (!root) return;

      const edits: Array<{ oldText: string; newText: string }> = [];
      const trackedBlocks = root.querySelectorAll(
        'section.docx article p, section.docx article li, section.docx article td, section.docx article th, section.docx article h1, section.docx article h2, section.docx article h3, section.docx article h4'
      );
      trackedBlocks.forEach((blk) => {
        const el = blk as HTMLElement;
        const prevText = el.dataset.origDocxText;
        const currText = extractCleanElementText(el);
        if (prevText !== undefined && prevText !== currText && prevText.length > 0) {
          edits.push({ oldText: prevText, newText: currText });
          el.dataset.origDocxText = currText;
        } else if (prevText === undefined) {
          el.dataset.origDocxText = currText;
        }
      });

      let nextBuffer = latestBufferRef.current;
      if (edits.length > 0 && latestBufferRef.current) {
        try {
          const updatedBuffer = await syncParagraphEditsInDocx(latestBufferRef.current, edits);
          if (updatedBuffer !== latestBufferRef.current) {
            skipRenderBuffersRef.current.add(updatedBuffer);
            latestBufferRef.current = updatedBuffer;
            nextBuffer = updatedBuffer;
            if (!onSnapshotUpdate && onDocxBufferChange) {
              onDocxBufferChange(updatedBuffer);
            }
          }
        } catch (err) {
          console.warn('Inline DOCX paragraph sync warning:', err);
        }
      }

      const updatedContent = extractAuditTextFromRoot(root);
      if (updatedContent) {
        if (onSnapshotUpdate) {
          onSnapshotUpdate(updatedContent, nextBuffer);
        } else if (onContentChange) {
          onContentChange(updatedContent);
        }
      }

      setSaveStatus('saved');
      setTimeout(() => setSaveStatus('idle'), 2000);
    }, 550);
  }, [onContentChange, onDocxBufferChange, onSnapshotUpdate]);

  /**
   * Configures contenteditable and delegates header/footer clicks cleanly.
   */
  const setupInteractiveWordDocument = useCallback(() => {
    const root = containerRef.current;
    if (!root) return;

    const sections = root.querySelectorAll('section.docx');
    let maxSectionWidth = 0;

    sections.forEach((section) => {
      const secEl = section as HTMLElement;
      const measuredW = secEl.offsetWidth || parseFloat(secEl.style.width || '0') || 0;
      if (measuredW > maxSectionWidth) {
        maxSectionWidth = measuredW;
      }

      const article = section.querySelector('article') as HTMLElement | null;
      if (article) {
        article.setAttribute('contenteditable', isEditable ? 'true' : 'false');
        article.setAttribute('spellcheck', 'false');
        article.style.outline = 'none';
        article.style.cursor = isEditable ? 'text' : 'default';
        article.removeEventListener('input', handleDocumentInput);
        article.addEventListener('input', handleDocumentInput);
        // Strictly preserve Word styling on paste when Strict Format Lock is enabled
        article.onpaste = (ev: ClipboardEvent) => {
          if (!strictFormatting) return;
          const plain = ev.clipboardData?.getData('text/plain');
          if (plain !== undefined) {
            ev.preventDefault();
            document.execCommand('insertText', false, plain);
          }
        };
      }

      const header = section.querySelector('header') as HTMLElement | null;
      if (header) {
        header.classList.add('word-interactive-hf');
        header.title = 'Click to edit header';
      }

      const footer = section.querySelector('footer') as HTMLElement | null;
      if (footer) {
        footer.classList.add('word-interactive-hf');
        footer.title = 'Click to edit footer';
      }
    });

    if (maxSectionWidth > 200) {
      setNaturalPageWidth(maxSectionWidth);
      if (onNaturalWidthDetected) {
        onNaturalWidthDetected(maxSectionWidth);
      }
    }

    snapshotEditableBlocks(root);
  }, [isEditable, strictFormatting, handleDocumentInput, onNaturalWidthDetected]);

  // Measure scaled stage natural height for exact zoom scroll bounds
  useEffect(() => {
    const el = containerRef.current;
    if (!el || typeof ResizeObserver === 'undefined') return;
    const ro = new ResizeObserver(() => {
      setNaturalStageHeight(el.offsetHeight);
    });
    ro.observe(el);
    setNaturalStageHeight(el.offsetHeight);
    return () => ro.disconnect();
  }, [isRendering, docxBuffer]);

  // Keep inline photo selection box synchronized with live <img> position
  const syncPhotoOverlayBox = useCallback(
    (imgEl: HTMLImageElement | null) => {
      if (!imgEl || !imgEl.isConnected || !scaledStageRef.current) {
        setPhotoOverlayRect(null);
        return;
      }
      const scale = Math.max(0.25, zoomLevel / 100);
      const imgRect = imgEl.getBoundingClientRect();
      const stageRect = scaledStageRef.current.getBoundingClientRect();
      setPhotoOverlayRect({
        left: (imgRect.left - stageRect.left) / scale,
        top: (imgRect.top - stageRect.top) / scale,
        width: Math.max(24, imgRect.width / scale),
        height: Math.max(24, imgRect.height / scale),
      });
    },
    [zoomLevel]
  );

  useEffect(() => {
    if (!selectedPhoto) {
      setPhotoOverlayRect(null);
      return;
    }
    syncPhotoOverlayBox(selectedPhoto.imgEl);
    const onWinResize = () => syncPhotoOverlayBox(selectedPhoto.imgEl);
    window.addEventListener('resize', onWinResize);
    return () => window.removeEventListener('resize', onWinResize);
  }, [selectedPhoto, zoomLevel, syncPhotoOverlayBox]);

  const selectPhotoInPane = useCallback(
    async (imgEl: HTMLImageElement) => {
      const root = containerRef.current;
      if (!root) return;
      const allImgs = Array.from<HTMLImageElement>(root.querySelectorAll<HTMLImageElement>('section.docx img'));
      const imageIndex = Math.max(0, allImgs.indexOf(imgEl));
      const currentSrc = imgEl.getAttribute('src') || imgEl.src;
      const alt = imgEl.getAttribute('alt') || imgEl.getAttribute('title') || `Photo ${imageIndex + 1}`;

      const scale = Math.max(0.25, zoomLevel / 100);
      const rect = imgEl.getBoundingClientRect();
      const widthPx = Math.max(24, Math.round(rect.width / scale) || imgEl.naturalWidth || 320);
      const heightPx = Math.max(24, Math.round(rect.height / scale) || imgEl.naturalHeight || 240);

      let mediaPath: string | undefined;
      let preferredMime: 'image/jpeg' | 'image/png' = 'image/png';
      if (latestBufferRef.current && currentSrc) {
        const match = await findDocxMediaByImageSrc(latestBufferRef.current, currentSrc, imageIndex);
        if (match) {
          mediaPath = match.mediaPath;
          preferredMime = match.mimeType;
        }
      }

      setPhotoToolMode('resize');
      setPhotoAnnotations([]);
      setPhotoAdjustments(DEFAULT_PHOTO_ADJUSTMENTS);
      setCropNorm({ x: 0.08, y: 0.08, w: 0.84, h: 0.84 });
      setSelectedPhoto({
        imgEl,
        src: currentSrc,
        alt,
        imageIndex,
        mediaPath,
        preferredMime,
        widthPx,
        heightPx,
        history: [{ src: currentSrc, widthPx, heightPx, alt }],
      });
      syncPhotoOverlayBox(imgEl);
    },
    [zoomLevel, syncPhotoOverlayBox]
  );

  // Apply live cursor resize to DOM <img> immediately (60fps feedback)
  const applyLivePhotoSizeToDom = useCallback(
    (imgEl: HTMLImageElement, nextW: number, nextH: number) => {
      imgEl.style.width = `${nextW}px`;
      imgEl.style.height = `${nextH}px`;
      imgEl.style.maxWidth = '100%';
      imgEl.style.objectFit = 'contain';
      imgEl.setAttribute('width', String(nextW));
      imgEl.setAttribute('height', String(nextH));
      syncPhotoOverlayBox(imgEl);
    },
    [syncPhotoOverlayBox]
  );

  // Commit manual resize to DOCX OpenXML (<wp:extent>, <a:ext>, VML shape)
  const handleCommitPhotoResize = useCallback(
    async (finalW: number, finalH: number) => {
      if (!selectedPhoto) return;
      const { imgEl, src, alt, imageIndex, mediaPath } = selectedPhoto;
      applyLivePhotoSizeToDom(imgEl, finalW, finalH);
      setSaveStatus('saving');

      let nextBuffer = latestBufferRef.current;
      if (latestBufferRef.current) {
        const res = await resizeDocxMediaImage(latestBufferRef.current, {
          mediaPath,
          imgSrc: src,
          imageIndex,
          targetWidthPx: finalW,
          targetHeightPx: finalH,
          newAltText: alt,
        });
        if (res.buffer !== latestBufferRef.current) {
          skipRenderBuffersRef.current.add(res.buffer);
          latestBufferRef.current = res.buffer;
          nextBuffer = res.buffer;
        }
      }

      setSelectedPhoto((prev) =>
        prev
          ? {
              ...prev,
              widthPx: finalW,
              heightPx: finalH,
              history: [...prev.history, { src: prev.src, widthPx: finalW, heightPx: finalH, alt: prev.alt }],
            }
          : null
      );

      if (nextBuffer) {
        if (onSnapshotUpdate && containerRef.current) {
          const auditText = extractAuditTextFromRoot(containerRef.current);
          onSnapshotUpdate(auditText, nextBuffer);
        } else if (onDocxBufferChange) {
          onDocxBufferChange(nextBuffer);
        }
      }

      setSaveStatus('saved');
      setTimeout(() => setSaveStatus('idle'), 1800);
    },
    [selectedPhoto, applyLivePhotoSizeToDom, onSnapshotUpdate, onDocxBufferChange]
  );

  // Save raster/pixel edits (Crop / Rotate / Flip / Tone / Redact / Blur / Callout / Replace) in-place
  const commitTransformedPhoto = useCallback(
    async (payload: SavedPhotoPayload, preserveCurrentWidth: boolean = false) => {
      if (!selectedPhoto) return;
      const { imgEl, src: oldSrc, imageIndex, mediaPath, widthPx, heightPx } = selectedPhoto;

      setSaveStatus('saving');
      const targetW = preserveCurrentWidth ? widthPx : Math.min(720, Math.max(48, payload.width));
      const targetH = preserveCurrentWidth
        ? Math.max(24, Math.round(targetW * (payload.height / Math.max(1, payload.width))))
        : Math.max(24, Math.round(targetW * (payload.height / Math.max(1, payload.width))));

      imgEl.src = payload.dataUrl;
      imgEl.alt = payload.alt;
      imgEl.style.filter = 'none';
      applyLivePhotoSizeToDom(imgEl, targetW, targetH);

      let nextBuffer = latestBufferRef.current;
      if (latestBufferRef.current) {
        const replaced = await replaceDocxMediaImage(latestBufferRef.current, {
          mediaPath,
          imgSrc: oldSrc,
          imageIndex,
          newImageDataUrl: payload.dataUrl,
          newWidthPx: targetW,
          newHeightPx: targetH,
          preserveExistingWidth: false,
          newAltText: payload.alt,
        });
        if (replaced.buffer !== latestBufferRef.current) {
          skipRenderBuffersRef.current.add(replaced.buffer);
          latestBufferRef.current = replaced.buffer;
          nextBuffer = replaced.buffer;
        }
      }

      setSelectedPhoto((prev) =>
        prev
          ? {
              ...prev,
              src: payload.dataUrl,
              alt: payload.alt,
              widthPx: targetW,
              heightPx: targetH,
              history: [
                ...prev.history,
                { src: payload.dataUrl, widthPx: targetW, heightPx: targetH, alt: payload.alt },
              ],
            }
          : null
      );

      if (nextBuffer) {
        if (onPhotoEdited) {
          onPhotoEdited(oldSrc, { ...payload, width: targetW, height: targetH }, nextBuffer, imageIndex);
        } else if (onSnapshotUpdate && containerRef.current) {
          const auditText = extractAuditTextFromRoot(containerRef.current);
          onSnapshotUpdate(auditText, nextBuffer);
        } else if (onDocxBufferChange) {
          onDocxBufferChange(nextBuffer);
        }
      }

      setSaveStatus('saved');
      setTimeout(() => setSaveStatus('idle'), 1800);
    },
    [selectedPhoto, applyLivePhotoSizeToDom, onPhotoEdited, onSnapshotUpdate, onDocxBufferChange]
  );

  /**
   * Delegated click handler inside rendered Word container: handles QA mark clicks,
   * in-pane embedded photograph selection/editing, and running header/footer modal triggers.
   */
  const handleContainerClick = useCallback(
    (e: React.MouseEvent<HTMLDivElement>) => {
      const target = e.target as HTMLElement | null;
      if (!target) return;

      const markEl = target.closest('.word-qa-mark') as HTMLElement | null;
      if (markEl) {
        e.stopPropagation();
        const issueId = markEl.getAttribute('data-issue-id');
        if (issueId) {
          const found = issues.find((i) => i.id === issueId);
          if (found) {
            internalMarkClickRef.current = issueId;
            const rect = markEl.getBoundingClientRect();
            onSelectIssue(found, {
              top: rect.top,
              bottom: rect.bottom,
              left: rect.left,
              right: rect.right,
              width: rect.width,
              height: rect.height,
            });
          }
        }
        return;
      }

      const imgEl = target.closest('section.docx img') as HTMLImageElement | null;
      if (imgEl) {
        e.stopPropagation();
        e.preventDefault();
        void selectPhotoInPane(imgEl);
        return;
      }

      if (selectedPhoto) {
        setSelectedPhoto(null);
      }

      const hfEl = target.closest('section.docx header, section.docx footer');
      if (hfEl && onOpenHeaderFooterModal) {
        e.stopPropagation();
        onOpenHeaderFooterModal();
      }
    },
    [issues, onSelectIssue, onOpenHeaderFooterModal, selectPhotoInPane, selectedPhoto]
  );

  /**
   * Applies QA issue highlights incrementally across pages using multi-node phrase wrapping
   * so split Word runs (`<span>`) are matched accurately without disturbing styles.
   */
  const applyIssueHighlightsIncremental = useCallback(
    (targetIssues: QAIssue[], currentSelectedId: string | null) => {
      const root = containerRef.current;
      if (!root) return;

      if (isUserTypingRef.current) return;

      const runId = ++highlightRunIdRef.current;

      const existingMarks = root.querySelectorAll('.word-qa-mark');
      existingMarks.forEach((m) => {
        const parent = m.parentNode;
        if (parent) {
          const txt = document.createTextNode(m.textContent || '');
          parent.replaceChild(txt, m);
          parent.normalize();
        }
      });

      const activeIssues = targetIssues.filter((i) => !i.ignored && (i.originalText || '').trim().length >= 2);
      if (activeIssues.length === 0) return;

      const issueEntries = activeIssues.map((issue) => ({
        issue,
        needleCompact: normalizeComparable1To1(issue.originalText).toLowerCase().replace(/\s+/g, ' ').trim(),
      }));

      const sections = Array.from<HTMLElement>(root.querySelectorAll('section.docx'));
      if (sections.length === 0) return;

      const viewportRect = scrollWrapperRef.current?.getBoundingClientRect();
      const orderedSections = sections.slice().sort((a, b) => {
        if (!viewportRect) return 0;
        const ra = a.getBoundingClientRect();
        const rb = b.getBoundingClientRect();
        return Math.abs(ra.top - viewportRect.top) - Math.abs(rb.top - viewportRect.top);
      });

      const highlightSection = (section: Element) => {
        const targetArticle = section.querySelector('article') || section;
        const rawSecText = normalizeComparable1To1(targetArticle.textContent || '')
          .toLowerCase()
          .replace(/\s+/g, ' ');
        const candidateIssues = issueEntries.filter(
          (entry) => entry.needleCompact.length >= 2 && rawSecText.includes(entry.needleCompact)
        );
        if (candidateIssues.length === 0) return;

        const blocks = Array.from(
          targetArticle.querySelectorAll('p, li, td, th, h1, h2, h3, h4, h5, h6, blockquote')
        );
        const searchRoots: Element[] = blocks.length > 0 ? blocks : [targetArticle];

        for (const blk of searchRoots) {
          const blkCompact = normalizeComparable1To1(blk.textContent || '')
            .toLowerCase()
            .replace(/\s+/g, ' ');
          if (!blkCompact) continue;

          for (const { issue, needleCompact } of candidateIssues) {
            if (!blkCompact.includes(needleCompact)) continue;
            wrapPhraseAcrossTextNodes(blk, issue, currentSelectedId === issue.id);
          }
        }
      };

      let sectionIdx = 0;
      const processBatch = () => {
        if (highlightRunIdRef.current !== runId || isUserTypingRef.current) return;

        const sliceStart = performance.now();
        while (sectionIdx < orderedSections.length) {
          highlightSection(orderedSections[sectionIdx]);
          sectionIdx += 1;

          if (performance.now() - sliceStart > 10 && sectionIdx < orderedSections.length) {
            setTimeout(processBatch, 0);
            return;
          }
        }
      };

      processBatch();
    },
    []
  );

  // Render docx into DOM whenever docxBuffer changes (skipping buffers patched in-place)
  useEffect(() => {
    if (!docxBuffer || !containerRef.current) return;

    if (skipRenderBuffersRef.current.has(docxBuffer)) {
      skipRenderBuffersRef.current.delete(docxBuffer);
      return;
    }

    let isCancelled = false;
    setIsRendering(true);
    setRenderError(null);

    const render = async () => {
      try {
        if (!containerRef.current) return;
        containerRef.current.innerHTML = '';

        await renderDocxInContainer(docxBuffer, containerRef.current);

        if (isCancelled || !containerRef.current) return;

        await repairDocxRenderedImages(containerRef.current, docxBuffer);

        if (isCancelled || !containerRef.current) return;

        const pages = containerRef.current.querySelectorAll('section.docx');
        const count = pages.length > 0 ? pages.length : 1;
        setPageCount(count);
        if (onPageChange) {
          onPageChange(1, count);
        }

        setupInteractiveWordDocument();
        applyIssueHighlightsIncremental(issues, selectedIssueId);
        setSelectedPhoto(null);
      } catch (err: any) {
        console.error('Word rendering error:', err);
        if (!isCancelled) {
          setRenderError(err?.message || 'Could not render Word document preview');
        }
      } finally {
        if (!isCancelled) {
          setIsRendering(false);
        }
      }
    };

    render();

    return () => {
      isCancelled = true;
    };
  }, [docxBuffer]);

  // Apply verified QA fixes directly to the live DOM nodes without wiping docx-preview
  useEffect(() => {
    if (!inPlacePatchSignal || !containerRef.current) return;
    if (inPlacePatchSignal.token === lastProcessedPatchTokenRef.current) return;
    lastProcessedPatchTokenRef.current = inPlacePatchSignal.token;

    if (inPlacePatchSignal.resultBuffer) {
      skipRenderBuffersRef.current.add(inPlacePatchSignal.resultBuffer);
    }

    const root = containerRef.current;
    const { replacements } = inPlacePatchSignal;
    if (!replacements || replacements.length === 0) return;

    const articles = root.querySelectorAll('section.docx article, section.docx');
    articles.forEach((article) => {
      const blocks = Array.from(
        article.querySelectorAll('p, li, td, th, h1, h2, h3, h4, h5, h6, blockquote')
      );
      const targets: Element[] = blocks.length > 0 ? blocks : [article];

      for (const blk of targets) {
        for (const { oldText, newText } of replacements) {
          if (!oldText) continue;
          const walker = document.createTreeWalker(blk, NodeFilter.SHOW_TEXT, {
            acceptNode: (node) => {
              if (node.parentElement?.closest('header, footer, .docx-comment')) {
                return NodeFilter.FILTER_REJECT;
              }
              return NodeFilter.FILTER_ACCEPT;
            },
          });
          const textSegs: Array<{ node: Text; start: number; end: number }> = [];
          let joined = '';
          let curr = walker.nextNode();
          while (curr) {
            const tn = curr as Text;
            const val = tn.nodeValue || '';
            textSegs.push({ node: tn, start: joined.length, end: joined.length + val.length });
            joined += val;
            curr = walker.nextNode();
          }

          if (!joined) continue;
          const range = findRangeInNormalizedText(joined, oldText);
          if (!range) continue;

          // Apply in-place across split spans while preserving first run styling
          let applied = false;
          for (let i = textSegs.length - 1; i >= 0; i--) {
            const seg = textSegs[i];
            if (seg.end <= range.start || seg.start >= range.end) continue;
            const val = seg.node.nodeValue || '';
            const relStart = Math.max(0, range.start - seg.start);
            const relEnd = Math.min(val.length, range.end - seg.start);
            if (seg.start <= range.start) {
              seg.node.nodeValue = val.slice(0, relStart) + newText + val.slice(relEnd);
              applied = true;
            } else {
              seg.node.nodeValue = val.slice(relEnd);
            }
          }
          if (!applied) continue;
        }
      }
    });

    snapshotEditableBlocks(root);
  }, [inPlacePatchSignal]);

  // Re-apply incremental highlights when issues list changes
  useEffect(() => {
    if (!isRendering && containerRef.current) {
      applyIssueHighlightsIncremental(issues, selectedIssueId);
    }
  }, [issues, isRendering, applyIssueHighlightsIncremental]);

  // Highlight selected issue AND smoothly scroll directly to its phrase when clicked from sidebar/modals
  useEffect(() => {
    const root = containerRef.current;
    if (!root) return;

    root.querySelectorAll('.word-qa-mark.is-selected, .word-qa-jump-pulse').forEach((el) => {
      el.classList.remove('is-selected', 'word-qa-jump-pulse');
    });

    if (!selectedIssueId) return;

    const clickedDirectlyInViewer = internalMarkClickRef.current === selectedIssueId;
    internalMarkClickRef.current = null;

    const issue = issues.find((i) => i.id === selectedIssueId);

    const locateAndHighlightNow = (): HTMLElement | null => {
      const safeId = typeof CSS !== 'undefined' && CSS.escape ? CSS.escape(selectedIssueId) : selectedIssueId.replace(/"/g, '\\"');
      let marks: HTMLElement[] = Array.from<HTMLElement>(
        root.querySelectorAll<HTMLElement>(`.word-qa-mark[data-issue-id="${safeId}"]`)
      );
      if (marks.length === 0 && issue && issue.originalText) {
        const blocks: HTMLElement[] = Array.from<HTMLElement>(
          root.querySelectorAll<HTMLElement>(
            'section.docx article p, section.docx article li, section.docx article td, section.docx article th, section.docx article h1, section.docx article h2, section.docx article h3, section.docx article h4, section.docx article blockquote, section.docx article'
          )
        );
        const needleCompact = normalizeComparable1To1(issue.originalText).toLowerCase().replace(/\s+/g, ' ').trim();
        for (const blk of blocks) {
          const blkCompact = normalizeComparable1To1(blk.textContent || '').toLowerCase().replace(/\s+/g, ' ');
          if (needleCompact && blkCompact.includes(needleCompact)) {
            const created = wrapPhraseAcrossTextNodes(blk, issue, true);
            if (created) break;
          }
        }
        marks = Array.from<HTMLElement>(
          root.querySelectorAll<HTMLElement>(`.word-qa-mark[data-issue-id="${safeId}"]`)
        );
      }

      if (marks.length > 0) {
        marks.forEach((el) => {
          el.classList.add('is-selected');
          if (!clickedDirectlyInViewer) {
            el.classList.add('word-qa-jump-pulse');
          }
        });
        return marks[0];
      }
      return null;
    };

    const targetMark = locateAndHighlightNow();

    // If issue originates from or points to an embedded photograph (OCR finding or photo plate issue), scroll straight to the photo
    if (!targetMark && issue && issue.imageIndex !== undefined) {
      const allImgs = Array.from<HTMLImageElement>(root.querySelectorAll<HTMLImageElement>('section.docx img'));
      const targetImg = allImgs[issue.imageIndex];
      if (targetImg) {
        targetImg.scrollIntoView({ behavior: 'smooth', block: 'center', inline: 'nearest' });
        targetImg.classList.add('word-qa-jump-pulse');
        const pulseTimer = setTimeout(() => targetImg.classList.remove('word-qa-jump-pulse'), 2200);
        const rectTimer = setTimeout(() => {
          if (onJumpRectResolved && targetImg.isConnected) {
            const rect = targetImg.getBoundingClientRect();
            onJumpRectResolved(issue, {
              top: rect.top,
              bottom: rect.bottom,
              left: rect.left,
              right: rect.right,
              width: rect.width,
              height: rect.height,
            });
          }
        }, 260);
        return () => {
          clearTimeout(pulseTimer);
          clearTimeout(rectTimer);
        };
      }
    }

    if (targetMark && !clickedDirectlyInViewer) {
      targetMark.scrollIntoView({ behavior: 'smooth', block: 'center', inline: 'nearest' });
      const pulseTimer = setTimeout(() => {
        root.querySelectorAll('.word-qa-jump-pulse').forEach((el) => el.classList.remove('word-qa-jump-pulse'));
      }, 2200);

      const rectTimer = setTimeout(() => {
        if (issue && onJumpRectResolved && targetMark.isConnected) {
          const rect = targetMark.getBoundingClientRect();
          onJumpRectResolved(issue, {
            top: rect.top,
            bottom: rect.bottom,
            left: rect.left,
            right: rect.right,
            width: rect.width,
            height: rect.height,
          });
        }
      }, 260);

      return () => {
        clearTimeout(pulseTimer);
        clearTimeout(rectTimer);
      };
    }
  }, [selectedIssueId, jumpRequestToken, isRendering, issues, onJumpRectResolved]);

  // Track current page based on scroll position
  useEffect(() => {
    const wrapper = scrollWrapperRef.current;
    const container = containerRef.current;
    if (!wrapper || !container) return;

    const handleScroll = () => {
      const pages = container.querySelectorAll('section.docx');
      if (pages.length === 0) return;

      const wrapperTop = wrapper.getBoundingClientRect().top;
      let closestPage = 1;
      let minDistance = Infinity;

      pages.forEach((page, index) => {
        const rect = page.getBoundingClientRect();
        const distance = Math.abs(rect.top - wrapperTop - 40);
        if (distance < minDistance) {
          minDistance = distance;
          closestPage = index + 1;
        }
      });

      setCurrentPage(closestPage);
      if (onPageChange) {
        onPageChange(closestPage, pages.length);
      }
    };

    wrapper.addEventListener('scroll', handleScroll, { passive: true });
    return () => {
      wrapper.removeEventListener('scroll', handleScroll);
    };
  }, [onPageChange, pageCount]);

  /**
   * Applies rich text formatting directly to active selection in the document.
   */
  const handleExecCommand = (command: string, value: string = '') => {
    document.execCommand(command, false, value);
    handleDocumentInput();
  };

  const scaleFactor = zoomLevel / 100;
  const scaledWidthPx = Math.round(naturalPageWidth * scaleFactor);
  const scaledHeightStyle = naturalStageHeight > 0 ? `${Math.round(naturalStageHeight * scaleFactor)}px` : undefined;

  return (
    <div
      ref={rootWrapperRef}
      className="relative w-full h-full flex flex-col overflow-hidden bg-[#f3f2f1] select-text"
    >
      {/* Compact Document Control Bar */}
      <div className="bg-white border-b border-[#d2d0ce] px-3 py-1.5 flex items-center justify-between gap-2 text-xs text-slate-700 shrink-0 z-20">
        <div className="flex items-center gap-1.5 flex-wrap">
          {onToggleStrictFormatting && (
            <button
              type="button"
              onClick={onToggleStrictFormatting}
              className={`px-2 py-0.5 rounded border text-[11px] font-medium flex items-center gap-1 transition whitespace-nowrap ${
                strictFormatting
                  ? 'bg-slate-900 text-white border-slate-900'
                  : 'bg-slate-50 text-slate-700 border-slate-300 hover:bg-slate-100'
              }`}
              title="Strict Formatting locks original Word styles, tables, margins, and fonts during edits and checks"
            >
              {strictFormatting ? <Lock className="w-3 h-3" /> : <Unlock className="w-3 h-3" />}
              <span>{strictFormatting ? 'Strict Format Lock' : 'Format Unlocked'}</span>
            </button>
          )}

          <div className="h-4 w-px bg-slate-200 mx-0.5" />

          {/* Selection Formatting Buttons (disabled when Strict Formatting Lock is enabled) */}
          <div className={`flex items-center gap-0.5 ${strictFormatting ? 'opacity-45' : ''}`}>
            <button
              type="button"
              disabled={strictFormatting}
              onMouseDown={(e) => {
                e.preventDefault();
                if (!strictFormatting) handleExecCommand('bold');
              }}
              className="p-1 hover:bg-[#f3f2f1] active:bg-[#edebe9] rounded text-slate-700 w-6 h-6 flex items-center justify-center transition disabled:cursor-not-allowed"
              title={strictFormatting ? 'Unlock formatting to alter Bold style' : 'Bold (Ctrl+B)'}
            >
              <Bold className="w-3.5 h-3.5" />
            </button>
            <button
              type="button"
              disabled={strictFormatting}
              onMouseDown={(e) => {
                e.preventDefault();
                if (!strictFormatting) handleExecCommand('italic');
              }}
              className="p-1 hover:bg-[#f3f2f1] active:bg-[#edebe9] rounded text-slate-700 w-6 h-6 flex items-center justify-center transition disabled:cursor-not-allowed"
              title={strictFormatting ? 'Unlock formatting to alter Italic style' : 'Italic (Ctrl+I)'}
            >
              <Italic className="w-3.5 h-3.5" />
            </button>
            <button
              type="button"
              disabled={strictFormatting}
              onMouseDown={(e) => {
                e.preventDefault();
                if (!strictFormatting) handleExecCommand('underline');
              }}
              className="p-1 hover:bg-[#f3f2f1] active:bg-[#edebe9] rounded text-slate-700 w-6 h-6 flex items-center justify-center transition disabled:cursor-not-allowed"
              title={strictFormatting ? 'Unlock formatting to alter Underline style' : 'Underline (Ctrl+U)'}
            >
              <Underline className="w-3.5 h-3.5" />
            </button>
            <button
              type="button"
              disabled={strictFormatting}
              onMouseDown={(e) => {
                e.preventDefault();
                if (!strictFormatting) handleExecCommand('strikeThrough');
              }}
              className="p-1 hover:bg-[#f3f2f1] active:bg-[#edebe9] rounded text-slate-700 w-6 h-6 flex items-center justify-center transition disabled:cursor-not-allowed"
              title={strictFormatting ? 'Unlock formatting to alter Strikethrough' : 'Strikethrough'}
            >
              <Strikethrough className="w-3.5 h-3.5" />
            </button>
          </div>

          <div className="h-4 w-px bg-slate-200 mx-0.5 hidden md:block" />

          {/* Alignment & Lists */}
          <div className={`items-center gap-0.5 hidden md:flex ${strictFormatting ? 'opacity-45' : ''}`}>
            <button
              type="button"
              disabled={strictFormatting}
              onMouseDown={(e) => {
                e.preventDefault();
                if (!strictFormatting) handleExecCommand('justifyLeft');
              }}
              className="p-1 hover:bg-[#f3f2f1] rounded text-slate-700 w-6 h-6 flex items-center justify-center transition disabled:cursor-not-allowed"
              title="Align Left"
            >
              <AlignLeft className="w-3.5 h-3.5" />
            </button>
            <button
              type="button"
              disabled={strictFormatting}
              onMouseDown={(e) => {
                e.preventDefault();
                if (!strictFormatting) handleExecCommand('justifyCenter');
              }}
              className="p-1 hover:bg-[#f3f2f1] rounded text-slate-700 w-6 h-6 flex items-center justify-center transition disabled:cursor-not-allowed"
              title="Align Center"
            >
              <AlignCenter className="w-3.5 h-3.5" />
            </button>
            <button
              type="button"
              disabled={strictFormatting}
              onMouseDown={(e) => {
                e.preventDefault();
                if (!strictFormatting) handleExecCommand('justifyRight');
              }}
              className="p-1 hover:bg-[#f3f2f1] rounded text-slate-700 w-6 h-6 flex items-center justify-center transition disabled:cursor-not-allowed"
              title="Align Right"
            >
              <AlignRight className="w-3.5 h-3.5" />
            </button>
            <button
              type="button"
              disabled={strictFormatting}
              onMouseDown={(e) => {
                e.preventDefault();
                if (!strictFormatting) handleExecCommand('insertUnorderedList');
              }}
              className="p-1 hover:bg-[#f3f2f1] rounded text-slate-700 w-6 h-6 flex items-center justify-center transition disabled:cursor-not-allowed"
              title="Bullet List"
            >
              <List className="w-3.5 h-3.5" />
            </button>
            <button
              type="button"
              disabled={strictFormatting}
              onMouseDown={(e) => {
                e.preventDefault();
                if (!strictFormatting) handleExecCommand('insertOrderedList');
              }}
              className="p-1 hover:bg-[#f3f2f1] rounded text-slate-700 w-6 h-6 flex items-center justify-center transition disabled:cursor-not-allowed"
              title="Numbered List"
            >
              <ListOrdered className="w-3.5 h-3.5" />
            </button>
          </div>
        </div>

        <div className="flex items-center gap-2 shrink-0">
          {saveStatus === 'saving' && (
            <span className="text-[11px] text-slate-500 flex items-center gap-1">
              <Loader2 className="w-3 h-3 animate-spin" />
              <span>Saving</span>
            </span>
          )}
          {saveStatus === 'saved' && (
            <span className="text-[11px] text-emerald-700 flex items-center gap-1">
              <Check className="w-3 h-3" />
              <span>Saved</span>
            </span>
          )}

          {onOpenHeaderFooterModal && (
            <button
              type="button"
              onClick={onOpenHeaderFooterModal}
              className="px-2 py-1 text-[11px] font-medium text-slate-700 hover:text-blue-700 bg-slate-50 hover:bg-blue-50 border border-slate-200 rounded flex items-center gap-1 transition whitespace-nowrap"
              title="Edit document header and footer"
            >
              <Edit3 className="w-3 h-3 text-slate-500" />
              <span>Header / Footer</span>
            </button>
          )}

          <div className="text-[11px] text-slate-600 font-mono tabular-nums bg-slate-100 px-2 py-0.5 rounded border border-slate-200 whitespace-nowrap">
            Page {currentPage} / {pageCount}
          </div>
        </div>
      </div>

      {/* Docked In-Pane Picture Format & Edit Toolbar (Replaces any popup modal) */}
      {selectedPhoto && (
        <InlinePhotoFormatBar
          imageLabel={`Photo ${selectedPhoto.imageIndex + 1}`}
          widthPx={selectedPhoto.widthPx}
          heightPx={selectedPhoto.heightPx}
          altText={selectedPhoto.alt}
          lockAspect={lockPhotoAspect}
          onToggleLockAspect={() => setLockPhotoAspect((prev) => !prev)}
          onNumericResize={(w, h) => {
            void handleCommitPhotoResize(w, h);
          }}
          onAltChange={(nextAlt) => {
            selectedPhoto.imgEl.alt = nextAlt;
            setSelectedPhoto((prev) => (prev ? { ...prev, alt: nextAlt } : null));
            if (latestBufferRef.current) {
              void resizeDocxMediaImage(latestBufferRef.current, {
                mediaPath: selectedPhoto.mediaPath,
                imgSrc: selectedPhoto.src,
                imageIndex: selectedPhoto.imageIndex,
                targetWidthPx: selectedPhoto.widthPx,
                targetHeightPx: selectedPhoto.heightPx,
                newAltText: nextAlt,
              }).then((res) => {
                if (res.buffer !== latestBufferRef.current) {
                  skipRenderBuffersRef.current.add(res.buffer);
                  latestBufferRef.current = res.buffer;
                  onDocxBufferChange?.(res.buffer);
                }
              });
            }
          }}
          toolMode={photoToolMode}
          onChangeToolMode={(mode) => {
            setPhotoToolMode(mode);
            if (mode === 'crop') {
              setCropNorm({ x: 0.08, y: 0.08, w: 0.84, h: 0.84 });
            } else if (mode === 'resize') {
              setPhotoAnnotations([]);
            }
          }}
          cropAspect={cropAspect}
          onChangeCropAspect={setCropAspect}
          hasPendingCropOrAnnotations={
            photoToolMode === 'crop' || photoAnnotations.length > 0
          }
          onApplyPendingOverlay={async () => {
            const out = await renderTransformedPhotoToDataUrl({
              src: selectedPhoto.src,
              cropNorm: photoToolMode === 'crop' ? cropNorm : null,
              annotations: photoAnnotations,
              mimeType: selectedPhoto.preferredMime,
            });
            setPhotoAnnotations([]);
            setPhotoToolMode('resize');
            await commitTransformedPhoto(
              { dataUrl: out.dataUrl, alt: selectedPhoto.alt, width: out.width, height: out.height },
              false
            );
          }}
          onCancelPendingOverlay={() => {
            setPhotoAnnotations([]);
            setPhotoToolMode('resize');
          }}
          onRotate={async (deg) => {
            const out = await renderTransformedPhotoToDataUrl({
              src: selectedPhoto.src,
              rotationDeg: deg,
              mimeType: selectedPhoto.preferredMime,
            });
            await commitTransformedPhoto(
              { dataUrl: out.dataUrl, alt: selectedPhoto.alt, width: out.width, height: out.height },
              false
            );
          }}
          onFlip={async (axis) => {
            const out = await renderTransformedPhotoToDataUrl({
              src: selectedPhoto.src,
              flipH: axis === 'h',
              flipV: axis === 'v',
              mimeType: selectedPhoto.preferredMime,
            });
            await commitTransformedPhoto(
              { dataUrl: out.dataUrl, alt: selectedPhoto.alt, width: out.width, height: out.height },
              true
            );
          }}
          adjustments={photoAdjustments}
          onPreviewAdjustments={(next) => {
            setPhotoAdjustments(next);
            selectedPhoto.imgEl.style.filter = `brightness(${next.brightness}%) contrast(${next.contrast}%) saturate(${next.saturation}%) ${
              next.grayscale ? 'grayscale(100%)' : ''
            }`;
          }}
          onCommitAdjustments={async (next) => {
            setPhotoAdjustments(DEFAULT_PHOTO_ADJUSTMENTS);
            const out = await renderTransformedPhotoToDataUrl({
              src: selectedPhoto.src,
              adjustments: next,
              mimeType: selectedPhoto.preferredMime,
            });
            await commitTransformedPhoto(
              { dataUrl: out.dataUrl, alt: selectedPhoto.alt, width: out.width, height: out.height },
              true
            );
          }}
          onResetAdjustments={() => {
            setPhotoAdjustments(DEFAULT_PHOTO_ADJUSTMENTS);
            selectedPhoto.imgEl.style.filter = 'none';
          }}
          onReplaceFile={(file) => {
            const reader = new FileReader();
            reader.onload = async () => {
              if (typeof reader.result === 'string') {
                const probe = new Image();
                probe.onload = async () => {
                  await commitTransformedPhoto(
                    {
                      dataUrl: reader.result as string,
                      alt: selectedPhoto.alt,
                      width: probe.naturalWidth || selectedPhoto.widthPx,
                      height: probe.naturalHeight || selectedPhoto.heightPx,
                    },
                    true
                  );
                };
                probe.src = reader.result;
              }
            };
            reader.readAsDataURL(file);
          }}
          canUndoPhoto={selectedPhoto.history.length > 1}
          onUndoPhoto={async () => {
            if (selectedPhoto.history.length <= 1) return;
            const trimmed = selectedPhoto.history.slice(0, -1);
            const prevSnap = trimmed[trimmed.length - 1];
            selectedPhoto.imgEl.src = prevSnap.src;
            selectedPhoto.imgEl.alt = prevSnap.alt;
            applyLivePhotoSizeToDom(selectedPhoto.imgEl, prevSnap.widthPx, prevSnap.heightPx);
            setSelectedPhoto((p) =>
              p
                ? {
                    ...p,
                    src: prevSnap.src,
                    alt: prevSnap.alt,
                    widthPx: prevSnap.widthPx,
                    heightPx: prevSnap.heightPx,
                    history: trimmed,
                  }
                : null
            );
            if (latestBufferRef.current) {
              const res = await replaceDocxMediaImage(latestBufferRef.current, {
                mediaPath: selectedPhoto.mediaPath,
                imageIndex: selectedPhoto.imageIndex,
                newImageDataUrl: prevSnap.src,
                newWidthPx: prevSnap.widthPx,
                newHeightPx: prevSnap.heightPx,
                newAltText: prevSnap.alt,
              });
              if (res.buffer !== latestBufferRef.current) {
                skipRenderBuffersRef.current.add(res.buffer);
                latestBufferRef.current = res.buffer;
                onDocxBufferChange?.(res.buffer);
              }
            }
          }}
          onDownloadPhoto={() => {
            const a = document.createElement('a');
            a.href = selectedPhoto.src;
            a.download = `${(selectedPhoto.alt || 'photo').replace(/[^a-z0-9_-]+/gi, '_')}.png`;
            a.click();
          }}
          onOcrCheckPhoto={
            onOcrCheckPhoto
              ? () =>
                  onOcrCheckPhoto({
                    imageIndex: selectedPhoto.imageIndex,
                    src: selectedPhoto.src,
                    alt: selectedPhoto.alt,
                  })
              : undefined
          }
          isOcrScanning={isOcrScanning}
          onClose={() => {
            if (selectedPhoto) {
              selectedPhoto.imgEl.style.filter = 'none';
            }
            setSelectedPhoto(null);
            setPhotoAnnotations([]);
            setPhotoToolMode('resize');
          }}
        />
      )}

      {/* Loading Overlay */}
      {isRendering && (
        <div className="absolute inset-0 z-30 bg-[#f3f2f1]/90 flex flex-col items-center justify-center gap-2 text-slate-700">
          <Loader2 className="w-7 h-7 text-blue-600 animate-spin" />
          <span className="text-xs font-medium text-slate-700">Loading document layout...</span>
        </div>
      )}

      {/* Error Fallback */}
      {renderError && (
        <div className="m-8 p-5 bg-white border border-slate-300 rounded-lg shadow-xs text-center max-w-md mx-auto">
          <FileText className="w-7 h-7 text-blue-600 mx-auto mb-2" />
          <p className="text-xs text-slate-600">{renderError}</p>
        </div>
      )}

      {/* Zoomable Word Canvas respecting native Word section dimensions */}
      <div ref={scrollWrapperRef} className="w-full flex-1 overflow-x-auto overflow-y-auto bg-[#ecebe9] select-text">
        <div
          style={{ minWidth: `${scaledWidthPx + 48}px` }}
          className="w-full min-h-full flex flex-col items-center py-6 px-4"
        >
          <div
            style={{
              width: `${scaledWidthPx}px`,
              minWidth: `${scaledWidthPx}px`,
              height: scaledHeightStyle,
            }}
            className="flex flex-col items-center relative"
          >
            <div
              ref={scaledStageRef}
              style={{
                transform: `scale(${scaleFactor})`,
                transformOrigin: 'top center',
              }}
              className="transition-transform duration-150 flex flex-col items-center relative"
            >
              <div
                ref={containerRef}
                onClick={handleContainerClick}
                className="word-docx-preview-root flex flex-col items-center"
              />

              {/* Interactive In-Pane Resize Handles & Direct Crop/Redact Overlay inside Scaled Word Stage */}
              {selectedPhoto && photoOverlayRect && (
                <InlinePhotoOverlayBox
                  rect={photoOverlayRect}
                  zoomScale={scaleFactor}
                  lockAspect={lockPhotoAspect}
                  toolMode={photoToolMode}
                  cropAspect={cropAspect}
                  cropNorm={cropNorm}
                  onCropNormChange={setCropNorm}
                  annotations={photoAnnotations}
                  onAddAnnotation={(ann) => setPhotoAnnotations((prev) => [...prev, ann])}
                  onLiveResize={(nextW, nextH) => {
                    applyLivePhotoSizeToDom(selectedPhoto.imgEl, nextW, nextH);
                    setSelectedPhoto((prev) =>
                      prev ? { ...prev, widthPx: nextW, heightPx: nextH } : null
                    );
                  }}
                  onCommitResize={(finalW, finalH) => {
                    void handleCommitPhotoResize(finalW, finalH);
                  }}
                />
              )}
            </div>
          </div>
        </div>
      </div>

      {/* Wrapper styling: strictly preserve docx-preview native fonts, spacing, borders, widths, and margins */}
      <style>{`
        .word-docx-preview-root .docx-wrapper {
          background: transparent !important;
          padding: 0 !important;
          display: flex !important;
          flex-direction: column !important;
          align-items: center !important;
        }

        .word-docx-preview-root section.docx {
          background: #ffffff !important;
          box-shadow: 0 4px 20px -2px rgba(0, 0, 0, 0.12), 0 2px 6px -1px rgba(0, 0, 0, 0.08) !important;
          margin-bottom: 24px !important;
          border: 1px solid #d2d0ce !important;
          position: relative !important;
        }

        .word-docx-preview-root section.docx article[contenteditable="true"] {
          outline: none !important;
        }

        .word-docx-preview-root section.docx img {
          cursor: pointer !important;
          transition: outline 0.15s ease, filter 0.15s ease;
        }
        .word-docx-preview-root section.docx img:hover {
          outline: 2px solid #2563eb !important;
          outline-offset: 2px;
        }

        .word-docx-preview-root section.docx .word-interactive-hf {
          cursor: pointer;
          transition: outline 0.15s ease;
        }
        .word-docx-preview-root section.docx .word-interactive-hf:hover {
          outline: 1px dashed #2563eb;
        }

        /* Interactive QA issue highlight marks (inherits font family, weight, and spacing) */
        .word-qa-mark {
          cursor: pointer;
          border-radius: 2px;
          transition: background-color 0.15s ease;
          text-decoration: none;
        }
        .word-qa-mark.word-qa-critical {
          background-color: rgba(254, 226, 226, 0.85);
          border-bottom: 2px solid #ef4444;
        }
        .word-qa-mark.word-qa-warning {
          background-color: rgba(254, 243, 199, 0.85);
          border-bottom: 2px solid #f59e0b;
        }
        .word-qa-mark.word-qa-suggestion {
          background-color: rgba(219, 234, 254, 0.85);
          border-bottom: 2px solid #3b82f6;
        }
        .word-qa-mark.word-qa-consistency {
          background-color: rgba(243, 232, 255, 0.85);
          border-bottom: 2px solid #a855f7;
        }
        .word-qa-mark:hover {
          filter: brightness(0.95);
        }
        .word-qa-mark.is-selected {
          outline: 2px solid #2563eb;
          box-shadow: 0 0 6px rgba(37, 99, 235, 0.4);
          background-color: rgba(191, 219, 254, 0.85);
        }
      `}</style>
    </div>
  );
}
