import React, { useEffect, useRef, useState, useCallback } from 'react';
import { QAIssue } from '../types';
import { renderDocxInContainer, syncParagraphEditsInDocx } from '../services/docxEngineService';
import {
  FileText,
  Loader2,
  Edit3,
  Check,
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

interface WordDocumentViewerProps {
  docxBuffer: ArrayBuffer | null;
  onDocxBufferChange?: (buffer: ArrayBuffer) => void;
  inPlacePatchSignal?: DocxInPlacePatchSignal | null;
  issues: QAIssue[];
  selectedIssueId: string | null;
  onSelectIssue: (
    issue: QAIssue,
    rect: { top: number; bottom: number; left: number; right: number; width: number; height: number }
  ) => void;
  zoomLevel: number;
  onPageChange?: (current: number, total: number) => void;
  onNaturalWidthDetected?: (widthPx: number) => void;
  onContentChange?: (updatedContent: string) => void;
  onOpenHeaderFooterModal?: () => void;
  onApplyFix?: (issue: QAIssue) => void;
  headerText?: string;
  footerText?: string;
  isEditable?: boolean;
}

export function WordDocumentViewer({
  docxBuffer,
  onDocxBufferChange,
  inPlacePatchSignal,
  issues,
  selectedIssueId,
  onSelectIssue,
  zoomLevel,
  onPageChange,
  onNaturalWidthDetected,
  onContentChange,
  onOpenHeaderFooterModal,
  isEditable = true,
}: WordDocumentViewerProps) {
  const containerRef = useRef<HTMLDivElement>(null);
  const scrollWrapperRef = useRef<HTMLDivElement>(null);
  const [isRendering, setIsRendering] = useState<boolean>(false);
  const [renderError, setRenderError] = useState<string | null>(null);
  const [pageCount, setPageCount] = useState<number>(1);
  const [currentPage, setCurrentPage] = useState<number>(1);
  const [naturalPageWidth, setNaturalPageWidth] = useState<number>(816);
  const [saveStatus, setSaveStatus] = useState<'idle' | 'saving' | 'saved'>('idle');

  const syncTimeoutRef = useRef<ReturnType<typeof setTimeout> | null>(null);
  const typingCooldownRef = useRef<ReturnType<typeof setTimeout> | null>(null);
  const isUserTypingRef = useRef<boolean>(false);
  const skipRenderBuffersRef = useRef<WeakSet<ArrayBuffer>>(new WeakSet());
  const latestBufferRef = useRef<ArrayBuffer | null>(docxBuffer);
  const highlightRunIdRef = useRef<number>(0);
  const lastProcessedPatchTokenRef = useRef<number>(0);

  latestBufferRef.current = docxBuffer;

  const extractCleanElementText = (el: Element): string => {
    return (el.textContent || '').replace(/\u00A0/g, ' ').trim();
  };

  /**
   * Captures baseline text on rendered paragraphs/cells so manual edits can be diffed
   * and synced back into the underlying .docx XML without flattening styles.
   */
  const snapshotEditableBlocks = (root: HTMLElement) => {
    const blocks = root.querySelectorAll('section.docx article p, section.docx article li, section.docx article td, section.docx article th, section.docx article h1, section.docx article h2, section.docx article h3, section.docx article h4');
    blocks.forEach((blk) => {
      const el = blk as HTMLElement;
      if (!el.dataset.origDocxText) {
        el.dataset.origDocxText = extractCleanElementText(el);
      }
    });
  };

  /**
   * Handles user input inside the contenteditable Word pages.
   * Extracts clean markdown audit text, diffs modified paragraphs, and patches docxBuffer
   * in the background without triggering a full DOM re-render.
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

      // 1. Collect paragraph-level edits for authentic DOCX XML synchronization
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

      // 2. Sync modified paragraphs back into the active .docx ArrayBuffer (in-place without re-render)
      if (edits.length > 0 && latestBufferRef.current && onDocxBufferChange) {
        try {
          const updatedBuffer = await syncParagraphEditsInDocx(latestBufferRef.current, edits);
          if (updatedBuffer !== latestBufferRef.current) {
            skipRenderBuffersRef.current.add(updatedBuffer);
            latestBufferRef.current = updatedBuffer;
            onDocxBufferChange(updatedBuffer);
          }
        } catch (err) {
          console.warn('Inline DOCX paragraph sync warning:', err);
        }
      }

      // 3. Extract lightweight audit markdown representation for QA Worker
      const articles = root.querySelectorAll('section.docx article, section.docx');
      const textLines: string[] = [];

      articles.forEach((art) => {
        art.childNodes.forEach((node) => {
          if (node.nodeType !== Node.ELEMENT_NODE) return;
          const el = node as HTMLElement;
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

          const text = (el.textContent || '').trim();
          if (text) {
            if (tag === 'h1') textLines.push(`# ${text}`);
            else if (tag === 'h2') textLines.push(`## ${text}`);
            else if (tag === 'h3') textLines.push(`### ${text}`);
            else textLines.push(text);
            textLines.push('');
          }
        });
      });

      const updatedContent = textLines.join('\n').trim();
      if (updatedContent && onContentChange) {
        onContentChange(updatedContent);
      }

      setSaveStatus('saved');
      setTimeout(() => setSaveStatus('idle'), 2000);
    }, 550);
  }, [onContentChange, onDocxBufferChange]);

  /**
   * Configures contenteditable and delegates header/footer clicks cleanly without injecting
   * layout-altering child nodes into every page header/footer.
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
      }

      const header = section.querySelector('header') as HTMLElement | null;
      if (header) {
        header.classList.add('word-interactive-hf');
        header.title = 'Running Header — Click to edit original header across pages';
      }

      const footer = section.querySelector('footer') as HTMLElement | null;
      if (footer) {
        footer.classList.add('word-interactive-hf');
        footer.title = 'Running Footer — Click to edit original footer across pages';
      }
    });

    if (maxSectionWidth > 200) {
      setNaturalPageWidth(maxSectionWidth);
      if (onNaturalWidthDetected) {
        onNaturalWidthDetected(maxSectionWidth);
      }
    }

    snapshotEditableBlocks(root);
  }, [isEditable, handleDocumentInput, onNaturalWidthDetected]);

  /**
   * Delegated click handler inside rendered Word container: handles QA mark clicks
   * and running header/footer modal triggers cleanly without per-mark closures bloating memory.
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

      const hfEl = target.closest('section.docx header, section.docx footer');
      if (hfEl && onOpenHeaderFooterModal) {
        e.stopPropagation();
        onOpenHeaderFooterModal();
      }
    },
    [issues, onSelectIssue, onOpenHeaderFooterModal]
  );

  /**
   * Applies QA issue highlights lazily across pages (visible pages first, remaining pages in idle frames)
   * without scanning thousands of DOM nodes synchronously or jumping cursor during typing.
   */
  const applyIssueHighlightsIncremental = useCallback(
    (targetIssues: QAIssue[], currentSelectedId: string | null) => {
      const root = containerRef.current;
      if (!root) return;

      // Never mutate text nodes while user is actively typing in contenteditable
      if (isUserTypingRef.current) return;

      const runId = ++highlightRunIdRef.current;

      // Clear previous marks without calling expensive parent.normalize() unnecessarily if single-node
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

      // Pre-build lowercase needles & map for fast page scanning
      const issueEntries = activeIssues.map((issue) => ({
        issue,
        needleLower: issue.originalText.trim().toLowerCase(),
      }));

      const sections = Array.from<HTMLElement>(root.querySelectorAll('section.docx'));
      if (sections.length === 0) return;

      // Prioritize sections nearest/inside scroll viewport first
      const viewportRect = scrollWrapperRef.current?.getBoundingClientRect();
      const orderedSections = sections.slice().sort((a, b) => {
        if (!viewportRect) return 0;
        const ra = a.getBoundingClientRect();
        const rb = b.getBoundingClientRect();
        const da = Math.abs(ra.top - viewportRect.top);
        const db = Math.abs(rb.top - viewportRect.top);
        return da - db;
      });

      const highlightSection = (section: Element) => {
        const targetArticle = section.querySelector('article') || section;
        const fullSectionTextLower = (targetArticle.textContent || '').toLowerCase();
        // Fast section pre-filter: only check issues whose text actually exists on this page!
        const candidateIssues = issueEntries.filter((entry) =>
          fullSectionTextLower.includes(entry.needleLower)
        );
        if (candidateIssues.length === 0) return;

        const walker = document.createTreeWalker(targetArticle, NodeFilter.SHOW_TEXT, {
          acceptNode: (node) => {
            if (node.parentElement?.closest('header, footer, .docx-comment, mark.word-qa-mark')) {
              return NodeFilter.FILTER_REJECT;
            }
            if (!node.textContent || node.textContent.trim().length < 2) {
              return NodeFilter.FILTER_REJECT;
            }
            return NodeFilter.FILTER_ACCEPT;
          },
        });

        const textNodes: Text[] = [];
        let curr = walker.nextNode();
        while (curr) {
          textNodes.push(curr as Text);
          curr = walker.nextNode();
        }

        for (const textNode of textNodes) {
          const nodeText = textNode.nodeValue || '';
          const nodeLower = nodeText.toLowerCase();

          for (const { issue, needleLower } of candidateIssues) {
            const matchIndex = nodeLower.indexOf(needleLower);
            if (matchIndex >= 0 && textNode.parentNode) {
              try {
                const matchedStr = nodeText.substring(matchIndex, matchIndex + needleLower.length);
                const beforeText = nodeText.substring(0, matchIndex);
                const afterText = nodeText.substring(matchIndex + needleLower.length);

                const mark = document.createElement('mark');
                mark.className = `word-qa-mark word-qa-${issue.severity.toLowerCase()} ${
                  currentSelectedId === issue.id ? 'is-selected' : ''
                }`;
                mark.id = `page-issue-tag-${issue.id}`;
                mark.setAttribute('data-issue-id', issue.id);
                mark.textContent = matchedStr;

                const fragment = document.createDocumentFragment();
                if (beforeText) fragment.appendChild(document.createTextNode(beforeText));
                fragment.appendChild(mark);
                if (afterText) fragment.appendChild(document.createTextNode(afterText));

                textNode.parentNode.replaceChild(fragment, textNode);
                break;
              } catch {
                // Ignore DOM wrap race
              }
            }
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

          // Keep frame budget under ~10ms so UI scrolling and clicks remain at 60fps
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

        const pages = containerRef.current.querySelectorAll('section.docx');
        const count = pages.length > 0 ? pages.length : 1;
        setPageCount(count);
        if (onPageChange) {
          onPageChange(1, count);
        }

        setupInteractiveWordDocument();
        applyIssueHighlightsIncremental(issues, selectedIssueId);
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
      const walker = document.createTreeWalker(article, NodeFilter.SHOW_TEXT, {
        acceptNode: (node) => {
          if (node.parentElement?.closest('header, footer, .docx-comment')) {
            return NodeFilter.FILTER_REJECT;
          }
          return NodeFilter.FILTER_ACCEPT;
        },
      });
      const nodes: Text[] = [];
      let curr = walker.nextNode();
      while (curr) {
        nodes.push(curr as Text);
        curr = walker.nextNode();
      }

      for (const textNode of nodes) {
        let val = textNode.nodeValue || '';
        let modified = false;
        for (const { oldText, newText } of replacements) {
          if (oldText && val.includes(oldText)) {
            val = val.split(oldText).join(newText);
            modified = true;
          }
        }
        if (modified) {
          textNode.nodeValue = val;
        }
      }
    });

    snapshotEditableBlocks(root);
  }, [inPlacePatchSignal]);

  // Re-apply incremental highlights when issues list changes (not on selection change alone)
  useEffect(() => {
    if (!isRendering && containerRef.current) {
      applyIssueHighlightsIncremental(issues, selectedIssueId);
    }
  }, [issues, isRendering, applyIssueHighlightsIncremental]);

  // Lightweight O(1) class toggle when only selectedIssueId changes
  useEffect(() => {
    const root = containerRef.current;
    if (!root) return;

    root.querySelectorAll('.word-qa-mark.is-selected').forEach((el) => {
      el.classList.remove('is-selected');
    });

    if (selectedIssueId) {
      const target = root.querySelector(`.word-qa-mark[data-issue-id="${selectedIssueId}"]`);
      if (target) {
        target.classList.add('is-selected');
      }
    }
  }, [selectedIssueId]);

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

  const scaledWidthPx = Math.round(naturalPageWidth * (zoomLevel / 100));

  return (
    <div className="relative w-full h-full flex flex-col overflow-hidden bg-[#f3f2f1] select-text">
      {/* Authentic In-Place Word Editor Control Ribbon Bar */}
      <div className="bg-white border-b border-[#d2d0ce] px-3 py-1.5 flex items-center justify-between gap-3 text-xs text-slate-700 shrink-0 z-20">
        <div className="flex items-center gap-1.5 flex-wrap">
          <div className="flex items-center gap-1.5 mr-2">
            <span className="w-2 h-2 rounded-full bg-emerald-600" />
            <span className="font-semibold text-[#1f3864]">Original Word Layout</span>
          </div>

          <div className="h-4 w-px bg-slate-200 mx-0.5" />

          {/* Quick Selection Formatting Buttons */}
          <div className="flex items-center gap-0.5">
            <button
              onMouseDown={(e) => {
                e.preventDefault();
                handleExecCommand('bold');
              }}
              className="p-1 hover:bg-[#f3f2f1] active:bg-[#edebe9] rounded text-slate-700 font-bold w-6 h-6 flex items-center justify-center transition"
              title="Bold Selection (Ctrl+B)"
            >
              <Bold className="w-3.5 h-3.5" />
            </button>
            <button
              onMouseDown={(e) => {
                e.preventDefault();
                handleExecCommand('italic');
              }}
              className="p-1 hover:bg-[#f3f2f1] active:bg-[#edebe9] rounded text-slate-700 italic w-6 h-6 flex items-center justify-center transition"
              title="Italic Selection (Ctrl+I)"
            >
              <Italic className="w-3.5 h-3.5" />
            </button>
            <button
              onMouseDown={(e) => {
                e.preventDefault();
                handleExecCommand('underline');
              }}
              className="p-1 hover:bg-[#f3f2f1] active:bg-[#edebe9] rounded text-slate-700 w-6 h-6 flex items-center justify-center transition"
              title="Underline Selection (Ctrl+U)"
            >
              <Underline className="w-3.5 h-3.5" />
            </button>
            <button
              onMouseDown={(e) => {
                e.preventDefault();
                handleExecCommand('strikeThrough');
              }}
              className="p-1 hover:bg-[#f3f2f1] active:bg-[#edebe9] rounded text-slate-700 w-6 h-6 flex items-center justify-center transition"
              title="Strikethrough Selection"
            >
              <Strikethrough className="w-3.5 h-3.5" />
            </button>
          </div>

          <div className="h-4 w-px bg-slate-200 mx-0.5" />

          {/* Alignment */}
          <div className="flex items-center gap-0.5 hidden md:flex">
            <button
              onMouseDown={(e) => {
                e.preventDefault();
                handleExecCommand('justifyLeft');
              }}
              className="p-1 hover:bg-[#f3f2f1] rounded text-slate-700 w-6 h-6 flex items-center justify-center transition"
              title="Align Left"
            >
              <AlignLeft className="w-3.5 h-3.5" />
            </button>
            <button
              onMouseDown={(e) => {
                e.preventDefault();
                handleExecCommand('justifyCenter');
              }}
              className="p-1 hover:bg-[#f3f2f1] rounded text-slate-700 w-6 h-6 flex items-center justify-center transition"
              title="Align Center"
            >
              <AlignCenter className="w-3.5 h-3.5" />
            </button>
            <button
              onMouseDown={(e) => {
                e.preventDefault();
                handleExecCommand('justifyRight');
              }}
              className="p-1 hover:bg-[#f3f2f1] rounded text-slate-700 w-6 h-6 flex items-center justify-center transition"
              title="Align Right"
            >
              <AlignRight className="w-3.5 h-3.5" />
            </button>
            <button
              onMouseDown={(e) => {
                e.preventDefault();
                handleExecCommand('insertUnorderedList');
              }}
              className="p-1 hover:bg-[#f3f2f1] rounded text-slate-700 w-6 h-6 flex items-center justify-center transition"
              title="Bullet List"
            >
              <List className="w-3.5 h-3.5" />
            </button>
            <button
              onMouseDown={(e) => {
                e.preventDefault();
                handleExecCommand('insertOrderedList');
              }}
              className="p-1 hover:bg-[#f3f2f1] rounded text-slate-700 w-6 h-6 flex items-center justify-center transition"
              title="Numbered List"
            >
              <ListOrdered className="w-3.5 h-3.5" />
            </button>
          </div>
        </div>

        <div className="flex items-center gap-2 shrink-0">
          {saveStatus === 'saving' && (
            <span className="text-[11px] text-blue-700 flex items-center gap-1 font-medium">
              <Loader2 className="w-3 h-3 animate-spin" />
              <span>Syncing edits</span>
            </span>
          )}
          {saveStatus === 'saved' && (
            <span className="text-[11px] text-emerald-700 flex items-center gap-1 font-medium">
              <Check className="w-3 h-3" />
              <span>Formatting synced</span>
            </span>
          )}

          {onOpenHeaderFooterModal && (
            <button
              onClick={onOpenHeaderFooterModal}
              className="px-2 py-1 text-[11px] font-semibold text-slate-700 hover:text-blue-700 bg-slate-50 hover:bg-blue-50 border border-slate-200 rounded flex items-center gap-1 transition whitespace-nowrap"
              title="Configure Running Header & Footer fidelity"
            >
              <Edit3 className="w-3 h-3 text-blue-600" />
              <span>Header / Footer</span>
            </button>
          )}

          <div className="text-[11px] text-slate-600 font-mono tabular-nums bg-slate-100 px-2 py-0.5 rounded border border-slate-200 whitespace-nowrap">
            Page {currentPage} of {pageCount}
          </div>
        </div>
      </div>

      {/* Loading Overlay */}
      {isRendering && (
        <div className="absolute inset-0 z-30 bg-[#f3f2f1]/85 backdrop-blur-xs flex flex-col items-center justify-center gap-2 text-slate-700">
          <Loader2 className="w-8 h-8 text-[#185abd] animate-spin" />
          <span className="text-sm font-semibold text-[#185abd]">Rendering Original Microsoft Word Layout...</span>
          <span className="text-xs text-slate-500">Preserving headers, footers, tables, fonts, borders, and page geometry</span>
        </div>
      )}

      {/* Error Fallback */}
      {renderError && (
        <div className="m-8 p-6 bg-white border border-slate-300 rounded-xl shadow-sm text-center max-w-md mx-auto">
          <FileText className="w-8 h-8 text-[#185abd] mx-auto mb-2" />
          <h4 className="font-bold text-slate-800 mb-1">Word Engine Status</h4>
          <p className="text-xs text-slate-600 mb-2">{renderError}</p>
          <span className="text-xs font-semibold text-[#185abd]">Word OpenXML Layout Engine active</span>
        </div>
      )}

      {/* Responsive Zoomable Word Canvas respecting native Word section dimensions */}
      <div ref={scrollWrapperRef} className="w-full flex-1 overflow-x-auto overflow-y-auto bg-[#f3f2f1] select-text">
        <div
          style={{ minWidth: `${scaledWidthPx + 48}px` }}
          className="w-full min-h-full flex flex-col items-center py-6 px-4"
        >
          <div
            style={{ width: `${scaledWidthPx}px`, minWidth: `${scaledWidthPx}px` }}
            className="flex flex-col items-center relative"
          >
            <div
              style={{
                transform: `scale(${zoomLevel / 100})`,
                transformOrigin: 'top center',
              }}
              className="transition-transform duration-150 flex flex-col items-center"
            >
              <div
                ref={containerRef}
                onClick={handleContainerClick}
                className="word-docx-preview-root flex flex-col items-center"
              />
            </div>
          </div>
        </div>
      </div>

      {/* Minimal wrapper styling: strictly preserve docx-preview native fonts, spacing, borders, widths, and margins */}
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
        }
      `}</style>
    </div>
  );
}
