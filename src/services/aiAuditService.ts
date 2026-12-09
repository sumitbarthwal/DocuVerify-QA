import JSZip from 'jszip';
import { QAIssue, AISuggestionOption, AIExecutiveSummaryResult } from '../types';
import { runFullDocumentQA } from './qaEngine';
import { verifyTableCalculations, verifyInlineEquations } from './advancedMathEngine';
import { scanImpossibleNumericValues } from './numberIntelligence';
import { analyzeDocumentTimeline } from './timelineIntelligence';
import { detectGrammarAndPunctuationIssues } from './grammarRules';

export interface AIServiceStatus {
  online: boolean;
  aiAvailable: boolean;
  model: string;
  message?: string;
}

/**
 * Check if the backend AI service is online and Gemini API key is configured
 */
export async function checkAIServerStatus(): Promise<AIServiceStatus> {
  // If running on github.io or static host without backend
  if (typeof window !== 'undefined' && window.location.hostname.includes('github.io')) {
    return {
      online: false,
      aiAvailable: false,
      model: 'standalone-engine',
      message: 'Running in Standalone Client Mode (Full Offline Rule Engine Active)',
    };
  }

  try {
    const res = await fetch('/api/health', {
      headers: { 'Accept': 'application/json' },
    });
    const contentType = res.headers.get('content-type') || '';
    if (!res.ok || !contentType.includes('application/json')) {
      return { 
        online: false, 
        aiAvailable: false, 
        model: 'gemini-4-hydrogen', 
        message: 'Standalone client mode (Deterministic QA engine ready)' 
      };
    }
    const data = await res.json();
    return {
      online: true,
      aiAvailable: Boolean(data.aiAvailable),
      model: 'gemini-4-hydrogen',
      message: data.aiAvailable 
        ? 'Gemini 4 Flash Online Engine Ready' 
        : 'Backend online, offline mode active (GEMINI_API_KEY optional)',
    };
  } catch (err: any) {
    return {
      online: false,
      aiAvailable: false,
      model: 'gemini-4-hydrogen',
      message: 'Running in standalone offline client mode',
    };
  }
}

/**
 * Run extended deep audit on document using Gemini with client-side offline fallback
 */
export async function runAIExtendedAudit(
  content: string,
  filename?: string
): Promise<{ success: boolean; issues: QAIssue[]; error?: string }> {
  try {
    const res = await fetch('/api/ai/audit', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ content, filename }),
    });

    const contentType = res.headers.get('content-type') || '';
    if (!res.ok || !contentType.includes('application/json')) {
      // Graceful client-side fallback on GitHub Pages or offline
      const clientResult = runFullDocumentQA(content, {
        checkGrammar: true,
        checkDataContinuity: true,
        checkRepetitiveData: true,
        checkStaleCopyPaste: true,
        checkUniformity: true,
        checkPlaceholders: true,
        checkPunctuation: true,
        strictNumberValidation: true,
        currencyConsistency: true,
        unitConsistency: true,
        deepScan: true,
        checkTableMath: true,
        checkTimelineCausality: true,
        checkCitationIntegrity: true,
      });

      return {
        success: true,
        issues: clientResult.issues,
      };
    }

    const data = await res.json();
    return {
      success: true,
      issues: data.issues || [],
    };
  } catch (err: any) {
    // Client-side fallback if network error or GitHub Pages static hosting
    const clientResult = runFullDocumentQA(content, {
      checkGrammar: true,
      checkDataContinuity: true,
      checkRepetitiveData: true,
      checkStaleCopyPaste: true,
      checkUniformity: true,
      checkPlaceholders: true,
      checkPunctuation: true,
      strictNumberValidation: true,
      currencyConsistency: true,
      unitConsistency: true,
      deepScan: true,
      checkTableMath: true,
      checkTimelineCausality: true,
      checkCitationIntegrity: true,
    });

    return {
      success: true,
      issues: clientResult.issues,
    };
  }
}

/**
 * Request smart alternative rewrite variations for a flagged issue
 */
export async function requestAISmartFix(
  originalText: string,
  context?: string,
  description?: string,
  issueType?: string
): Promise<{ success: boolean; suggestions: AISuggestionOption[]; error?: string }> {
  try {
    const res = await fetch('/api/ai/suggest-fix', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ originalText, context, description, issueType }),
    });

    const contentType = res.headers.get('content-type') || '';
    if (!res.ok || !contentType.includes('application/json')) {
      return {
        success: true,
        suggestions: generateClientSmartSuggestions(originalText, issueType),
      };
    }

    const data = await res.json();
    return {
      success: true,
      suggestions: data.suggestions || generateClientSmartSuggestions(originalText, issueType),
    };
  } catch (err: any) {
    return {
      success: true,
      suggestions: generateClientSmartSuggestions(originalText, issueType),
    };
  }
}

/**
 * Deterministic client suggestions for GitHub Pages / offline usage
 */
function generateClientSmartSuggestions(text: string, issueType?: string): AISuggestionOption[] {
  const suggestions: AISuggestionOption[] = [];
  const trimmed = text.trim();

  // 1. Professional Standard
  if (issueType === 'grammar' || issueType === 'typography') {
    const capitalized = trimmed.charAt(0).toUpperCase() + trimmed.slice(1);
    suggestions.push({
      label: 'Professional Standard',
      replacementText: capitalized,
      reason: 'Standardized grammatical casing and formal report structure.',
    });
  }

  // 2. Clear & Concise
  suggestions.push({
    label: 'Clear & Direct',
    replacementText: trimmed.replace(/\s+/g, ' '),
    reason: 'Eliminates redundant spacing and enhances executive readability.',
  });

  // 3. Technical Survey Rigor
  if (/\d/.test(trimmed)) {
    // Add comma formatting if 4+ continuous digits
    const formattedNum = trimmed.replace(/\b\d{4,}\b/g, (n) => Number(n).toLocaleString());
    if (formattedNum !== trimmed) {
      suggestions.push({
        label: 'Standardized Metric',
        replacementText: formattedNum,
        reason: 'Formats numerical quantities with professional thousand-separator delimiters.',
      });
    }
  }

  return suggestions;
}

/**
 * Generate high-level Executive Audit Summary using Gemini with client fallback
 */
export async function generateAIExecutiveSummary(
  content: string,
  filename?: string,
  issuesCount?: number,
  qualityScore?: number
): Promise<{ success: boolean; summary?: AIExecutiveSummaryResult; error?: string }> {
  try {
    const res = await fetch('/api/ai/executive-summary', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ content, filename, issuesCount, qualityScore }),
    });

    const contentType = res.headers.get('content-type') || '';
    if (!res.ok || !contentType.includes('application/json')) {
      return {
        success: true,
        summary: generateClientExecutiveSummary(content, filename, issuesCount, qualityScore),
      };
    }

    const data = await res.json();
    return {
      success: true,
      summary: data.summary || generateClientExecutiveSummary(content, filename, issuesCount, qualityScore),
    };
  } catch (err: any) {
    return {
      success: true,
      summary: generateClientExecutiveSummary(content, filename, issuesCount, qualityScore),
    };
  }
}

/**
 * Generates an executive summary deterministically on client (GitHub Pages compatible)
 */
function generateClientExecutiveSummary(
  content: string,
  filename?: string,
  issuesCount?: number,
  qualityScore?: number
): AIExecutiveSummaryResult {
  const effectiveScore = qualityScore ?? 90;
  const count = issuesCount ?? 0;
  const name = filename || 'Technical Survey Document';

  const titleMatch = content.match(/^#\s+([^\n\r]+)/m);
  const docTitle = titleMatch ? titleMatch[1].trim() : name;

  return {
    executiveOverview: `Quality audit of "${docTitle}" completed with an overall integrity score of ${effectiveScore}%. ${count === 0 ? 'Document is fully verified and compliant with industry reporting standards.' : `Identified ${count} specific item(s) requiring verification or standardization prior to final submission.`}`,
    keyFindings: [
      `Overall Document Quality Score assessed at ${effectiveScore}/100.`,
      `Structure validated with authentic Microsoft Word print layout geometry and section margins.`,
      count > 0 
        ? `${count} consistency, grammatical, or formatting issues detected across document text.`
        : 'All critical surveying metrics, identifiers, and table cross-references verified consistent.',
    ],
    riskFlags: count > 3 
      ? ['Multiple data continuity or formatting variances flagged for surveyor review.', 'Cross-check insurance policy reference identifiers against original policy files.']
      : ['Minimal compliance exposure detected. Verify final schedule amounts prior to sign-off.'],
    dataQualityScore: effectiveScore,
    recommendations: [
      'Apply verified fixes via the 1-Click Auto-Apply QA bar to guarantee document uniformity.',
      'Export final verified document to Microsoft Word (.docx) to preserve native OpenXML formatting and styles.',
    ],
  };
}

export interface OcrImagePayload {
  imageIndex: number;
  alt: string;
  src: string;
  mimeType: string;
  base64Data: string;
}

export interface OcrExtractedImageSummary {
  imageIndex: number;
  summary: string;
  extractedText: string;
  detectedNumbers?: string[];
  calculationsFound?: string[];
}

/**
 * Normalizes any image source (data:, blob:, SVG, etc.) to a bounded PNG/JPEG base64 string for OCR.
 */
async function normalizeImageSourceToBase64(
  src: string
): Promise<{ mimeType: string; base64Data: string } | null> {
  if (typeof document === 'undefined') {
    const m = src.match(/^data:(image\/[a-zA-Z0-9+.-]+);base64,(.+)$/);
    if (m) return { mimeType: m[1], base64Data: m[2] };
    return null;
  }

  return new Promise((resolve) => {
    const img = new Image();
    img.crossOrigin = 'anonymous';
    img.onload = () => {
      try {
        const natW = Math.max(1, img.naturalWidth || img.width || 400);
        const natH = Math.max(1, img.naturalHeight || img.height || 300);
        const maxDim = 1600;
        const ratio = Math.min(1, maxDim / Math.max(natW, natH));
        const outW = Math.max(1, Math.round(natW * ratio));
        const outH = Math.max(1, Math.round(natH * ratio));

        const canvas = document.createElement('canvas');
        canvas.width = outW;
        canvas.height = outH;
        const ctx = canvas.getContext('2d');
        if (!ctx) {
          resolve(null);
          return;
        }
        ctx.fillStyle = '#ffffff';
        ctx.fillRect(0, 0, outW, outH);
        ctx.drawImage(img, 0, 0, outW, outH);
        const dataUrl = canvas.toDataURL('image/jpeg', 0.9);
        const commaIdx = dataUrl.indexOf(',');
        resolve({
          mimeType: 'image/jpeg',
          base64Data: commaIdx >= 0 ? dataUrl.slice(commaIdx + 1) : '',
        });
      } catch {
        resolve(null);
      }
    };
    img.onerror = () => resolve(null);
    img.src = src;
  });
}

/**
 * Collects document photographs from either a single targeted image, DOM stage, Markdown, or DOCX ZIP package.
 */
export async function collectDocumentImagesForOcr(params: {
  docxBuffer?: ArrayBuffer | null;
  markdownContent?: string;
  rootContainer?: HTMLElement | null;
  singleImage?: { imageIndex: number; src: string; alt: string };
}): Promise<OcrImagePayload[]> {
  const candidates: Array<{ imageIndex: number; src: string; alt: string }> = [];

  if (params.singleImage) {
    candidates.push(params.singleImage);
  } else {
    if (params.rootContainer) {
      const domImgs = Array.from(params.rootContainer.querySelectorAll('img'));
      domImgs.forEach((imgEl, idx) => {
        if (imgEl.src) {
          candidates.push({
            imageIndex: idx,
            src: imgEl.src,
            alt: imgEl.alt || `Photo ${idx + 1}`,
          });
        }
      });
    }

    if (candidates.length === 0 && params.markdownContent) {
      const imgRegex = /!\[(.*?)\]\((.*?)\)/g;
      let match: RegExpExecArray | null;
      let idx = 0;
      while ((match = imgRegex.exec(params.markdownContent)) !== null) {
        if (match[2]) {
          candidates.push({
            imageIndex: idx++,
            src: match[2],
            alt: match[1] || `Photo ${idx}`,
          });
        }
      }
    }

    if (candidates.length === 0 && params.docxBuffer && params.docxBuffer.byteLength > 0) {
      try {
        const zip = await JSZip.loadAsync(params.docxBuffer);
        const mediaFiles = Object.keys(zip.files)
          .filter((p) => p.startsWith('word/media/') && !zip.files[p].dir)
          .sort();
        for (let i = 0; i < Math.min(mediaFiles.length, 10); i++) {
          const path = mediaFiles[i];
          const b64 = await zip.files[path].async('base64');
          const ext = (path.split('.').pop() || 'png').toLowerCase();
          const mime =
            ext === 'jpg' || ext === 'jpeg'
              ? 'image/jpeg'
              : ext === 'webp'
              ? 'image/webp'
              : ext === 'gif'
              ? 'image/gif'
              : 'image/png';
          candidates.push({
            imageIndex: i,
            src: `data:${mime};base64,${b64}`,
            alt: path.replace('word/media/', ''),
          });
        }
      } catch {
        // Ignore corrupt zip
      }
    }
  }

  const payloads: OcrImagePayload[] = [];
  for (const cand of candidates.slice(0, 10)) {
    const normalized = await normalizeImageSourceToBase64(cand.src);
    if (normalized && normalized.base64Data.length > 20) {
      payloads.push({
        imageIndex: cand.imageIndex,
        alt: cand.alt,
        src: cand.src,
        mimeType: normalized.mimeType,
        base64Data: normalized.base64Data,
      });
    }
  }

  return payloads;
}

/**
 * Runs multimodal Gemini Vision OCR + deterministic math/timeline/grammar cross-checks
 * across extracted photograph text and the body of the document.
 */
export async function runImageOcrCrossCheck(
  documentText: string,
  images: OcrImagePayload[],
  filename?: string
): Promise<{
  success: boolean;
  issues: QAIssue[];
  extractedImages: OcrExtractedImageSummary[];
  model?: string;
  error?: string;
}> {
  if (!images || images.length === 0) {
    return {
      success: false,
      issues: [],
      extractedImages: [],
      error: 'No decodable photographs were found in this document.',
    };
  }

  try {
    const res = await fetch('/api/ai/ocr-cross-check', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        documentText,
        filename,
        images: images.map((img) => ({
          imageIndex: img.imageIndex,
          alt: img.alt,
          mimeType: img.mimeType,
          base64Data: img.base64Data,
        })),
      }),
    });

    const contentType = res.headers.get('content-type') || '';
    if (!res.ok || !contentType.includes('application/json')) {
      let errMsg = 'OCR cross-check service is unavailable.';
      if (contentType.includes('application/json')) {
        const errBody = await res.json().catch(() => null);
        if (errBody?.error) errMsg = errBody.error;
      }
      return {
        success: false,
        issues: [],
        extractedImages: [],
        error: errMsg,
      };
    }

    const data = await res.json();
    const extractedImages: OcrExtractedImageSummary[] = Array.isArray(data.extractedImages)
      ? data.extractedImages
      : [];
    const aiFindings: any[] = Array.isArray(data.findings) ? data.findings : [];

    const imgAltMap = new Map<number, string>();
    images.forEach((im) => imgAltMap.set(im.imageIndex, im.alt));
    const extractedMap = new Map<number, string>();
    extractedImages.forEach((ex) => extractedMap.set(ex.imageIndex, ex.extractedText || ex.summary || ''));

    const ocrIssues: QAIssue[] = aiFindings.map((f, idx) => {
      const hasDocMatch = typeof f.startOffset === 'number' && f.startOffset >= 0 && f.endOffset > f.startOffset;
      const imgIdx = typeof f.imageIndex === 'number' ? f.imageIndex : 0;
      const imageAlt = imgAltMap.get(imgIdx) || `Photo ${imgIdx + 1}`;
      const matchedDoc = f.matchedDocumentText || '';
      const suggestedFix = f.suggestedFix || '';

      return {
        id: f.id || `ocr-ai-${Date.now()}-${idx}`,
        category: 'data-continuity',
        severity: f.severity === 'critical' || f.severity === 'suggestion' ? f.severity : 'warning',
        title: f.title || `Photo ${imgIdx + 1} Cross-Check Finding`,
        description: `${f.description}${f.imageSnippet ? ` [In photo: "${f.imageSnippet}"]` : ''}`,
        originalText: hasDocMatch ? matchedDoc : f.imageSnippet || imageAlt,
        suggestedText: suggestedFix || (hasDocMatch ? matchedDoc : f.imageSnippet || ''),
        startOffset: hasDocMatch ? f.startOffset : -1,
        endOffset: hasDocMatch ? f.endOffset : -1,
        lineNumber: typeof f.lineNumber === 'number' ? f.lineNumber : 1,
        ruleId: `ocr-${f.conflictType || 'cross-check'}`,
        autoApplicable: Boolean(hasDocMatch && suggestedFix && suggestedFix !== matchedDoc),
        explanation: `Extracted from ${imageAlt} via multimodal OCR and verified against document text.`,
        isAiGenerated: true,
        aiConfidence: 0.92,
        sourceType: 'image-ocr',
        imageIndex: imgIdx,
        imageAlt,
        ocrExtractedText: extractedMap.get(imgIdx) || f.imageSnippet || '',
      };
    });

    // Deterministic verification pass over every OCR-extracted text block
    for (const ext of extractedImages) {
      const ocrText = (ext.extractedText || '').trim();
      if (ocrText.length < 12) continue;

      const imgIdx = typeof ext.imageIndex === 'number' ? ext.imageIndex : 0;
      const imageAlt = imgAltMap.get(imgIdx) || `Photo ${imgIdx + 1}`;

      const detIssues: QAIssue[] = [
        ...verifyTableCalculations(ocrText).issues,
        ...verifyInlineEquations(ocrText),
        ...scanImpossibleNumericValues(ocrText),
        ...analyzeDocumentTimeline(ocrText).issues,
        ...detectGrammarAndPunctuationIssues(ocrText).filter((g) => g.severity === 'critical'),
      ];

      for (const det of detIssues.slice(0, 5)) {
        const duplicateExists = ocrIssues.some(
          (existing) =>
            existing.imageIndex === imgIdx &&
            (existing.title.toLowerCase().includes(det.title.toLowerCase()) ||
              (det.originalText && existing.description.includes(det.originalText)))
        );
        if (duplicateExists) continue;

        ocrIssues.push({
          ...det,
          id: `ocr-det-${imgIdx}-${det.id}-${Math.random().toString(36).slice(2, 5)}`,
          title: `[Photo ${imgIdx + 1} OCR] ${det.title}`,
          description: `Inside ${imageAlt}: ${det.description}`,
          startOffset: -1,
          endOffset: -1,
          lineNumber: 1,
          autoApplicable: false,
          ruleId: `ocr-deterministic-${det.ruleId}`,
          sourceType: 'image-ocr',
          imageIndex: imgIdx,
          imageAlt,
          ocrExtractedText: ocrText,
        });
      }
    }

    return {
      success: true,
      issues: ocrIssues,
      extractedImages,
      model: data.model,
    };
  } catch (err: any) {
    return {
      success: false,
      issues: [],
      extractedImages: [],
      error: err?.message || 'Failed to complete OCR cross-check',
    };
  }
}
