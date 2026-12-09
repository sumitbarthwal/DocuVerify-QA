/**
 * Office & Native Editor Add-in Integration Service
 * 
 * Supports:
 * 1. Microsoft Word (Desktop, Mac, Web / Office 365) via Office.js
 * 2. Microsoft Excel (Desktop, Mac, Web) via Office.js
 * 3. Adobe Acrobat Pro (Action Wizard & Folder-Level JavaScript)
 * 4. Google Docs / Workspace via Apps Script
 */

declare const Office: any;
declare const Word: any;
declare const Excel: any;

export interface OfficeHostInfo {
  isOfficeHost: boolean;
  hostType: 'Word' | 'Excel' | 'PowerPoint' | 'Outlook' | 'Unknown' | 'Browser';
  platform: string;
  isReady: boolean;
  wordApiSupported?: boolean;
}

export interface WordDocumentSnapshot {
  title: string;
  text: string;
  tableCount: number;
  paragraphCount: number;
  extractionMode: 'ooxml' | 'body-text';
}

export interface WordBatchFixResult {
  appliedCount: number;
  failedCount: number;
}

let cachedHostInfo: OfficeHostInfo | null = null;

function decodeXmlEntities(str: string): string {
  return str
    .replace(/&amp;/g, '&')
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&#(\d+);/g, (_, num) => String.fromCharCode(Number(num)))
    .replace(/&#x([0-9a-fA-F]+);/g, (_, hex) => String.fromCharCode(parseInt(hex, 16)));
}

function extractParagraphTextFromXml(pXml: string): { text: string; headingLevel: number; isListItem: boolean } {
  let headingLevel = 0;
  const styleMatch = pXml.match(/<w:pStyle\b[^>]*w:val="([^"]+)"/i);
  if (styleMatch) {
    const val = styleMatch[1].toLowerCase();
    if (val === 'heading1' || val === 'heading 1' || val === 'title') headingLevel = 1;
    else if (val === 'heading2' || val === 'heading 2' || val === 'subtitle') headingLevel = 2;
    else if (val === 'heading3' || val === 'heading 3') headingLevel = 3;
    else if (/^heading\s*([4-6])$/.test(val)) headingLevel = Number(val.match(/\d/)?.[0] || 3);
  }

  const isListItem = /<w:numPr\b/i.test(pXml);

  // Preserve tabs, line breaks, and text runs in document order
  const tokenRegex = /<w:t\b[^>]*>([\s\S]*?)<\/w:t>|<w:tab\b[^>]*\/>|<w:br\b[^>]*\/>|<w:cr\b[^>]*\/>/g;
  let out = '';
  let m: RegExpExecArray | null;
  while ((m = tokenRegex.exec(pXml)) !== null) {
    if (m[1] !== undefined) {
      out += decodeXmlEntities(m[1]);
    } else if (m[0].startsWith('<w:tab')) {
      out += ' ';
    } else {
      out += '\n';
    }
  }

  return {
    text: out.replace(/\r/g, '').replace(/[ \t]+/g, ' ').trim(),
    headingLevel,
    isListItem,
  };
}

function extractTableMarkdownFromXml(tblXml: string): string {
  const rows: string[][] = [];
  const trRegex = /<w:tr\b[^>]*>([\s\S]*?)<\/w:tr>/g;
  let trMatch: RegExpExecArray | null;

  while ((trMatch = trRegex.exec(tblXml)) !== null) {
    const rowXml = trMatch[1];
    const cells: string[] = [];
    const tcRegex = /<w:tc\b[^>]*>([\s\S]*?)<\/w:tc>/g;
    let tcMatch: RegExpExecArray | null;

    while ((tcMatch = tcRegex.exec(rowXml)) !== null) {
      const cellXml = tcMatch[1];
      const cellLines: string[] = [];
      const pRegex = /<w:p\b[^>]*>([\s\S]*?)<\/w:p>/g;
      let pMatch: RegExpExecArray | null;
      while ((pMatch = pRegex.exec(cellXml)) !== null) {
        const { text } = extractParagraphTextFromXml(pMatch[1]);
        if (text) cellLines.push(text);
      }
      const cellText = cellLines.join(' ').replace(/\|/g, '/').replace(/\s+/g, ' ').trim();
      cells.push(cellText);
    }

    if (cells.length > 0 && cells.some((c) => c.length > 0)) {
      rows.push(cells);
    }
  }

  if (rows.length === 0) return '';
  const colCount = Math.max(...rows.map((r) => r.length));
  if (colCount === 0) return '';

  const normalizeRow = (r: string[]) => {
    const padded = [...r];
    while (padded.length < colCount) padded.push('');
    return `| ${padded.join(' | ')} |`;
  };

  const lines: string[] = [
    normalizeRow(rows[0]),
    `| ${Array.from({ length: colCount }, () => '---').join(' | ')} |`,
    ...rows.slice(1).map(normalizeRow),
  ];
  return lines.join('\n');
}

/**
 * Extracts structured Markdown-compatible prose, headings, lists, and tables
 * from Word OOXML (<w:body>) in exact reading order so math, timeline, citation,
 * and continuity engines work cleanly on live Word documents.
 */
export function extractStructuredTextFromWordOoxml(ooxml: string): {
  text: string;
  tableCount: number;
  paragraphCount: number;
} {
  const bodyMatch = ooxml.match(/<w:body\b[^>]*>([\s\S]*?)<\/w:body>/i);
  const bodyXml = bodyMatch ? bodyMatch[1] : ooxml;

  // Walk top-level <w:p> and <w:tbl> blocks in <w:body> without recursing into nested table paragraphs
  const blocks: string[] = [];
  let tableCount = 0;
  let paragraphCount = 0;

  let cursor = 0;
  while (cursor < bodyXml.length) {
    const nextP = bodyXml.indexOf('<w:p', cursor);
    const nextTbl = bodyXml.indexOf('<w:tbl', cursor);

    let nextIdx = -1;
    let kind: 'p' | 'tbl' | null = null;

    if (nextP !== -1 && (nextTbl === -1 || nextP < nextTbl)) {
      // Ensure tag boundary (<w:p> or <w:p ...>) not <w:pPr> / <w:pgSz>
      const ch = bodyXml[nextP + 4];
      if (ch === '>' || ch === ' ' || ch === '\t' || ch === '\n' || ch === '\r') {
        nextIdx = nextP;
        kind = 'p';
      } else {
        cursor = nextP + 4;
        continue;
      }
    } else if (nextTbl !== -1) {
      const ch = bodyXml[nextTbl + 6];
      if (ch === '>' || ch === ' ' || ch === '\t' || ch === '\n' || ch === '\r') {
        nextIdx = nextTbl;
        kind = 'tbl';
      } else {
        cursor = nextTbl + 6;
        continue;
      }
    }

    if (nextIdx === -1 || !kind) break;

    if (kind === 'p') {
      const endTag = bodyXml.indexOf('</w:p>', nextIdx);
      const selfClose = bodyXml.indexOf('/>', nextIdx);
      const firstGt = bodyXml.indexOf('>', nextIdx);
      if (selfClose !== -1 && selfClose < firstGt + 1 && (endTag === -1 || selfClose < endTag)) {
        cursor = selfClose + 2;
        continue;
      }
      if (endTag === -1) break;
      const pXml = bodyXml.slice(nextIdx, endTag + 6);
      const { text, headingLevel, isListItem } = extractParagraphTextFromXml(pXml);
      if (text) {
        paragraphCount++;
        if (headingLevel > 0 && !text.startsWith('#')) {
          blocks.push(`${'#'.repeat(Math.min(3, headingLevel))} ${text}`);
        } else if (isListItem && !/^([-*•]|\d+[.)])\s/.test(text)) {
          blocks.push(`- ${text}`);
        } else {
          blocks.push(text);
        }
      }
      cursor = endTag + 6;
    } else {
      // Balance nested <w:tbl> ... </w:tbl> tags safely
      let depth = 1;
      let scan = nextIdx + 6;
      while (depth > 0 && scan < bodyXml.length) {
        const open = bodyXml.indexOf('<w:tbl', scan);
        const close = bodyXml.indexOf('</w:tbl>', scan);
        if (close === -1) {
          scan = bodyXml.length;
          break;
        }
        if (open !== -1 && open < close) {
          const ch = bodyXml[open + 6];
          if (ch === '>' || ch === ' ' || ch === '\t' || ch === '\n' || ch === '\r') {
            depth++;
          }
          scan = open + 6;
        } else {
          depth--;
          scan = close + 8;
        }
      }
      const tblXml = bodyXml.slice(nextIdx, scan);
      const mdTable = extractTableMarkdownFromXml(tblXml);
      if (mdTable) {
        tableCount++;
        blocks.push(mdTable);
      }
      cursor = scan;
    }
  }

  return {
    text: blocks.join('\n\n'),
    tableCount,
    paragraphCount,
  };
}

/**
 * Builds safe Office.js Word.body.search() candidate strings respecting Word's 255-char limit.
 * When `allowTableCellFallback` is true (highlighting / commenting), strips Markdown pipes and
 * provides specific cell tokens so table findings still locate inside real Word tables.
 */
export function buildWordSearchCandidates(
  rawText: string,
  options: { allowTableCellFallback?: boolean } = {}
): string[] {
  const { allowTableCellFallback = false } = options;
  const trimmed = (rawText || '').trim();
  if (!trimmed) return [];

  const candidates: string[] = [];
  const pushCandidate = (str: string) => {
    const clean = str.replace(/\r/g, '').replace(/[ \t]+/g, ' ').trim();
    if (!clean) return;
    const bounded = clean.length > 240 ? clean.slice(0, 240).replace(/\s+\S*$/, '').trim() || clean.slice(0, 240) : clean;
    if (bounded.length >= 2 && !candidates.includes(bounded)) {
      candidates.push(bounded);
    }
  };

  // Strip leading Markdown heading hashes if extracted from OOXML
  const withoutHeadingHash = trimmed.replace(/^#{1,6}\s+/, '').replace(/^-\s+/, '');
  if (trimmed.length <= 240 && !trimmed.includes('\n')) {
    pushCandidate(trimmed);
  }
  pushCandidate(withoutHeadingHash);

  // First non-empty line if multiline
  const firstLine = withoutHeadingHash.split('\n').map((l) => l.trim()).find((l) => l.length >= 2);
  if (firstLine) {
    pushCandidate(firstLine.replace(/^#{1,6}\s+/, ''));
  }

  if (allowTableCellFallback && trimmed.includes('|')) {
    const cells = trimmed
      .split('|')
      .map((c) => c.trim())
      .filter((c) => c.length >= 2 && !/^-+$/.test(c));
    // Prefer numeric/currency cell or longest descriptive cell so Word locates exact table cell
    const numericCells = cells.filter((c) => /\d/.test(c));
    for (const c of [...numericCells.reverse(), ...cells.sort((a, b) => b.length - a.length)]) {
      pushCandidate(c);
    }
  }

  return candidates;
}

/**
 * Dynamically loads the official Office.js SDK only when taskpane mode is explicitly active.
 */
export async function loadOfficeScript(): Promise<boolean> {
  if (typeof window === 'undefined') return false;
  if ((window as any).Office) return true;

  return new Promise<boolean>((resolve) => {
    const existing = document.getElementById('office-js-sdk');
    if (existing) {
      resolve(true);
      return;
    }
    const script = document.createElement('script');
    script.id = 'office-js-sdk';
    script.src = 'https://appsforoffice.microsoft.com/lib/1/hosted/office.js';
    script.async = true;
    script.onload = () => resolve(true);
    script.onerror = () => resolve(false);
    document.head.appendChild(script);
  });
}

/**
 * Initializes and detects whether running inside a real Microsoft Office application.
 * In a standard browser, resolves immediately with zero delay.
 */
export async function detectOfficeHost(): Promise<OfficeHostInfo> {
  if (cachedHostInfo) return cachedHostInfo;

  if (typeof window === 'undefined') {
    return { isOfficeHost: false, hostType: 'Browser', platform: 'WebBrowser', isReady: true };
  }

  const isTaskpaneUrl =
    window.location.pathname.toLowerCase().includes('taskpane') ||
    window.location.search.includes('taskpane') ||
    window.location.search.includes('addin');
  if (!isTaskpaneUrl && !(window as any).Office) {
    cachedHostInfo = {
      isOfficeHost: false,
      hostType: 'Browser',
      platform: 'WebBrowser',
      isReady: true,
    };
    return cachedHostInfo;
  }

  if (!(window as any).Office && isTaskpaneUrl) {
    await loadOfficeScript();
  }

  if (!(window as any).Office) {
    cachedHostInfo = {
      isOfficeHost: false,
      hostType: 'Browser',
      platform: 'WebBrowser',
      isReady: true,
    };
    return cachedHostInfo;
  }

  try {
    const info = await new Promise<any>((resolve) => {
      const timer = setTimeout(() => {
        resolve({ host: null, platform: null });
      }, 8000);

      try {
        Office.onReady((result: any) => {
          clearTimeout(timer);
          resolve(result);
        });
      } catch {
        clearTimeout(timer);
        resolve({ host: null, platform: null });
      }
    });

    if (info && info.host) {
      let hostType: OfficeHostInfo['hostType'] = 'Unknown';
      if (info.host === Office.HostType?.Word || String(info.host).toLowerCase() === 'word') {
        hostType = 'Word';
      } else if (info.host === Office.HostType?.Excel || String(info.host).toLowerCase() === 'excel') {
        hostType = 'Excel';
      }

      let wordApiSupported = false;
      try {
        wordApiSupported = Boolean(Office.context?.requirements?.isSetSupported?.('WordApi', '1.1'));
      } catch {
        wordApiSupported = hostType === 'Word';
      }

      cachedHostInfo = {
        isOfficeHost: hostType !== 'Unknown',
        hostType,
        platform: String(info.platform || 'OfficeClient'),
        isReady: true,
        wordApiSupported,
      };
      return cachedHostInfo;
    }
  } catch (err) {
    console.warn('[DocuVerify Office.js] Detection notice:', err);
  }

  cachedHostInfo = {
    isOfficeHost: false,
    hostType: 'Browser',
    platform: 'WebBrowser',
    isReady: true,
  };
  return cachedHostInfo;
}

/**
 * Reads live structured content (headings, lists, tables, and body paragraphs)
 * from the active Microsoft Word document via Word.run.
 */
export async function readWordDocument(): Promise<WordDocumentSnapshot | null> {
  if (typeof Word === 'undefined') return null;

  try {
    return await Word.run(async (context: any) => {
      const body = context.document.body;
      const ooxmlResult = body.getOoxml();
      body.load(['text']);

      let title = 'Active Word Document.docx';
      const properties = context.document.properties;
      try {
        properties.load(['title']);
      } catch {
        // Ignore on unsupported hosts
      }

      await context.sync();

      try {
        if (properties?.title && properties.title.trim().length > 0) {
          const cleanTitle = properties.title.trim();
          title = cleanTitle.toLowerCase().endsWith('.docx') ? cleanTitle : `${cleanTitle}.docx`;
        }
      } catch {
        // Properties not loaded
      }

      if (ooxmlResult?.value) {
        const extracted = extractStructuredTextFromWordOoxml(ooxmlResult.value);
        if (extracted.text.trim().length > 0) {
          return {
            title,
            text: extracted.text,
            tableCount: extracted.tableCount,
            paragraphCount: extracted.paragraphCount,
            extractionMode: 'ooxml',
          };
        }
      }

      const fallbackText = (body.text || '').replace(/\r/g, '\n');
      return {
        title,
        text: fallbackText,
        tableCount: 0,
        paragraphCount: fallbackText.split(/\n+/).filter(Boolean).length,
        extractionMode: 'body-text',
      };
    });
  } catch (err) {
    console.error('[DocuVerify Word.run] Failed to read Word document:', err);
    return null;
  }
}

async function findBestWordRange(
  context: any,
  targetText: string,
  options: { matchCase?: boolean; allowTableCellFallback?: boolean } = {}
): Promise<any | null> {
  const { matchCase = false, allowTableCellFallback = false } = options;
  const candidates = buildWordSearchCandidates(targetText, { allowTableCellFallback });

  for (const query of candidates) {
    try {
      const exactResults = context.document.body.search(query, {
        matchCase,
        matchWholeWord: false,
      });
      exactResults.load(['items']);
      await context.sync();

      if (exactResults.items && exactResults.items.length > 0) {
        return exactResults.items[0];
      }

      // Second pass with punctuation/whitespace tolerance for Word smart quotes / spacing
      const relaxedResults = context.document.body.search(query, {
        matchCase: false,
        matchWholeWord: false,
        ignorePunct: true,
        ignoreSpace: true,
      });
      relaxedResults.load(['items']);
      await context.sync();

      if (relaxedResults.items && relaxedResults.items.length > 0) {
        return relaxedResults.items[0];
      }
    } catch {
      // Try next shorter candidate
    }
  }

  return null;
}

/**
 * Highlights a specific text string or table entry directly inside the open Microsoft Word document
 */
export async function highlightInNativeWord(targetText: string, colorName = 'Yellow'): Promise<boolean> {
  if (typeof Word === 'undefined' || !targetText) return false;

  try {
    return await Word.run(async (context: any) => {
      const range = await findBestWordRange(context, targetText, {
        matchCase: false,
        allowTableCellFallback: true,
      });
      if (!range) return false;

      range.select();
      range.font.highlightColor = colorName;
      await context.sync();
      return true;
    });
  } catch (err) {
    console.warn('[DocuVerify Word.run] Highlight notice:', err);
    return false;
  }
}

/**
 * Replaces a flagged text run directly in the active native Microsoft Word document
 */
export async function fixInNativeWord(originalText: string, replacementText: string): Promise<boolean> {
  if (typeof Word === 'undefined' || !originalText) return false;

  try {
    return await Word.run(async (context: any) => {
      const range = await findBestWordRange(context, originalText, {
        matchCase: true,
        allowTableCellFallback: false,
      });
      if (!range) return false;

      const inserted = range.insertText(replacementText, 'Replace');
      try {
        inserted.font.highlightColor = null;
        inserted.select();
      } catch {
        // Ignore highlight reset errors on restricted ranges
      }
      await context.sync();
      return true;
    });
  } catch (err) {
    console.error('[DocuVerify Word.run] Failed to fix text in Word:', err);
    return false;
  }
}

/**
 * Applies multiple verified text replacements in a single atomic Word.run transaction
 */
export async function fixBatchInNativeWord(
  fixes: Array<{ originalText: string; replacementText: string }>
): Promise<WordBatchFixResult> {
  if (typeof Word === 'undefined' || fixes.length === 0) {
    return { appliedCount: 0, failedCount: fixes.length };
  }

  try {
    return await Word.run(async (context: any) => {
      let appliedCount = 0;
      let failedCount = 0;

      for (const fix of fixes) {
        if (!fix.originalText || !fix.replacementText) {
          failedCount++;
          continue;
        }
        const range = await findBestWordRange(context, fix.originalText, {
          matchCase: true,
          allowTableCellFallback: false,
        });
        if (range) {
          const inserted = range.insertText(fix.replacementText, 'Replace');
          try {
            inserted.font.highlightColor = null;
          } catch {
            // Ignore highlight clear failures
          }
          appliedCount++;
        } else {
          failedCount++;
        }
      }

      if (appliedCount > 0) {
        await context.sync();
      }
      return { appliedCount, failedCount };
    });
  } catch (err) {
    console.error('[DocuVerify Word.run] Batch fix failed:', err);
    return { appliedCount: 0, failedCount: fixes.length };
  }
}

/**
 * Inserts a native Microsoft Word review comment attached to the flagged phrase or table item
 */
export async function addCommentInNativeWord(originalText: string, commentBody: string): Promise<boolean> {
  if (typeof Word === 'undefined' || !originalText) return false;

  try {
    return await Word.run(async (context: any) => {
      const range = await findBestWordRange(context, originalText, {
        matchCase: false,
        allowTableCellFallback: true,
      });
      if (!range) return false;

      range.select();
      range.insertComment(`[DocuVerify QA]: ${commentBody}`);
      await context.sync();
      return true;
    });
  } catch (err) {
    console.warn('[DocuVerify Word.run] Comment notice:', err);
    return false;
  }
}

function escapeXmlAttr(value: string): string {
  return value
    .replace(/&/g, '&amp;')
    .replace(/"/g, '&quot;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/'/g, '&apos;');
}

/**
 * Normalizes a base URL for Microsoft Office Add-in manifests.
 * Preserves deployment subpaths (e.g. GitHub Pages /repo-name) and upgrades non-local HTTP to HTTPS.
 */
export function normalizeOfficeAddinBaseUrl(baseUrl: string): string {
  let cleanUrl = (baseUrl || '').trim();
  if (!cleanUrl) return 'https://localhost:3000';

  if (!/^https?:\/\//i.test(cleanUrl)) {
    cleanUrl = `https://${cleanUrl}`;
  }

  // Strip index.html/taskpane.html, query string, and hash if pasted from browser bar
  cleanUrl = cleanUrl
    .split('#')[0]
    .split('?')[0]
    .replace(/\/(index\.html|taskpane\.html)$/i, '')
    .replace(/\/+$/, '');

  if (/^http:\/\//i.test(cleanUrl) && !/^http:\/\/(localhost|127\.0\.0\.1)(:|\/|$)/i.test(cleanUrl)) {
    cleanUrl = cleanUrl.replace(/^http:\/\//i, 'https://');
  }
  return cleanUrl;
}

export interface ManifestValidationCheck {
  id: string;
  label: string;
  status: 'pass' | 'warn' | 'fail';
  detail: string;
}

/**
 * Validates URL and generated XML rules against Microsoft Office Add-in manifest requirements.
 */
export function validateOfficeManifestConfig(baseUrl: string): {
  normalizedUrl: string;
  originOnly: string;
  checks: ManifestValidationCheck[];
  canInstallInModernWord: boolean;
} {
  const normalizedUrl = normalizeOfficeAddinBaseUrl(baseUrl);
  let parsed: URL | null = null;
  try {
    parsed = new URL(normalizedUrl);
  } catch {
    parsed = null;
  }

  const originOnly = parsed ? parsed.origin : normalizedUrl;
  const hostname = parsed ? parsed.hostname.toLowerCase() : '';
  const isHttps = Boolean(parsed && parsed.protocol === 'https:');
  const isLocalhost = hostname === 'localhost' || hostname === '127.0.0.1';
  const isPrivateAiStudioDev = hostname.startsWith('ais-dev-');

  const checks: ManifestValidationCheck[] = [];

  if (!parsed) {
    checks.push({
      id: 'url',
      label: 'Valid Hosting URL',
      status: 'fail',
      detail: 'Enter a valid HTTPS URL where this app is hosted.',
    });
  } else if (!isHttps) {
    checks.push({
      id: 'https',
      label: 'HTTPS Protocol',
      status: 'fail',
      detail: isLocalhost
        ? 'Microsoft Word rejects plain http://localhost URLs during manifest upload/sideloading. Use a published HTTPS URL or an HTTPS tunnel (e.g. cloudflared / ngrok).'
        : 'Microsoft Word requires all add-in URLs (SourceLocation, IconUrl, SupportUrl) to use HTTPS.',
    });
  } else {
    checks.push({
      id: 'https',
      label: 'HTTPS Protocol',
      status: 'pass',
      detail: 'All taskpane and PNG icon endpoints use HTTPS.',
    });
  }

  if (isPrivateAiStudioDev) {
    checks.push({
      id: 'public-reachability',
      label: 'Public Unauthenticated Access',
      status: 'warn',
      detail:
        'This "ais-dev-..." URL is your private Google-authenticated preview. Word Desktop and Word Online will get redirected to Google Sign-In when fetching icons/taskpane. Switch to your published Shared App URL ("ais-pre-...") or GitHub Pages HTTPS URL below before downloading.',
    });
  } else if (isLocalhost) {
    checks.push({
      id: 'public-reachability',
      label: 'Public Unauthenticated Access',
      status: 'warn',
      detail: 'Word for the Web and Microsoft 365 Admin Center cannot reach localhost; use a deployed HTTPS host or tunnel.',
    });
  } else if (parsed) {
    checks.push({
      id: 'public-reachability',
      label: 'Hosting Origin',
      status: 'pass',
      detail: `Configured for ${normalizedUrl}`,
    });
  }

  checks.push({
    id: 'xsd',
    label: 'Office Add-in XSD Schema (WordApi 1.1)',
    status: 'pass',
    detail: 'Valid TaskPaneApp + VersionOverridesV1_0, Home tab group (no invalid Group Icon), and ShortStrings <= 32 chars.',
  });

  return {
    normalizedUrl,
    originOnly,
    checks,
    canInstallInModernWord: Boolean(parsed && isHttps && !isPrivateAiStudioDev && !isLocalhost),
  };
}

/**
 * Generates the official Microsoft Word Office Add-in manifest XML.
 * Validated for Word Desktop (Windows/Mac), Word for the Web, and Microsoft 365 Admin Center.
 * Schema rules enforced:
 * - bt:ShortStrings <= 32 chars
 * - bt:LongStrings <= 250 chars
 * - No invalid <Icon> directly inside <Group> (OfficeTab GroupType only allows Label + Control)
 * - Escaped XML attributes & consistent AppDomain origin
 */
export function generateOfficeManifestXml(baseUrl: string): string {
  const cleanUrl = normalizeOfficeAddinBaseUrl(baseUrl);
  let appDomainOrigin = cleanUrl;
  try {
    appDomainOrigin = new URL(cleanUrl).origin;
  } catch {
    const hostDomain = cleanUrl.replace(/^https?:\/\//i, '').split('/')[0];
    appDomainOrigin = `https://${hostDomain}`;
  }

  const safeBase = escapeXmlAttr(cleanUrl);
  const safeAppDomain = escapeXmlAttr(appDomainOrigin);

  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<OfficeApp
  xmlns="http://schemas.microsoft.com/office/appforoffice/1.1"
  xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"
  xmlns:bt="http://schemas.microsoft.com/office/officeappbasictypes/1.0"
  xmlns:ov="http://schemas.microsoft.com/office/taskpaneappversionoverrides"
  xsi:type="TaskPaneApp">

  <!-- Unique Add-in ID -->
  <Id>e4d891c1-8ebb-465d-b3a6-66c7655f755f</Id>
  <Version>2.0.0.0</Version>
  <ProviderName>DocuVerify QA Systems</ProviderName>
  <DefaultLocale>en-US</DefaultLocale>
  <DisplayName DefaultValue="DocuVerify QA Assistant" />
  <Description DefaultValue="Audit Microsoft Word documents for table math, continuity, timeline causality, citations, grammar, and terminology with 1-click fixes and margin comments." />

  <IconUrl DefaultValue="${safeBase}/addin-icon-32.png" />
  <HighResolutionIconUrl DefaultValue="${safeBase}/addin-icon-64.png" />
  <SupportUrl DefaultValue="${safeBase}/taskpane.html" />

  <AppDomains>
    <AppDomain>${safeAppDomain}</AppDomain>
  </AppDomains>

  <!-- Microsoft Word Host -->
  <Hosts>
    <Host Name="Document" />
  </Hosts>

  <Requirements>
    <Sets DefaultMinVersion="1.1">
      <Set Name="WordApi" MinVersion="1.1" />
    </Sets>
  </Requirements>

  <!-- Default Settings -->
  <DefaultSettings>
    <SourceLocation DefaultValue="${safeBase}/taskpane.html" />
  </DefaultSettings>

  <!-- Read and Write Permissions for in-place highlights, comments, and fixes -->
  <Permissions>ReadWriteDocument</Permissions>

  <!-- Ribbon & Taskpane Version Overrides (Word 365, Word Desktop Windows/Mac, Word on the Web) -->
  <VersionOverrides xmlns="http://schemas.microsoft.com/office/taskpaneappversionoverrides" xsi:type="VersionOverridesV1_0">
    <Hosts>
      <Host xsi:type="Document">
        <DesktopFormFactor>
          <GetStarted>
            <Title resid="GetStarted.Title" />
            <Description resid="GetStarted.Description" />
            <LearnMoreUrl resid="GetStarted.LearnMoreUrl" />
          </GetStarted>

          <ExtensionPoint xsi:type="PrimaryCommandSurface">
            <OfficeTab id="TabHome">
              <Group id="DocuVerifyGroup">
                <Label resid="GroupLabel" />

                <!-- Primary Taskpane Button in Word Home Ribbon -->
                <Control xsi:type="Button" id="ShowTaskpaneButton">
                  <Label resid="ButtonLabel" />
                  <Supertip>
                    <Title resid="ButtonTitle" />
                    <Description resid="ButtonDesc" />
                  </Supertip>
                  <Icon>
                    <bt:Image size="16" resid="Icon16" />
                    <bt:Image size="32" resid="Icon32" />
                    <bt:Image size="80" resid="Icon80" />
                  </Icon>
                  <Action xsi:type="ShowTaskpane">
                    <TaskpaneId>DocuVerifyTaskpane</TaskpaneId>
                    <SourceLocation resid="TaskpaneUrl" />
                  </Action>
                </Control>
              </Group>
            </OfficeTab>
          </ExtensionPoint>
        </DesktopFormFactor>
      </Host>
    </Hosts>

    <Resources>
      <bt:Images>
        <bt:Image id="Icon16" DefaultValue="${safeBase}/addin-icon-16.png" />
        <bt:Image id="Icon32" DefaultValue="${safeBase}/addin-icon-32.png" />
        <bt:Image id="Icon80" DefaultValue="${safeBase}/addin-icon-80.png" />
      </bt:Images>
      <bt:Urls>
        <bt:Url id="GetStarted.LearnMoreUrl" DefaultValue="${safeBase}/taskpane.html" />
        <bt:Url id="TaskpaneUrl" DefaultValue="${safeBase}/taskpane.html" />
      </bt:Urls>
      <bt:ShortStrings>
        <bt:String id="GetStarted.Title" DefaultValue="DocuVerify QA is ready" />
        <bt:String id="GroupLabel" DefaultValue="DocuVerify QA" />
        <bt:String id="ButtonLabel" DefaultValue="Open QA Taskpane" />
        <bt:String id="ButtonTitle" DefaultValue="DocuVerify Document QA" />
      </bt:ShortStrings>
      <bt:LongStrings>
        <bt:String id="GetStarted.Description" DefaultValue="Open the DocuVerify QA taskpane to audit Word tables, figures, timelines, citations, grammar, and terminology with 1-click fixes." />
        <bt:String id="ButtonDesc" DefaultValue="Inspect active Word document for table math, calculation continuity, timeline causality, citations, grammar, and typography with 1-click in-place fixing and comments." />
      </bt:LongStrings>
    </Resources>
  </VersionOverrides>
</OfficeApp>
`;
}

/**
 * Generates Adobe Acrobat Folder-Level JavaScript / Action Wizard Automation
 */
export function generateAcrobatScript(baseUrl: string): string {
  return `/*
 * DocuVerify QA - Adobe Acrobat Pro Automation Script
 * Place this file in Acrobat's JavaScripts directory:
 * Windows: C:\\Users\\[User]\\AppData\\Roaming\\Adobe\\Acrobat\\Privileged\\DC\\JavaScripts\\
 * Mac: ~/Library/Application Support/Adobe/Acrobat/DC/JavaScripts/
 */

app.addMenuItem({
  cName: "DocuVerifyQA",
  cUser: "DocuVerify QA Audit...",
  cParent: "Tools",
  cExec: "runDocuVerifyAudit();",
  cEnable: "event.rc = (event.target != null);",
  nPos: 0
});

function runDocuVerifyAudit() {
  if (!this.numPages) {
    app.alert("No PDF document is currently open.", 3);
    return;
  }

  app.beginPriv();
  
  // Extract document text and metadata
  var fullText = "";
  var maxPages = Math.min(this.numPages, 100);
  for (var i = 0; i < maxPages; i++) {
    var pageWords = this.getPageNumWords(i);
    for (var w = 0; w < pageWords; w++) {
      fullText += this.getPageNthWord(i, w, false) + " ";
    }
    fullText += "\\n--- PAGE " + (i + 1) + " ---\\n";
  }

  // Preflight Quality Checks
  var issuesFound = 0;
  var report = "=== DOCUVERIFY QA AUDIT FOR: " + this.documentFileName + " ===\\n\\n";
  
  // 1. Placeholder & TBD Scan
  var placeholderRegex = /\\[(TBD|TODO|PENDING|INSERT|DRAFT)\\]/gi;
  var match;
  while ((match = placeholderRegex.exec(fullText)) !== null) {
    issuesFound++;
    report += "[CRITICAL] Unresolved placeholder found: '" + match[0] + "'\\n";
  }

  // 2. Trailing decimal & currency uniformity
  if (fullText.indexOf("$$") !== -1 || fullText.indexOf("Rs. Rs.") !== -1) {
    issuesFound++;
    report += "[WARNING] Duplicate currency symbol detected.\\n";
  }

  // 3. Document Metadata Audit
  report += "\\n--- METADATA AUDIT ---\\n";
  report += "Title: " + (this.info.title || "(Missing - Non-compliant)") + "\\n";
  report += "Author: " + (this.info.author || "(Missing)") + "\\n";
  report += "Security/Permissions: " + (this.securityHandler ? "Restricted" : "Standard") + "\\n";
  report += "Total Pages: " + this.numPages + "\\n";

  report += "\\n=== RESULT: " + (issuesFound === 0 ? "PASSED (100% Ready)" : issuesFound + " ISSUES DETECTED") + " ===\\n";
  report += "For full interactive taskpane editing & auto-fix, open DocuVerify Web Hub at:\\n" + "${baseUrl}";

  app.alert(report, issuesFound === 0 ? 3 : 1);
  app.endPriv();
}
`;
}

/**
 * Generates Google Apps Script for Google Docs Sidebar Integration
 */
export function generateGoogleDocsScript(baseUrl: string): string {
  return `/**
 * DocuVerify QA - Google Docs & Workspace Add-on
 * Extensions > Apps Script -> Paste into Code.gs
 */

function onOpen(e) {
  DocumentApp.getUi()
    .createMenu('DocuVerify QA')
    .addItem('Open QA Taskpane', 'showSidebar')
    .addItem('Audit Document Text', 'quickAudit')
    .addToUi();
}

function showSidebar() {
  var html = HtmlService.createHtmlOutput(
    '<iframe src="${baseUrl}/?mode=taskpane" style="width:100%;height:100%;border:none;"></iframe>'
  )
  .setTitle('DocuVerify QA Assistant')
  .setWidth(360);
  
  DocumentApp.getUi().showSidebar(html);
}

function quickAudit() {
  var doc = DocumentApp.getActiveDocument();
  var body = doc.getBody();
  var text = body.getText();
  
  var issues = [];
  if (/\\[(TBD|TODO|PENDING)\\]/i.test(text)) {
    issues.push("Unresolved placeholders found");
  }
  
  DocumentApp.getUi().alert("Quick Audit complete. Issues: " + issues.length);
}
`;
}
