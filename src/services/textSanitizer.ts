/**
 * Shared text sanitization, offset-preserving masking, and flexible number/currency parsing.
 * Ensures regex scanners never fire false positives on code blocks, URLs, emails,
 * or embedded data:image/svg+xml strings while maintaining 100% identical character offsets.
 */

export interface ParsedFinancialNumber {
  value: number;
  currencySymbol?: string;
  currencyCode?: string;
  isIndianFormat: boolean;
  isNegative: boolean;
  multiplier: number;
  raw: string;
}

/**
 * Replaces characters in [start, end) with spaces while preserving `\n` so
 * line numbers and character offsets remain 1:1 identical to the original text.
 */
function maskRangePreserveNewlines(chars: string[], start: number, end: number): void {
  const safeEnd = Math.min(chars.length, end);
  for (let i = Math.max(0, start); i < safeEnd; i++) {
    if (chars[i] !== '\n' && chars[i] !== '\r') {
      chars[i] = ' ';
    }
  }
}

/**
 * Masks non-prose regions (fenced code blocks, inline code, markdown image/link URLs
 * including massive SVG data URIs, standalone HTTP(S) URLs, and email addresses)
 * with spaces while preserving exact character indices and line breaks.
 * Note: For `![alt caption](data:...)`, only `(data:...)` is masked so caption text remains auditable.
 */
export function maskNonProse(text: string): string {
  if (!text) return text;
  const chars = text.split('');

  // 1. Fenced code blocks ```...```
  const fencedRegex = /```[\s\S]*?```/g;
  let m: RegExpExecArray | null;
  while ((m = fencedRegex.exec(text)) !== null) {
    maskRangePreserveNewlines(chars, m.index, m.index + m[0].length);
  }

  // 2. Markdown image / link destinations: `](data:...)` or `](https://...)` or `](mailto:...)`
  // Masks the `(destination)` while keeping the `[alt text]` readable.
  const mdDestRegex = /\]\(((?:data:[^)\s]+|https?:\/\/[^)\s]+|mailto:[^)\s]+|<svg[\s\S]*?<\/svg>[^)]*))\)/gi;
  while ((m = mdDestRegex.exec(text)) !== null) {
    // Mask starting at '(' through ')'
    const parenStart = m.index + 1;
    maskRangePreserveNewlines(chars, parenStart, m.index + m[0].length);
  }

  // Also catch multi-token data:image/svg+xml URLs containing spaces inside `![...](data:image/...)`
  const dataImageParenRegex = /!\[[^\]]*\]\((data:image\/[^\n\r)]+(?:\)[^\n\r)]*)*)\)/gi;
  while ((m = dataImageParenRegex.exec(text)) !== null) {
    const destStart = m.index + m[0].indexOf('(');
    maskRangePreserveNewlines(chars, destStart, m.index + m[0].length);
  }

  // 3. Inline SVG blocks if any exist outside markdownparens
  const svgRegex = /<svg\b[\s\S]*?<\/svg>/gi;
  while ((m = svgRegex.exec(text)) !== null) {
    maskRangePreserveNewlines(chars, m.index, m.index + m[0].length);
  }

  // 4. Inline backtick code spans
  const inlineCodeRegex = /`[^`\n\r]+`/g;
  while ((m = inlineCodeRegex.exec(text)) !== null) {
    maskRangePreserveNewlines(chars, m.index, m.index + m[0].length);
  }

  // 5. Standalone URLs (http/https/www)
  const urlRegex = /\b(?:https?:\/\/|www\.)[^\s<>()]+/gi;
  while ((m = urlRegex.exec(text)) !== null) {
    maskRangePreserveNewlines(chars, m.index, m.index + m[0].length);
  }

  // 6. Email addresses
  const emailRegex = /\b[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}\b/g;
  while ((m = emailRegex.exec(text)) !== null) {
    maskRangePreserveNewlines(chars, m.index, m.index + m[0].length);
  }

  return chars.join('');
}

/**
 * Computes exact starting character offset for every line (0-indexed line -> char offset).
 */
export function computeLineStartOffsets(text: string): number[] {
  const offsets: number[] = [0];
  for (let i = 0; i < text.length; i++) {
    if (text.charCodeAt(i) === 10) {
      offsets.push(i + 1);
    }
  }
  return offsets;
}

/**
 * Parses numbers and monetary figures reliably across International & Indian formats:
 * Handles commas ("120,000", "1,50,000"), symbols ("$", "₹", "€", "£", "¥"),
 * codes ("USD", "INR", "Rs.", "EUR", "GBP"), negative parentheses "(2,500)",
 * and scale words ("120M", "1.5B", "500k", "12.5 lakhs", "2.4 crores").
 */
export function parseFlexibleNumber(rawStr: string): ParsedFinancialNumber | null {
  if (!rawStr) return null;
  const trimmed = rawStr.trim();
  if (!trimmed || trimmed === '-' || trimmed === '—' || trimmed === '–') return null;

  // Detect currency symbol or code
  const symMatch = trimmed.match(/[$€£¥₹]/);
  const codeMatch = trimmed.match(/\b(USD|EUR|GBP|INR|CAD|AUD|SGD|CHF|AED|SAR)\b|\b(Rs\.?)/i);
  const currencySymbol = symMatch ? symMatch[0] : undefined;
  const currencyCode = codeMatch ? (codeMatch[1] || codeMatch[2]) : undefined;

  const isIndianFormat =
    currencySymbol === '₹' ||
    Boolean(currencyCode && /^(?:INR|Rs\.?)$/i.test(currencyCode)) ||
    /\b(?:lakh|lakhs|lac|lacs|crore|crores)\b/i.test(trimmed) ||
    /^\D*\d{1,2}(?:,\d{2})+,\d{3}/.test(trimmed);

  // Detect accounting parentheses negative e.g. ($1,200.00) or (1,200) or leading minus
  const isNegative = /^\(.*\)$/.test(trimmed) || /^[$€£¥₹\s]*-/.test(trimmed);

  // Detect scale multiplier
  let multiplier = 1;
  if (/\b(?:crore|crores)\b/i.test(trimmed)) {
    multiplier = 10_000_000;
  } else if (/\b(?:lakh|lakhs|lac|lacs)\b/i.test(trimmed)) {
    multiplier = 100_000;
  } else if (/(?:\d|\s)(?:b|billion)\b/i.test(trimmed)) {
    multiplier = 1_000_000_000;
  } else if (/(?:\d|\s)(?:m|million)\b/i.test(trimmed) && !/\b(?:mm|m2|m²|min|month|months)\b/i.test(trimmed)) {
    multiplier = 1_000_000;
  } else if (/(?:\d|\s)(?:k|thousand)\b/i.test(trimmed) && !/\b(?:km|kg|kwh|kb|kbps)\b/i.test(trimmed)) {
    multiplier = 1_000;
  }

  // Strip commas, currency markers, parentheses, and non-numeric words before matching numeric core
  const stripped = trimmed
    .replace(/[$€£¥₹,()\s]/g, '')
    .replace(/\b(?:USD|EUR|GBP|INR|CAD|AUD|SGD|CHF|AED|SAR|Rs\.?)\b/gi, '');

  const numMatch = stripped.match(/(\d+(?:\.\d+)?)/);
  if (!numMatch) return null;

  const baseVal = parseFloat(numMatch[1]);
  if (isNaN(baseVal)) return null;

  return {
    value: baseVal * multiplier * (isNegative ? -1 : 1),
    currencySymbol,
    currencyCode,
    isIndianFormat,
    isNegative,
    multiplier,
    raw: trimmed,
  };
}

/**
 * Formats a numeric amount while preserving currency prefix/code and locale grouping.
 */
export function formatCurrencyAmount(
  amount: number,
  options?: {
    currencySymbol?: string;
    currencyCode?: string;
    isIndianFormat?: boolean;
    decimals?: number;
  }
): string {
  const isNeg = amount < 0;
  const abs = Math.abs(amount);
  const decimals = options?.decimals ?? (Number.isInteger(abs) ? 0 : 2);
  const fixed = abs.toFixed(decimals);
  const [intRaw, decRaw] = fixed.split('.');

  let groupedInt = intRaw;
  if (options?.isIndianFormat) {
    if (intRaw.length > 3) {
      const lastThree = intRaw.slice(-3);
      const rest = intRaw.slice(0, -3).replace(/\B(?=(\d{2})+(?!\d))/g, ',');
      groupedInt = `${rest},${lastThree}`;
    }
  } else {
    groupedInt = intRaw.replace(/\B(?=(\d{3})+(?!\d))/g, ',');
  }

  const numText = decRaw !== undefined ? `${groupedInt}.${decRaw}` : groupedInt;
  const prefix = options?.currencySymbol
    ? options.currencySymbol
    : options?.currencyCode
    ? `${options.currencyCode} `
    : '';

  return `${isNeg ? '-' : ''}${prefix}${numText}`;
}
