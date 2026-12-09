import { QAIssue } from '../types';
import { getLineNumber } from './grammarRules';
import {
  scanContinuousIdentifiersWithCommas,
  scanCurrencyThousandsSeparators,
  scanMixedNumberingFormats,
  formatNumberWithCommas,
} from './numberIntelligence';
import { maskNonProse } from './textSanitizer';

export interface UniformityOptions {
  currencyConsistency?: boolean;
  unitConsistency?: boolean;
}

const MONTH_NAMES = [
  'January', 'February', 'March', 'April', 'May', 'June',
  'July', 'August', 'September', 'October', 'November', 'December',
];

const SHORT_MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];

function monthIndexFromName(name: string): number {
  const lower = name.toLowerCase().slice(0, 3);
  return SHORT_MONTHS.findIndex((m) => m.toLowerCase() === lower);
}

function formatDateInTargetStyle(
  year: number,
  monthIdx: number, // 0-based
  day: number,
  targetStyle: 'iso' | 'written' | 'ddmon' | 'slash'
): string {
  const mm = String(monthIdx + 1).padStart(2, '0');
  const dd = String(day).padStart(2, '0');
  if (targetStyle === 'iso') return `${year}-${mm}-${dd}`;
  if (targetStyle === 'written') return `${MONTH_NAMES[monthIdx]} ${day}, ${year}`;
  if (targetStyle === 'ddmon') return `${dd}-${SHORT_MONTHS[monthIdx]}-${year}`;
  return `${dd}/${mm}/${year}`;
}

export function checkUniformityAndPlaceholders(
  rawText: string,
  options: UniformityOptions = {}
): QAIssue[] {
  const text = maskNonProse(rawText);
  const { currencyConsistency = true, unitConsistency = true } = options;
  const issues: QAIssue[] = [];
  let idCounter = 1;

  // 1. Placeholder & Draft Leakage Detection
  const placeholderRegex = /(\[TODO[^\]]*\]|\[TBD[^\]]*\]|\[INSERT[^\]]*\]|\[REVISE[^\]]*\]|\[ADD\s+[^\]]*\]|\[DRAFT[^\]]*\]|\[CONFIRM[^\]]*\]|\bXXXX\b|\bLorem\s+ipsum\b|__+\b)/gi;
  let phMatch: RegExpExecArray | null;
  while ((phMatch = placeholderRegex.exec(text)) !== null) {
    const orig = phMatch[0];
    issues.push({
      id: `u-ph-${idCounter++}`,
      category: 'placeholder',
      severity: 'critical',
      title: 'Unresolved Draft Placeholder',
      description: `Found draft placeholder "${orig}". Must be finalized before report publication.`,
      originalText: orig,
      suggestedText: '',
      startOffset: phMatch.index,
      endOffset: phMatch.index + orig.length,
      lineNumber: getLineNumber(text, phMatch.index),
      ruleId: 'draft-placeholder',
      autoApplicable: false,
      explanation: 'Reports circulated to clients, auditors, or executives must be purged of all temporary scaffolding text.',
    });
  }

  // 2. Multi-Currency Representation Uniformity ($/USD, €/EUR, £/GBP, ₹/INR/Rs.)
  if (currencyConsistency) {
    const isIndianDoc = /\b(?:INR|Rs\.?|lakh|crore)\b|₹/i.test(text);

    const currencyFamilies: Array<{
      label: string;
      symbol: string;
      symbolRegex: RegExp;
      codeLabel: string;
      codePrefixRegex: RegExp;
      codeSuffixRegex: RegExp;
      isIndian: boolean;
    }> = [
      {
        label: 'US Dollar ($ vs USD)',
        symbol: '$',
        symbolRegex: /\$\s*(\d{1,3}(?:,\d{3})*|\d+(?:\.\d+)?)\b/g,
        codeLabel: 'USD',
        codePrefixRegex: /\bUSD\s+(\d{1,3}(?:,\d{3})*|\d+(?:\.\d+)?)\b/g,
        codeSuffixRegex: /\b(\d{1,3}(?:,\d{3})*|\d+(?:\.\d+)?)\s+USD\b/g,
        isIndian: isIndianDoc,
      },
      {
        label: 'Euro (€ vs EUR)',
        symbol: '€',
        symbolRegex: /€\s*(\d{1,3}(?:,\d{3})*|\d+(?:\.\d+)?)\b/g,
        codeLabel: 'EUR',
        codePrefixRegex: /\bEUR\s+(\d{1,3}(?:,\d{3})*|\d+(?:\.\d+)?)\b/g,
        codeSuffixRegex: /\b(\d{1,3}(?:,\d{3})*|\d+(?:\.\d+)?)\s+EUR\b/g,
        isIndian: false,
      },
      {
        label: 'British Pound (£ vs GBP)',
        symbol: '£',
        symbolRegex: /£\s*(\d{1,3}(?:,\d{3})*|\d+(?:\.\d+)?)\b/g,
        codeLabel: 'GBP',
        codePrefixRegex: /\bGBP\s+(\d{1,3}(?:,\d{3})*|\d+(?:\.\d+)?)\b/g,
        codeSuffixRegex: /\b(\d{1,3}(?:,\d{3})*|\d+(?:\.\d+)?)\s+GBP\b/g,
        isIndian: false,
      },
      {
        label: 'Indian Rupee (₹ vs INR/Rs.)',
        symbol: '₹',
        symbolRegex: /₹\s*(\d{1,3}(?:,\d{2,3})*|\d+(?:\.\d+)?)\b/g,
        codeLabel: 'INR',
        codePrefixRegex: /\b(?:INR|Rs\.?)\s*(\d{1,3}(?:,\d{2,3})*|\d+(?:\.\d+)?)\b/g,
        codeSuffixRegex: /\b(\d{1,3}(?:,\d{2,3})*|\d+(?:\.\d+)?)\s+INR\b/g,
        isIndian: true,
      },
    ];

    for (const fam of currencyFamilies) {
      const symMatches = [...text.matchAll(fam.symbolRegex)];
      const codePrefixMatches = [...text.matchAll(fam.codePrefixRegex)];
      const codeSuffixMatches = [...text.matchAll(fam.codeSuffixRegex)];
      const totalCodeCount = codePrefixMatches.length + codeSuffixMatches.length;

      if (symMatches.length > 0 && totalCodeCount > 0) {
        const primaryIsSymbol = symMatches.length >= totalCodeCount;

        if (primaryIsSymbol) {
          for (const m of [...codePrefixMatches, ...codeSuffixMatches]) {
            const orig = m[0];
            const rawNum = m[1].replace(/,/g, '');
            const formatted = rawNum.length >= 4 ? formatNumberWithCommas(rawNum, fam.isIndian) : m[1];
            const fix = `${fam.symbol}${formatted}`;
            const idx = m.index ?? 0;

            issues.push({
              id: `u-curr-${idCounter++}`,
              category: 'uniformity',
              severity: 'warning',
              title: `Inconsistent Currency Notation (${fam.label})`,
              description: `Document predominantly uses symbol (${fam.symbol}), but found "${orig}". Standardize to "${fix}".`,
              originalText: orig,
              suggestedText: fix,
              startOffset: idx,
              endOffset: idx + orig.length,
              lineNumber: getLineNumber(text, idx),
              ruleId: 'currency-uniformity',
              autoApplicable: true,
              explanation: `Maintaining identical notation (${fam.symbol} vs ${fam.codeLabel}) throughout a financial report avoids ambiguity.`,
            });
          }
        } else {
          for (const m of symMatches) {
            const orig = m[0];
            const rawNum = m[1].replace(/,/g, '');
            const formatted = rawNum.length >= 4 ? formatNumberWithCommas(rawNum, fam.isIndian) : m[1];
            const fix = `${fam.codeLabel} ${formatted}`;
            const idx = m.index ?? 0;

            issues.push({
              id: `u-curr-${idCounter++}`,
              category: 'uniformity',
              severity: 'warning',
              title: `Inconsistent Currency Notation (${fam.label})`,
              description: `Document predominantly uses "${fam.codeLabel}", but found "${orig}". Standardize to "${fix}".`,
              originalText: orig,
              suggestedText: fix,
              startOffset: idx,
              endOffset: idx + orig.length,
              lineNumber: getLineNumber(text, idx),
              ruleId: 'currency-uniformity',
              autoApplicable: true,
              explanation: `Maintaining identical notation (${fam.symbol} vs ${fam.codeLabel}) throughout a financial report avoids ambiguity.`,
            });
          }
        }
      }
    }
  }

  // 3. Unit & Measurement Consistency
  if (unitConsistency) {
    const unitPairs: Array<{
      name: string;
      aRegex: RegExp;
      aLabel: string;
      bRegex: RegExp;
      bLabel: string;
      canAutoConvert: boolean;
      convertAtoB?: (val: string) => string;
      convertBtoA?: (val: string) => string;
    }> = [
      {
        name: 'Distance Units (km vs miles)',
        aRegex: /\b(\d+(?:,\d{3})*(?:\.\d+)?)\s*(?:km|kilomet(?:er|re)s?)\b/gi,
        aLabel: 'km (metric)',
        bRegex: /\b(\d+(?:,\d{3})*(?:\.\d+)?)\s*(?:miles?|mi)\b/gi,
        bLabel: 'miles (imperial)',
        canAutoConvert: false,
      },
      {
        name: 'Weight Units (kg vs lbs)',
        aRegex: /\b(\d+(?:,\d{3})*(?:\.\d+)?)\s*(?:kgs?|kilograms?)\b/gi,
        aLabel: 'kg (metric)',
        bRegex: /\b(\d+(?:,\d{3})*(?:\.\d+)?)\s*(?:lbs?|pounds?)\b/gi,
        bLabel: 'lbs (imperial)',
        canAutoConvert: false,
      },
      {
        name: 'Area Units (sq ft vs sq m)',
        aRegex: /\b(\d+(?:,\d{3})*(?:\.\d+)?)\s*(?:sq\.?\s*ft\.?|sqft|square\s+feet)\b/gi,
        aLabel: 'sq ft (imperial)',
        bRegex: /\b(\d+(?:,\d{3})*(?:\.\d+)?)\s*(?:sq\.?\s*m\.?|sqm|m²|square\s+met(?:er|re)s?)\b/gi,
        bLabel: 'sq m (metric)',
        canAutoConvert: false,
      },
      {
        name: 'Temperature Units (°C vs °F)',
        aRegex: /\b(-?\d+(?:\.\d+)?)\s*(?:°\s*C|deg(?:rees?)?\s*C(?:elsius)?)\b/gi,
        aLabel: '°C',
        bRegex: /\b(-?\d+(?:\.\d+)?)\s*(?:°\s*F|deg(?:rees?)?\s*F(?:ahrenheit)?)\b/gi,
        bLabel: '°F',
        canAutoConvert: false,
      },
      {
        name: 'Percentage Notation (% vs percent)',
        aRegex: /\b(\d+(?:\.\d+)?)%/g,
        aLabel: '%',
        bRegex: /\b(\d+(?:\.\d+)?)\s+per\s*cent\b/gi,
        bLabel: 'percent',
        canAutoConvert: true,
        convertAtoB: (val) => `${val} percent`,
        convertBtoA: (val) => `${val}%`,
      },
    ];

    for (const pair of unitPairs) {
      const aMatches = [...text.matchAll(pair.aRegex)];
      const bMatches = [...text.matchAll(pair.bRegex)];
      if (aMatches.length > 0 && bMatches.length > 0) {
        const dominantIsA = aMatches.length >= bMatches.length;
        const minorityMatches = dominantIsA ? bMatches : aMatches;
        const domLabel = dominantIsA ? pair.aLabel : pair.bLabel;
        const minLabel = dominantIsA ? pair.bLabel : pair.aLabel;

        for (const m of minorityMatches) {
          const orig = m[0];
          const numPart = m[1];
          const idx = m.index ?? 0;
          let suggested = orig;
          if (pair.canAutoConvert) {
            suggested = dominantIsA && pair.convertBtoA ? pair.convertBtoA(numPart) : (pair.convertAtoB ? pair.convertAtoB(numPart) : orig);
          }

          issues.push({
            id: `u-unit-${idCounter++}`,
            category: 'uniformity',
            severity: 'warning',
            title: `Mixed ${pair.name}`,
            description: `Report predominantly uses "${domLabel}", but uses "${minLabel}" in "${orig}". Standardize measurement systems across sections.`,
            originalText: orig,
            suggestedText: pair.canAutoConvert ? suggested : '',
            startOffset: idx,
            endOffset: idx + orig.length,
            lineNumber: getLineNumber(text, idx),
            ruleId: 'unit-consistency',
            autoApplicable: pair.canAutoConvert && suggested !== orig,
            explanation: 'Mixing imperial and metric units or symbol vs spelled-out percentages causes confusion during technical verification.',
          });
        }
      }
    }
  }

  // 4. Thousands Separator Uniformity & Identifier Protection:
  const commaIdIssues = scanContinuousIdentifiersWithCommas(rawText);
  issues.push(...commaIdIssues);

  const currIssues = scanCurrencyThousandsSeparators(rawText);
  issues.push(...currIssues);

  const mixedGroupIssues = scanMixedNumberingFormats(rawText);
  issues.push(...mixedGroupIssues);

  // 5. Bullet Point Terminal Punctuation Uniformity
  const lines = text.split('\n');
  const bulletIndices: number[] = [];
  const bulletEndsWithPeriod: boolean[] = [];

  let currentOffset = 0;
  const lineOffsets: number[] = [];
  for (let i = 0; i < lines.length; i++) {
    lineOffsets.push(currentOffset);
    const line = lines[i].trim();
    if (/^[-*•]\s+/.test(line)) {
      bulletIndices.push(i);
      bulletEndsWithPeriod.push(/[.!?]$/.test(line));
    }
    currentOffset += lines[i].length + 1;
  }

  if (bulletIndices.length >= 3) {
    const periodCount = bulletEndsWithPeriod.filter(Boolean).length;
    const noPeriodCount = bulletEndsWithPeriod.length - periodCount;

    if (periodCount > 0 && noPeriodCount > 0) {
      const majorityHasPeriod = periodCount >= noPeriodCount;
      bulletIndices.forEach((lineIdx, i) => {
        const hasPeriod = bulletEndsWithPeriod[i];
        if (hasPeriod !== majorityHasPeriod) {
          const rawLine = lines[lineIdx];
          const offset = lineOffsets[lineIdx];
          const trimmed = rawLine.trim();
          const fix = majorityHasPeriod ? `${trimmed}.` : trimmed.replace(/[.]$/, '');

          issues.push({
            id: `u-blt-${idCounter++}`,
            category: 'uniformity',
            severity: 'suggestion',
            title: 'Inconsistent Bullet Punctuation',
            description: majorityHasPeriod
              ? 'Most list items end with a period. Add terminal period to this item for uniformity.'
              : 'Most list items do not end with a period. Remove terminal period for uniformity.',
            originalText: trimmed,
            suggestedText: fix,
            startOffset: offset + rawLine.indexOf(trimmed),
            endOffset: offset + rawLine.indexOf(trimmed) + trimmed.length,
            lineNumber: lineIdx + 1,
            ruleId: 'bullet-punctuation-uniformity',
            autoApplicable: true,
          });
        }
      });
    }
  }

  // 6. Date Format Uniformity (Exact offsets + ambiguous slash conflict check)
  interface FoundDateToken {
    style: 'iso' | 'written' | 'ddmon' | 'slash';
    raw: string;
    offset: number;
    year: number;
    monthIdx: number; // 0-based, or -1 if ambiguous slash
    day: number;
    p1?: number;
    p2?: number;
  }

  const foundDates: FoundDateToken[] = [];
  let m: RegExpExecArray | null;

  const isoRegex = /\b(\d{4})-(\d{2})-(\d{2})\b/g;
  while ((m = isoRegex.exec(text)) !== null) {
    const mo = parseInt(m[2], 10) - 1;
    const dy = parseInt(m[3], 10);
    if (mo >= 0 && mo <= 11 && dy >= 1 && dy <= 31) {
      foundDates.push({ style: 'iso', raw: m[0], offset: m.index, year: parseInt(m[1], 10), monthIdx: mo, day: dy });
    }
  }

  const writtenRegex = /\b(January|February|March|April|May|June|July|August|September|October|November|December)\s+(\d{1,2}),\s+(\d{4})\b/g;
  while ((m = writtenRegex.exec(text)) !== null) {
    const mo = monthIndexFromName(m[1]);
    const dy = parseInt(m[2], 10);
    if (mo >= 0 && dy >= 1 && dy <= 31) {
      foundDates.push({ style: 'written', raw: m[0], offset: m.index, year: parseInt(m[3], 10), monthIdx: mo, day: dy });
    }
  }

  const ddMonRegex = /\b(\d{1,2})-(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)-(\d{4})\b/gi;
  while ((m = ddMonRegex.exec(text)) !== null) {
    const mo = monthIndexFromName(m[2]);
    const dy = parseInt(m[1], 10);
    if (mo >= 0 && dy >= 1 && dy <= 31) {
      foundDates.push({ style: 'ddmon', raw: m[0], offset: m.index, year: parseInt(m[3], 10), monthIdx: mo, day: dy });
    }
  }

  const slashRegex = /\b(\d{1,2})\/(\d{1,2})\/(\d{4})\b/g;
  while ((m = slashRegex.exec(text)) !== null) {
    const p1 = parseInt(m[1], 10);
    const p2 = parseInt(m[2], 10);
    const yr = parseInt(m[3], 10);
    foundDates.push({ style: 'slash', raw: m[0], offset: m.index, year: yr, monthIdx: -1, day: -1, p1, p2 });
  }

  const slashTokens = foundDates.filter((d) => d.style === 'slash');
  const hasDmyProof = slashTokens.some((d) => (d.p1 ?? 0) > 12);
  const hasMdyProof = slashTokens.some((d) => (d.p2 ?? 0) > 12);

  if (hasDmyProof && hasMdyProof) {
    // Mixed DD/MM/YYYY and MM/DD/YYYY inside same report!
    for (const dt of slashTokens) {
      if ((dt.p1 ?? 0) > 12 || (dt.p2 ?? 0) > 12) {
        issues.push({
          id: `u-date-slash-mix-${idCounter++}`,
          category: 'uniformity',
          severity: 'critical',
          title: 'Conflicting Slash Date Order (DD/MM vs MM/DD)',
          description: `Date "${dt.raw}" conflicts with other slash-formatted dates in the document (both DD/MM and MM/DD orders appear). Use unambiguous ISO (YYYY-MM-DD) or DD-Mon-YYYY formatting.`,
          originalText: dt.raw,
          suggestedText: '',
          startOffset: dt.offset,
          endOffset: dt.offset + dt.raw.length,
          lineNumber: getLineNumber(text, dt.offset),
          ruleId: 'date-format-uniformity',
          autoApplicable: false,
          explanation: 'Mixing DD/MM/YYYY and MM/DD/YYYY in one report creates severe legal and chronological ambiguity.',
        });
      }
    }
  } else {
    const styleCounts: Record<'iso' | 'written' | 'ddmon' | 'slash', number> = {
      iso: 0,
      written: 0,
      ddmon: 0,
      slash: 0,
    };
    for (const dt of foundDates) styleCounts[dt.style]++;

    const presentStyles = (Object.keys(styleCounts) as Array<'iso' | 'written' | 'ddmon' | 'slash'>).filter(
      (s) => styleCounts[s] > 0
    );

    if (presentStyles.length >= 2) {
      // Determine dominant style (prefer written/ddmon/iso on ties over slash)
      const priorityOrder: Array<'iso' | 'written' | 'ddmon' | 'slash'> = ['written', 'ddmon', 'iso', 'slash'];
      const dominantStyle = [...presentStyles].sort((a, b) => {
        if (styleCounts[b] !== styleCounts[a]) return styleCounts[b] - styleCounts[a];
        return priorityOrder.indexOf(a) - priorityOrder.indexOf(b);
      })[0];

      const styleLabels: Record<'iso' | 'written' | 'ddmon' | 'slash', string> = {
        iso: 'ISO (YYYY-MM-DD)',
        written: 'Written (Month DD, YYYY)',
        ddmon: 'Hyphenated (DD-Mon-YYYY)',
        slash: 'Slash (DD/MM/YYYY)',
      };

      const minorityDates = foundDates.filter((d) => d.style !== dominantStyle);
      for (const dt of minorityDates) {
        let converted = '';
        let canAuto = false;

        if (dt.monthIdx >= 0) {
          converted = formatDateInTargetStyle(dt.year, dt.monthIdx, dt.day, dominantStyle);
          canAuto = converted !== dt.raw;
        } else if (dt.style === 'slash' && dt.p1 && dt.p2) {
          // Resolve unambiguous slash date if either p1 > 12 (DMY) or p2 > 12 (MDY)
          if (dt.p1 > 12 && dt.p2 <= 12) {
            converted = formatDateInTargetStyle(dt.year, dt.p2 - 1, dt.p1, dominantStyle);
            canAuto = true;
          } else if (dt.p2 > 12 && dt.p1 <= 12) {
            converted = formatDateInTargetStyle(dt.year, dt.p1 - 1, dt.p2, dominantStyle);
            canAuto = true;
          }
        }

        issues.push({
          id: `u-date-style-${idCounter++}`,
          category: 'uniformity',
          severity: 'warning',
          title: `Inconsistent Date Convention ("${dt.raw}")`,
          description: canAuto
            ? `Report predominantly uses ${styleLabels[dominantStyle]}, but found "${dt.raw}". Standardize to "${converted}".`
            : `Report predominantly uses ${styleLabels[dominantStyle]}, but found ambiguous slash date "${dt.raw}". Standardize date formatting across all sections.`,
          originalText: dt.raw,
          suggestedText: canAuto ? converted : '',
          startOffset: dt.offset,
          endOffset: dt.offset + dt.raw.length,
          lineNumber: getLineNumber(text, dt.offset),
          ruleId: 'date-format-uniformity',
          autoApplicable: canAuto,
          explanation: 'Consistent date formats avoid cross-jurisdiction confusion (e.g., whether 06/07 is June 7th or July 6th).',
        });
      }
    }
  }

  // 7. Header / Footer & Pagination Synchronicity
  const hardcodedPageRegex = /\b(?:page\s*[-–:]?\s*\d+\s*(?:of|\/)\s*\d+|p\.\s*\d+\s*(?:of|\/)\s*\d+)\b/gi;
  let pageMatch: RegExpExecArray | null;
  while ((pageMatch = hardcodedPageRegex.exec(text)) !== null) {
    issues.push({
      id: `u-page-hardcoded-${idCounter++}`,
      category: 'uniformity',
      severity: 'warning',
      title: `Hardcoded Pagination Detected ("${pageMatch[0]}")`,
      description: `Found hardcoded page numbering "${pageMatch[0]}" on line ${getLineNumber(text, pageMatch.index)}. Hardcoded page numbers become out-of-sync when content expands, shifts margins, or exports to Word/PDF. Use dynamic running footers instead.`,
      originalText: pageMatch[0],
      suggestedText: '',
      startOffset: pageMatch.index,
      endOffset: pageMatch.index + pageMatch[0].length,
      lineNumber: getLineNumber(text, pageMatch.index),
      ruleId: 'hardcoded-pagination-desync',
      autoApplicable: false,
      explanation: 'Export engines inject dynamic Microsoft Word and PDF page fields ({PAGE} of {NUMPAGES}) in the running footer. Hardcoded page numbers in body text produce conflicting pagination.',
    });
  }

  // B. Heading Hierarchy Structural Alignment (e.g. # followed directly by ### skipping ##)
  const headingMatches = [...text.matchAll(/^(#{1,6})\s+([^\n\r]+)/gm)];
  for (let i = 0; i < headingMatches.length - 1; i++) {
    const currentLevel = headingMatches[i][1].length;
    const nextLevel = headingMatches[i + 1][1].length;
    if (nextLevel > currentLevel + 1) {
      const skippedLevel = currentLevel + 1;
      const targetMatch = headingMatches[i + 1];
      const matchIdx = targetMatch.index ?? 0;
      issues.push({
        id: `u-heading-skip-${idCounter++}`,
        category: 'uniformity',
        severity: 'suggestion',
        title: `Skipped Heading Hierarchy Level (Jumped from H${currentLevel} to H${nextLevel})`,
        description: `Heading "${targetMatch[2]}" jumps from level H${currentLevel} directly to H${nextLevel}, skipping H${skippedLevel}. Standardize heading hierarchy for structured Word document outlines.`,
        originalText: targetMatch[0],
        suggestedText: `${'#'.repeat(skippedLevel)} ${targetMatch[2]}`,
        startOffset: matchIdx,
        endOffset: matchIdx + targetMatch[0].length,
        lineNumber: getLineNumber(text, matchIdx),
        ruleId: 'heading-hierarchy-skip',
        autoApplicable: true,
        explanation: 'Consistent heading nesting ensures accurate Table of Contents generation and navigation in exported Word and PDF files.',
      });
    }
  }

  return issues;
}

/**
 * Directs and adjusts document formatting:
 * - Strips trailing line whitespaces
 * - Collapses excessive blank lines (>2 into 2)
 * - Formats and aligns Markdown tables so columns and delimiters line up vertically
 * - Standardizes list bullet spacing
 */
export function autoFormatDocumentText(text: string): string {
  const lines = text.split('\n');
  const formattedLines: string[] = [];

  let i = 0;
  while (i < lines.length) {
    const line = lines[i];

    // Check if start of a Markdown table: line contains | and next line is delimiter |---|
    if (line.includes('|') && i + 1 < lines.length && /^\s*\|?\s*[-:]+[-| :]*\|?\s*$/.test(lines[i + 1])) {
      const tableBlock: string[] = [];
      while (i < lines.length && lines[i].includes('|') && lines[i].trim().length > 0) {
        tableBlock.push(lines[i]);
        i++;
      }
      formattedLines.push(formatMarkdownTable(tableBlock));
      continue;
    }

    // Standard line formatting: remove trailing whitespace
    formattedLines.push(line.replace(/\s+$/, ''));
    i++;
  }

  // Collapse 3+ consecutive empty lines into 2
  return formattedLines.join('\n').replace(/\n{4,}/g, '\n\n\n');
}

function formatMarkdownTable(rawLines: string[]): string {
  if (rawLines.length < 2) return rawLines.join('\n');

  // Parse rows and cells
  const rows = rawLines.map(row => 
    row
      .trim()
      .replace(/^\|/, '')
      .replace(/\|$/, '')
      .split('|')
      .map(c => c.trim())
  );

  const colCount = Math.max(...rows.map(r => r.length));
  if (colCount === 0) return rawLines.join('\n');

  // Find max length for each column
  const colWidths = new Array(colCount).fill(3);
  rows.forEach((row, rowIdx) => {
    if (rowIdx === 1) return; // delimiter row
    row.forEach((cell, cIdx) => {
      colWidths[cIdx] = Math.max(colWidths[cIdx], cell.length);
    });
  });

  const formattedRows: string[] = [];
  rows.forEach((row, rowIdx) => {
    if (rowIdx === 1) {
      // Delimiter row
      const delims = colWidths.map(w => '-'.repeat(Math.max(w, 3)));
      formattedRows.push(`| ${delims.join(' | ')} |`);
    } else {
      const cells = colWidths.map((w, cIdx) => {
        const val = row[cIdx] || '';
        // Right-align numeric/currency cells, left-align text
        const isNumeric = /^[$€£¥₹]?\s*-?\d+(?:,\d+)*(?:\.\d+)?%?$/.test(val);
        return isNumeric ? val.padStart(w, ' ') : val.padEnd(w, ' ');
      });
      formattedRows.push(`| ${cells.join(' | ')} |`);
    }
  });

  return formattedRows.join('\n');
}

