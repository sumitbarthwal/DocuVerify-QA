import { QAIssue } from '../types';
import { getLineNumber } from './grammarRules';
import {
  maskNonProse,
  computeLineStartOffsets,
  parseFlexibleNumber,
  formatCurrencyAmount,
} from './textSanitizer';

export interface TableCalculationAudit {
  tableName: string;
  columnName: string;
  calculatedSum: number;
  reportedSum: number;
  currencySymbol?: string;
  difference: number;
  status: 'valid' | 'mismatch';
  lineNumber: number;
  rawTotalCell: string;
  suggestedTotalCell: string;
}

export interface DualExpressionPair {
  numericStr: string;
  numericVal: number;
  wordsStr: string;
  wordsVal: number;
  isMatch: boolean;
  difference: number;
  rawText: string;
  lineNumber: number;
}

/**
 * Word to Number dictionary for English and Commonwealth/Indian counting terms
 */
const SMALL_NUMBERS: Record<string, number> = {
  zero: 0, one: 1, two: 2, three: 3, four: 4, five: 5, six: 6, seven: 7, eight: 8, nine: 9,
  ten: 10, eleven: 11, twelve: 12, thirteen: 13, fourteen: 14, fifteen: 15, sixteen: 16,
  seventeen: 17, eighteen: 18, nineteen: 19,
  twenty: 20, thirty: 30, forty: 40, fifty: 50, sixty: 60, seventy: 70, eighty: 80, ninety: 90,
};

const MAGNITUDES: Record<string, number> = {
  hundred: 100,
  thousand: 1000,
  lakh: 100000,
  lakhs: 100000,
  lac: 100000,
  lacs: 100000,
  million: 1000000,
  millions: 1000000,
  crore: 10000000,
  crores: 10000000,
  billion: 1000000000,
  billions: 1000000000,
};

/**
 * Converts English written number string (e.g. "One Million Two Hundred Thousand", "Fifty-Five Thousand", "Twelve Lakhs") to a number.
 */
export function wordsToNumber(text: string): number | null {
  const cleaned = text
    .toLowerCase()
    .replace(/-/g, ' ')
    .replace(/\band\b/g, ' ')
    .replace(/[,\.]/g, '')
    .trim();

  const tokens = cleaned.split(/\s+/).filter(Boolean);
  if (tokens.length === 0) return null;

  let total = 0;
  let currentGroup = 0;
  let hasValidNumberWord = false;

  for (const token of tokens) {
    if (SMALL_NUMBERS[token] !== undefined) {
      currentGroup += SMALL_NUMBERS[token];
      hasValidNumberWord = true;
    } else if (token === 'hundred') {
      currentGroup = (currentGroup || 1) * 100;
      hasValidNumberWord = true;
    } else if (MAGNITUDES[token] !== undefined) {
      const mag = MAGNITUDES[token];
      total += (currentGroup || 1) * mag;
      currentGroup = 0;
      hasValidNumberWord = true;
    } else {
      // Ignored currency terms or non-numeric words (dollars, rupees, only, etc.)
    }
  }

  total += currentGroup;
  return hasValidNumberWord ? total : null;
}

/**
 * Parses financial figures from cell strings like "$12,450.00", "₹ 5,00,000", "(2,500)"
 */
function parseFinancialCell(str: string): {
  value: number;
  currency?: string;
  currencyCode?: string;
  isIndianFormat: boolean;
  isPercent: boolean;
  raw: string;
} | null {
  const clean = str.trim();
  if (!clean || clean === '-' || clean === '—' || clean === '–' || /^N\/?A$/i.test(clean)) {
    return null;
  }

  const parsed = parseFlexibleNumber(clean);
  if (!parsed) return null;

  return {
    value: parsed.value,
    currency: parsed.currencySymbol,
    currencyCode: parsed.currencyCode,
    isIndianFormat: parsed.isIndianFormat,
    isPercent: clean.endsWith('%'),
    raw: clean,
  };
}

/**
 * Intelligent Table Math & Arithmetic Column/Row Checker
 */
export function verifyTableCalculations(rawDocumentText: string): {
  issues: QAIssue[];
  tableAudits: TableCalculationAudit[];
} {
  const documentText = maskNonProse(rawDocumentText);
  const issues: QAIssue[] = [];
  const tableAudits: TableCalculationAudit[] = [];
  let idCounter = 1;

  const lines = documentText.split('\n');
  const lineStartOffsets = computeLineStartOffsets(documentText);
  let inTable = false;
  let tableHeader: string[] = [];
  let tableRows: { cells: string[]; rawLine: string; lineIndex: number }[] = [];
  let tableTitle = 'Document Table';

  const processCurrentTable = () => {
    if (tableRows.length < 2 || tableHeader.length < 2) return;

    const numCols = tableHeader.length;

    for (let colIdx = 0; colIdx < numCols; colIdx++) {
      const colName = tableHeader[colIdx] || `Column ${colIdx + 1}`;
      if (/(?:%|percent|pct|rate|ratio|margin|share)/i.test(colName) && colIdx > 0) {
        // Check if column is pure percentage breakdown
      }

      // Look for a row labeled Total / Subtotal / Net Payable
      let totalRowIndex = -1;
      let totalCellRaw = '';

      for (let r = tableRows.length - 1; r >= 0; r--) {
        const firstFewCells = tableRows[r].cells.slice(0, 3).join(' ').toLowerCase();
        if (/(?:total|subtotal|grand\s*total|net\s*(?:payable|assessed|liability|loss)|sum|aggregate)/i.test(firstFewCells)) {
          totalRowIndex = r;
          totalCellRaw = tableRows[r].cells[colIdx] || '';
          break;
        }
      }

      if (totalRowIndex > 0) {
        const parsedTotal = parseFinancialCell(totalCellRaw);
        if (!parsedTotal) continue;

        let additiveSum = 0;
        let deductionAwareSum = 0;
        let hasDeductionRow = false;
        let validItemCount = 0;
        let lastCurrency = parsedTotal.currency;
        let lastCurrencyCode = parsedTotal.currencyCode;
        let isIndian = parsedTotal.isIndianFormat;

        for (let r = 0; r < totalRowIndex; r++) {
          const rowLabel = (tableRows[r].cells[0] || '').toLowerCase();
          const cellVal = parseFinancialCell(tableRows[r].cells[colIdx] || '');
          if (cellVal && !isNaN(cellVal.value)) {
            const isDeduction =
              /^(?:less\b|deduct\b)/i.test(rowLabel) ||
              /\b(?:depreciation|salvage|excess|deductible|scrap|discount|tds|allowance)\b/i.test(rowLabel);

            additiveSum += cellVal.value;
            if (isDeduction && cellVal.value > 0) {
              hasDeductionRow = true;
              deductionAwareSum -= cellVal.value;
            } else {
              deductionAwareSum += cellVal.value;
            }

            validItemCount++;
            if (!lastCurrency && cellVal.currency) lastCurrency = cellVal.currency;
            if (!lastCurrencyCode && cellVal.currencyCode) lastCurrencyCode = cellVal.currencyCode;
            if (cellVal.isIndianFormat) isIndian = true;
          }
        }

        if (validItemCount >= 2) {
          // If deduction rows exist and net-after-deductions matches reported total, treat deduction-aware sum as canonical
          const diffAdditive = Math.abs(additiveSum - parsedTotal.value);
          const diffDeductionAware = Math.abs(deductionAwareSum - parsedTotal.value);
          const useDeductionModel = hasDeductionRow && diffDeductionAware <= diffAdditive;
          const calculatedSum = useDeductionModel ? deductionAwareSum : additiveSum;
          const diff = Math.abs(calculatedSum - parsedTotal.value);
          const hasMismatch = diff > 0.05;

          const decimals = totalCellRaw.includes('.') ? 2 : 0;
          const formattedCalculated = parsedTotal.isPercent
            ? `${calculatedSum.toFixed(decimals)}%`
            : formatCurrencyAmount(calculatedSum, {
                currencySymbol: lastCurrency,
                currencyCode: lastCurrencyCode,
                isIndianFormat: isIndian,
                decimals,
              });
          const formattedReported = parsedTotal.isPercent
            ? `${parsedTotal.value.toFixed(decimals)}%`
            : formatCurrencyAmount(parsedTotal.value, {
                currencySymbol: lastCurrency,
                currencyCode: lastCurrencyCode,
                isIndianFormat: isIndian,
                decimals,
              });

          const totalRow = tableRows[totalRowIndex];
          const lineNum = totalRow.lineIndex + 1;

          tableAudits.push({
            tableName: tableTitle,
            columnName: colName,
            calculatedSum,
            reportedSum: parsedTotal.value,
            currencySymbol: lastCurrency || lastCurrencyCode,
            difference: parsedTotal.value - calculatedSum,
            status: hasMismatch ? 'mismatch' : 'valid',
            lineNumber: lineNum,
            rawTotalCell: totalCellRaw,
            suggestedTotalCell: formattedCalculated,
          });

          if (hasMismatch) {
            const rawLine = totalRow.rawLine;
            const exactStartOffset = lineStartOffsets[totalRow.lineIndex] ?? 0;
            const fixedLine = rawLine.replace(totalCellRaw, formattedCalculated);

            issues.push({
              id: `math-table-sum-${idCounter++}`,
              category: 'data-continuity',
              severity: 'critical',
              title: `Arithmetic Mismatch in Table: ${colName}`,
              description: `In "${tableTitle}", the reported ${colName} Total (${formattedReported}) does not match the ${useDeductionModel ? 'net calculation' : 'sum'} of its row items (${formattedCalculated}). Discrepancy: ${formatCurrencyAmount(parsedTotal.value - calculatedSum, { currencySymbol: lastCurrency, currencyCode: lastCurrencyCode, isIndianFormat: isIndian, decimals: 2 })}.`,
              originalText: rawLine.trim(),
              suggestedText: fixedLine.trim(),
              startOffset: exactStartOffset,
              endOffset: exactStartOffset + rawLine.length,
              lineNumber: lineNum,
              ruleId: 'table-column-summation',
              autoApplicable: true,
              explanation: `Computed ${useDeductionModel ? 'net total' : 'sum'} of ${validItemCount} rows in column "${colName}" is ${formattedCalculated}. The reported total of ${formattedReported} is mathematically inconsistent.`,
            });
          }
        }
      }
    }

    // Horizontal Row Verification: Quantity * Rate = Total
    let qtyColIdx = -1;
    let rateColIdx = -1;
    let amtColIdx = -1;

    tableHeader.forEach((h, idx) => {
      const lower = h.toLowerCase();
      if (/(?:quantity|qty|units|nos|hours)/i.test(lower)) qtyColIdx = idx;
      if (/(?:rate|unit\s*price|price\/unit|cost\/unit|fee\/hr)/i.test(lower)) rateColIdx = idx;
      if (/(?:amount|subtotal|total\s*cost|price|net)/i.test(lower) && !/(?:unit)/i.test(lower)) amtColIdx = idx;
    });

    if (qtyColIdx >= 0 && rateColIdx >= 0 && amtColIdx >= 0) {
      for (let r = 0; r < tableRows.length; r++) {
        const row = tableRows[r];
        const firstCell = (row.cells[0] || '').toLowerCase();
        if (/(?:total|subtotal|sum|aggregate)/i.test(firstCell)) continue;

        const qty = parseFinancialCell(row.cells[qtyColIdx] || '');
        const rate = parseFinancialCell(row.cells[rateColIdx] || '');
        const amt = parseFinancialCell(row.cells[amtColIdx] || '');

        if (qty && rate && amt && qty.value > 0 && rate.value > 0) {
          const expected = qty.value * rate.value;
          const diff = Math.abs(expected - amt.value);
          if (diff > 0.5) {
            const currSym = amt.currency || rate.currency || (!amt.currencyCode && !rate.currencyCode ? '$' : undefined);
            const currCode = amt.currencyCode || rate.currencyCode;
            const isIndian = amt.isIndianFormat || rate.isIndianFormat;
            const fixedAmtStr = formatCurrencyAmount(expected, {
              currencySymbol: currSym,
              currencyCode: currCode,
              isIndianFormat: isIndian,
              decimals: row.cells[amtColIdx].includes('.') ? 2 : 0,
            });
            const rawCell = row.cells[amtColIdx];
            const exactStartOffset = lineStartOffsets[row.lineIndex] ?? 0;

            issues.push({
              id: `math-row-eq-${idCounter++}`,
              category: 'data-continuity',
              severity: 'critical',
              title: `Row Calculation Mismatch: ${row.cells[0] || 'Item'}`,
              description: `Quantity (${qty.value}) × Rate (${rate.raw}) equals ${fixedAmtStr}, but the amount is listed as ${rawCell}.`,
              originalText: row.rawLine.trim(),
              suggestedText: row.rawLine.replace(rawCell, fixedAmtStr).trim(),
              startOffset: exactStartOffset,
              endOffset: exactStartOffset + row.rawLine.length,
              lineNumber: row.lineIndex + 1,
              ruleId: 'row-multiplication-integrity',
              autoApplicable: true,
              explanation: `Itemized pricing must accurately reflect the product of Quantity and Unit Rate (${qty.value} × ${rate.value} = ${expected}).`,
            });
          }
        }
      }
    }
  };

  // Parse lines to detect tables
  for (let i = 0; i < lines.length; i++) {
    const line = lines[i].trim();

    if (/^(?:table|schedule|annexure)\s*\d*\s*[:–-]/i.test(line)) {
      tableTitle = line;
    }

    if (line.startsWith('|') && line.endsWith('|')) {
      const cells = line
        .slice(1, -1)
        .split('|')
        .map((c) => c.trim());

      if (cells.every((c) => /^[-:\s]+$/.test(c))) {
        continue;
      }

      if (!inTable) {
        inTable = true;
        tableHeader = cells;
        tableRows = [];
      } else {
        tableRows.push({ cells, rawLine: lines[i], lineIndex: i });
      }
    } else {
      if (inTable) {
        processCurrentTable();
        inTable = false;
        tableHeader = [];
        tableRows = [];
        tableTitle = 'Document Table';
      }
    }
  }

  if (inTable) {
    processCurrentTable();
  }

  return { issues, tableAudits };
}

/**
 * Intelligent Dual Expression Verification: Matches numbers written in digits with words in parentheses
 * Example: "$1,250,000 (One Million Two Hundred Thousand Dollars)" or "₹12,00,000 (Twelve Lakhs Only)"
 */
export function verifyDualNumberAndWordExpressions(rawDocumentText: string): {
  issues: QAIssue[];
  dualPairs: DualExpressionPair[];
} {
  const documentText = maskNonProse(rawDocumentText);
  const issues: QAIssue[] = [];
  let idCounter = 1;

  // Supports both international (1,250,000) and Indian (12,50,000) comma grouping plus INR/Rs.
  const dualRegex = /((?:[$€£¥₹]|Rs\.?|INR|USD|EUR|GBP)?\s*\d+(?:,\d{2,3})*(?:\.\d+)?)\s*\(\s*([a-zA-Z\s-]+?)(?:\s*(?:dollars|rupees|euros|pounds|cents|days|months|hours|percent|only))?\s*\)/gi;

  let match: RegExpExecArray | null;
  const pairs: DualExpressionPair[] = [];

  while ((match = dualRegex.exec(documentText)) !== null) {
    const rawFull = match[0];
    const numPart = match[1];
    const wordPart = match[2];

    const parsedNum = parseFlexibleNumber(numPart);
    const numericVal = parsedNum ? parsedNum.value : NaN;
    const wordsVal = wordsToNumber(wordPart);

    if (!isNaN(numericVal) && wordsVal !== null) {
      const isMatch = Math.abs(numericVal - wordsVal) < 0.01;
      const lineNum = getLineNumber(documentText, match.index);

      pairs.push({
        numericStr: numPart.trim(),
        numericVal,
        wordsStr: wordPart.trim(),
        wordsVal,
        isMatch,
        difference: numericVal - wordsVal,
        rawText: rawFull,
        lineNumber: lineNum,
      });

      if (!isMatch) {
        issues.push({
          id: `dual-expr-mismatch-${idCounter++}`,
          category: 'data-continuity',
          severity: 'critical',
          title: 'Dual Representation Mismatch (Digits vs Words)',
          description: `Numeric figure ${numPart.trim()} (${numericVal.toLocaleString()}) contradicts the written words "${wordPart.trim()}" (${wordsVal.toLocaleString()}). Discrepancy: ${Math.abs(numericVal - wordsVal).toLocaleString()}.`,
          originalText: rawFull,
          suggestedText: `${numPart.trim()} [VERIFY: words state ${wordsVal.toLocaleString()}]`,
          startOffset: match.index,
          endOffset: match.index + rawFull.length,
          lineNumber: lineNum,
          ruleId: 'dual-number-words-consistency',
          autoApplicable: false,
          explanation: `In legal contracts and technical reports, when an amount is expressed in both digits and written words, both expressions must agree precisely. Currently, digits show ${numericVal} while words evaluate to ${wordsVal}.`,
        });
      }
    }
  }

  return { issues, dualPairs: pairs };
}
