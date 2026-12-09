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
  if (!hasValidNumberWord) return null;

  // Support trailing fractional decimals ("point five" or "point two five")
  const pointIdx = tokens.indexOf('point');
  if (pointIdx !== -1 && pointIdx < tokens.length - 1) {
    const wholeTokens = tokens.slice(0, pointIdx);
    const fracTokens = tokens.slice(pointIdx + 1);
    const wholePart = parseIntegerTokens(wholeTokens);
    let fracDigits = '';
    for (const ft of fracTokens) {
      if (SMALL_NUMBERS[ft] !== undefined && SMALL_NUMBERS[ft] < 10) {
        fracDigits += String(SMALL_NUMBERS[ft]);
      } else if (SMALL_NUMBERS[ft] !== undefined && SMALL_NUMBERS[ft] >= 10) {
        fracDigits += String(SMALL_NUMBERS[ft]);
      } else {
        break;
      }
    }
    if (wholePart !== null && fracDigits.length > 0) {
      return parseFloat(`${wholePart}.${fracDigits}`);
    }
  }

  // Support currency cents/paise ("and fifty cents", "and twenty five paise", "and 50/100")
  const rawLower = text.toLowerCase();
  const slashCentsMatch = rawLower.match(/\b(\d{1,2})\s*\/\s*100\b/);
  if (slashCentsMatch) {
    const beforeSlash = rawLower.slice(0, slashCentsMatch.index).trim();
    const wholeVal = parseIntegerTokens(
      beforeSlash.replace(/-/g, ' ').replace(/\band\b/g, ' ').replace(/[,\.]/g, '').split(/\s+/).filter(Boolean)
    );
    if (wholeVal !== null) {
      return wholeVal + parseInt(slashCentsMatch[1], 10) / 100;
    }
  }

  const centsMatch = rawLower.match(/(?:.*\band\b|.*,)\s*([a-z-]+(?:\s+[a-z-]+){0,2})\s+(cents|paise)\b/);
  if (centsMatch && centsMatch.index !== undefined) {
    const centPhrase = centsMatch[1];
    const centStart = rawLower.lastIndexOf(centPhrase);
    const wholePartStr = rawLower.slice(0, centStart).replace(/\band\s*$/i, '');
    const wholeTokens = wholePartStr
      .replace(/-/g, ' ')
      .replace(/\band\b/g, ' ')
      .replace(/[,\.]/g, '')
      .trim()
      .split(/\s+/)
      .filter(Boolean);
    const centTokens = centPhrase
      .replace(/-/g, ' ')
      .trim()
      .split(/\s+/)
      .filter(Boolean);
    const wholeVal = parseIntegerTokens(wholeTokens);
    const centVal = parseIntegerTokens(centTokens);
    if (wholeVal !== null && centVal !== null && centVal < 100) {
      return wholeVal + centVal / 100;
    }
  }

  return total;
}

function parseIntegerTokens(tokens: string[]): number | null {
  if (tokens.length === 0) return null;
  let total = 0;
  let currentGroup = 0;
  let hasValid = false;
  for (const token of tokens) {
    if (SMALL_NUMBERS[token] !== undefined) {
      currentGroup += SMALL_NUMBERS[token];
      hasValid = true;
    } else if (token === 'hundred') {
      currentGroup = (currentGroup || 1) * 100;
      hasValid = true;
    } else if (MAGNITUDES[token] !== undefined) {
      total += (currentGroup || 1) * MAGNITUDES[token];
      currentGroup = 0;
      hasValid = true;
    }
  }
  return hasValid ? total + currentGroup : null;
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

    // Classify summary rows up front so Subtotals never double-count into Grand Totals
    const rowRoles = tableRows.map((row) => {
      const label = row.cells.slice(0, 3).join(' ').toLowerCase();
      const isGrandOrNetTotal =
        /\b(?:grand\s*total|net\s*(?:payable|assessed|liability|loss|total)|final\s*total|total\s*(?:payable|amount|cost|revenue))\b/i.test(label) ||
        (/^(?:total|sum|aggregate)\b/i.test((row.cells[0] || '').trim()) && !/\bsub[-\s]?total\b/i.test(label));
      const isSubtotal = !isGrandOrNetTotal && /\b(?:sub[-\s]?total|gross\s*total|section\s*total)\b/i.test(label);
      return { isGrandOrNetTotal, isSubtotal };
    });

    for (let colIdx = 0; colIdx < numCols; colIdx++) {
      const colName = tableHeader[colIdx] || `Column ${colIdx + 1}`;
      const isBreakdownPctCol =
        /(?:%|percent|pct|share|weight|allocation)/i.test(colName) &&
        !/(?:tax|gst|vat|discount|depreciation|margin|growth|change|rate|roi|apr|interest)/i.test(colName) &&
        colIdx > 0;

      const summaryIndices: number[] = [];
      for (let r = 0; r < tableRows.length; r++) {
        if (rowRoles[r].isSubtotal || rowRoles[r].isGrandOrNetTotal) {
          summaryIndices.push(r);
        }
      }

      let checkedSummaryForCol = 0;

      if (summaryIndices.length > 0) {
        let lastSectionStart = 0;
        const subtotalIndicesSeen = new Set<number>();

        for (const summaryIdx of summaryIndices) {
          const isSub = rowRoles[summaryIdx].isSubtotal;
          const totalCellRaw = tableRows[summaryIdx].cells[colIdx] || '';
          const parsedTotal = parseFinancialCell(totalCellRaw);

          if (parsedTotal) {
            checkedSummaryForCol++;
            const rangeStart = isSub ? lastSectionStart : 0;
            let additiveSum = 0;
            let deductionAwareSum = 0;
            let hasDeductionRow = false;
            let validItemCount = 0;
            let lastCurrency = parsedTotal.currency;
            let lastCurrencyCode = parsedTotal.currencyCode;
            let isIndian = parsedTotal.isIndianFormat;

            for (let r = rangeStart; r < summaryIdx; r++) {
              // Skip intermediate subtotal / prior summary rows so Grand Total never double-counts them
              if (!isSub && (subtotalIndicesSeen.has(r) || rowRoles[r].isSubtotal || rowRoles[r].isGrandOrNetTotal)) {
                continue;
              }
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

              const totalRow = tableRows[summaryIdx];
              const lineNum = totalRow.lineIndex + 1;

              tableAudits.push({
                tableName: tableTitle,
                columnName: isSub ? `${colName} (${totalRow.cells[0] || 'Subtotal'})` : colName,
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
                  description: `In "${tableTitle}", the reported ${colName} ${isSub ? 'Subtotal' : 'Total'} (${formattedReported}) does not match the ${useDeductionModel ? 'net calculation' : 'sum'} of its ${isSub ? 'section items' : 'row items'} (${formattedCalculated}). Discrepancy: ${formatCurrencyAmount(parsedTotal.value - calculatedSum, { currencySymbol: lastCurrency, currencyCode: lastCurrencyCode, isIndianFormat: isIndian, decimals: 2 })}.`,
                  originalText: rawLine.trim(),
                  suggestedText: fixedLine.trim(),
                  startOffset: exactStartOffset,
                  endOffset: exactStartOffset + rawLine.length,
                  lineNumber: lineNum,
                  ruleId: 'table-column-summation',
                  autoApplicable: true,
                  explanation: `Computed ${useDeductionModel ? 'net total' : 'sum'} of ${validItemCount} rows in column "${colName}" is ${formattedCalculated}. The reported figure of ${formattedReported} is mathematically inconsistent.`,
                });
              }
            }
          }

          if (isSub) {
            subtotalIndicesSeen.add(summaryIdx);
            lastSectionStart = summaryIdx + 1;
          }
        }
      }

      if (isBreakdownPctCol && checkedSummaryForCol === 0) {
        // Table Percentage Share/Allocation Column Check (no summary total cell in this column)
        const pctVals: number[] = [];
        let lastDataRowIdx = -1;
        for (let r = 0; r < tableRows.length; r++) {
          if (rowRoles[r].isSubtotal || rowRoles[r].isGrandOrNetTotal) continue;
          const cell = parseFinancialCell(tableRows[r].cells[colIdx] || '');
          if (cell && !isNaN(cell.value)) {
            pctVals.push(cell.value);
            lastDataRowIdx = r;
          }
        }
        if (pctVals.length >= 3 && lastDataRowIdx >= 0) {
          const sum = pctVals.reduce((a, b) => a + b, 0);
          if (sum >= 85 && sum <= 115 && Math.abs(sum - 100) > 0.5) {
            const lastRow = tableRows[lastDataRowIdx];
            const exactStartOffset = lineStartOffsets[lastRow.lineIndex] ?? 0;
            issues.push({
              id: `math-table-pct-${idCounter++}`,
              category: 'data-continuity',
              severity: 'warning',
              title: `Table Percentage Allocation Mismatch: ${colName}`,
              description: `In "${tableTitle}", column "${colName}" rows sum to ${sum.toFixed(1)}% instead of 100.0%.`,
              originalText: lastRow.rawLine.trim(),
              suggestedText: lastRow.rawLine.trim(),
              startOffset: exactStartOffset,
              endOffset: exactStartOffset + lastRow.rawLine.length,
              lineNumber: lastRow.lineIndex + 1,
              ruleId: 'table-percentage-sum',
              autoApplicable: false,
              explanation: `Allocation or share percentage columns (${pctVals.map(v => `${v}%`).join(' + ')}) should sum to 100%.`,
            });
          }
        }
      }
    }

    // Horizontal Row Verification:
    // A) Quantity * Rate = Amount
    // B) Base/Gross ± Tax/GST/VAT/Discount/Depreciation (% or Amount) = Net/Total
    let qtyColIdx = -1;
    let rateColIdx = -1;
    let amtColIdx = -1;
    let baseColIdx = -1;
    let taxPctColIdx = -1;
    let taxAmtColIdx = -1;
    let discountPctColIdx = -1;
    let discountAmtColIdx = -1;
    let netColIdx = -1;

    tableHeader.forEach((h, idx) => {
      const lower = h.toLowerCase();
      if (/(?:quantity|qty|units|nos|hours)/i.test(lower)) qtyColIdx = idx;
      if (/(?:rate|unit\s*price|price\/unit|cost\/unit|fee\/hr)/i.test(lower)) rateColIdx = idx;
      if (/(?:amount|subtotal|total\s*cost|price|net)/i.test(lower) && !/(?:unit)/i.test(lower)) amtColIdx = idx;
      if (/(?:base|gross|assessed\s*loss|sub[-\s]?total|value|before\s*tax|taxable)/i.test(lower)) baseColIdx = idx;
      if (/(?:tax|gst|vat).*(?:%|pct|rate)|(?:%|pct).*(?:tax|gst|vat)/i.test(lower)) taxPctColIdx = idx;
      else if (/\b(?:tax|gst|vat)\b/i.test(lower) && !/%/.test(lower)) taxAmtColIdx = idx;
      if (/(?:discount|depreciation|dep\.?).*(?:%|pct)|(?:%|pct).*(?:discount|depreciation)/i.test(lower)) discountPctColIdx = idx;
      else if (/\b(?:discount|depreciation|salvage|excess|deductible)\b/i.test(lower) && !/%/.test(lower)) discountAmtColIdx = idx;
      if (/\b(?:net|payable|final|after\s*tax|grand\s*total|total\s*(?:amount|payable))\b/i.test(lower)) netColIdx = idx;
    });

    if (qtyColIdx >= 0 && rateColIdx >= 0 && amtColIdx >= 0) {
      for (let r = 0; r < tableRows.length; r++) {
        const row = tableRows[r];
        if (rowRoles[r].isSubtotal || rowRoles[r].isGrandOrNetTotal) continue;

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

    // B) Horizontal Tax / Discount / Depreciation -> Net verification
    if (baseColIdx >= 0 && netColIdx >= 0 && baseColIdx !== netColIdx && (taxPctColIdx >= 0 || taxAmtColIdx >= 0 || discountPctColIdx >= 0 || discountAmtColIdx >= 0)) {
      for (let r = 0; r < tableRows.length; r++) {
        const row = tableRows[r];
        if (rowRoles[r].isSubtotal || rowRoles[r].isGrandOrNetTotal) continue;

        const base = parseFinancialCell(row.cells[baseColIdx] || '');
        const net = parseFinancialCell(row.cells[netColIdx] || '');
        if (!base || !net || base.value <= 0) continue;

        let expectedNet = base.value;
        let formulaParts: string[] = [base.raw];

        if (discountPctColIdx >= 0) {
          const discPct = parseFinancialCell(row.cells[discountPctColIdx] || '');
          if (discPct && discPct.value >= 0 && discPct.value <= 100) {
            const discVal = expectedNet * (discPct.value / 100);
            expectedNet -= discVal;
            formulaParts.push(`- ${discPct.value}%`);
          }
        } else if (discountAmtColIdx >= 0) {
          const discAmt = parseFinancialCell(row.cells[discountAmtColIdx] || '');
          if (discAmt && discAmt.value >= 0) {
            expectedNet -= discAmt.value;
            formulaParts.push(`- ${discAmt.raw}`);
          }
        }

        if (taxPctColIdx >= 0) {
          const taxPct = parseFinancialCell(row.cells[taxPctColIdx] || '');
          if (taxPct && taxPct.value >= 0 && taxPct.value <= 100) {
            const taxVal = expectedNet * (taxPct.value / 100);
            expectedNet += taxVal;
            formulaParts.push(`+ ${taxPct.value}% tax`);
          }
        } else if (taxAmtColIdx >= 0) {
          const taxAmt = parseFinancialCell(row.cells[taxAmtColIdx] || '');
          if (taxAmt && taxAmt.value >= 0) {
            expectedNet += taxAmt.value;
            formulaParts.push(`+ ${taxAmt.raw}`);
          }
        }

        if (formulaParts.length >= 2 && Math.abs(expectedNet - net.value) > 0.5) {
          const currSym = net.currency || base.currency;
          const currCode = net.currencyCode || base.currencyCode;
          const isIndian = net.isIndianFormat || base.isIndianFormat;
          const fixedNetStr = formatCurrencyAmount(expectedNet, {
            currencySymbol: currSym,
            currencyCode: currCode,
            isIndianFormat: isIndian,
            decimals: row.cells[netColIdx].includes('.') ? 2 : 0,
          });
          const rawNetCell = row.cells[netColIdx];
          const exactStartOffset = lineStartOffsets[row.lineIndex] ?? 0;

          issues.push({
            id: `math-row-net-${idCounter++}`,
            category: 'data-continuity',
            severity: 'critical',
            title: `Horizontal Tax/Discount Calculation Error: ${row.cells[0] || 'Row'}`,
            description: `${formulaParts.join(' ')} equals ${fixedNetStr}, but "${tableHeader[netColIdx]}" is listed as ${rawNetCell}.`,
            originalText: row.rawLine.trim(),
            suggestedText: row.rawLine.replace(rawNetCell, fixedNetStr).trim(),
            startOffset: exactStartOffset,
            endOffset: exactStartOffset + row.rawLine.length,
            lineNumber: row.lineIndex + 1,
            ruleId: 'row-tax-discount-integrity',
            autoApplicable: true,
            explanation: `The net figure in column "${tableHeader[netColIdx]}" must equal the base amount adjusted by the stated tax/discount/depreciation.`,
          });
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
 * Verifies explicit arithmetic equations and percentage-of expressions written directly in prose/bullets:
 * e.g. "$120,000 + $45,000 = $170,000", "12 × $450 = $5,800", "18% of $250,000 = $48,000"
 */
export function verifyInlineEquations(rawDocumentText: string): QAIssue[] {
  const documentText = maskNonProse(rawDocumentText);
  const issues: QAIssue[] = [];
  let idCounter = 1;

  const numToken = String.raw`(?:[$€£¥₹]|Rs\.?|INR|USD|EUR|GBP)?\s*\d+(?:,\d{2,3})*(?:\.\d+)?(?:\s*(?:lakhs?|lacs?|crores?|million|billion|thousand|M|B|k))?`;

  // 1. Binary equation: A (+|-|*|×|/) B = C
  const binaryEqRegex = new RegExp(
    `(${numToken})\\s*([+\\-*×÷/])\\s*(${numToken})\\s*(?:=|equals)\\s*(${numToken})`,
    'gi'
  );
  let match: RegExpExecArray | null;
  while ((match = binaryEqRegex.exec(documentText)) !== null) {
    const [full, rawA, op, rawB, rawRes] = match;
    const a = parseFlexibleNumber(rawA);
    const b = parseFlexibleNumber(rawB);
    const res = parseFlexibleNumber(rawRes);
    if (!a || !b || !res) continue;

    // Skip date/version-like tokens (e.g. "2024 - 2025 = ...") unless clearly currency or realistic math
    if (op === '/' && b.value === 0) continue;
    if (op === '-' && a.value >= 1900 && a.value <= 2099 && b.value >= 1900 && b.value <= 2099 && !a.currencySymbol && !b.currencySymbol) {
      continue;
    }

    let expected: number;
    if (op === '+') expected = a.value + b.value;
    else if (op === '-') expected = a.value - b.value;
    else if (op === '*' || op === '×') expected = a.value * b.value;
    else expected = a.value / b.value;

    const diff = Math.abs(expected - res.value);
    const tol = Math.max(0.05, Math.abs(expected) * 0.002);
    if (diff > tol) {
      const currSym = res.currencySymbol || a.currencySymbol || b.currencySymbol;
      const currCode = res.currencyCode || a.currencyCode || b.currencyCode;
      const isIndian = res.isIndianFormat || a.isIndianFormat || b.isIndianFormat;
      const decimals = rawRes.includes('.') ? 2 : (Number.isInteger(expected) ? 0 : 2);
      const formattedExpected = formatCurrencyAmount(expected, {
        currencySymbol: currSym,
        currencyCode: currCode,
        isIndianFormat: isIndian,
        decimals,
      });

      issues.push({
        id: `math-inline-eq-${idCounter++}`,
        category: 'data-continuity',
        severity: 'critical',
        title: 'Inline Arithmetic Mismatch',
        description: `Equation "${rawA.trim()} ${op} ${rawB.trim()}" evaluates to ${formattedExpected}, but is stated as ${rawRes.trim()}.`,
        originalText: full,
        suggestedText: full.replace(rawRes.trim(), formattedExpected),
        startOffset: match.index,
        endOffset: match.index + full.length,
        lineNumber: getLineNumber(documentText, match.index),
        ruleId: 'inline-arithmetic-mismatch',
        autoApplicable: true,
        explanation: `Direct prose calculation ${a.value} ${op} ${b.value} = ${expected} disagrees with the reported result ${res.value}.`,
      });
    }
  }

  // 2. Percentage-of equation: "X% of Y = Z" or "X% of Y is Z"
  const pctOfRegex = new RegExp(
    `\\b(\\d+(?:\\.\\d+)?)%\\s+of\\s+(${numToken})\\s*(?:=|equals|is)\\s*(${numToken})`,
    'gi'
  );
  while ((match = pctOfRegex.exec(documentText)) !== null) {
    const [full, rawPct, rawBase, rawRes] = match;
    const pct = parseFloat(rawPct);
    const base = parseFlexibleNumber(rawBase);
    const res = parseFlexibleNumber(rawRes);
    if (isNaN(pct) || !base || !res) continue;

    const expected = base.value * (pct / 100);
    const diff = Math.abs(expected - res.value);
    const tol = Math.max(0.05, Math.abs(expected) * 0.005);
    if (diff > tol) {
      const currSym = res.currencySymbol || base.currencySymbol;
      const currCode = res.currencyCode || base.currencyCode;
      const isIndian = res.isIndianFormat || base.isIndianFormat;
      const decimals = rawRes.includes('.') ? 2 : (Number.isInteger(expected) ? 0 : 2);
      const formattedExpected = formatCurrencyAmount(expected, {
        currencySymbol: currSym,
        currencyCode: currCode,
        isIndianFormat: isIndian,
        decimals,
      });

      issues.push({
        id: `math-pct-of-${idCounter++}`,
        category: 'data-continuity',
        severity: 'critical',
        title: 'Percentage Calculation Mismatch',
        description: `${rawPct}% of ${rawBase.trim()} equals ${formattedExpected}, not ${rawRes.trim()}.`,
        originalText: full,
        suggestedText: full.replace(rawRes.trim(), formattedExpected),
        startOffset: match.index,
        endOffset: match.index + full.length,
        lineNumber: getLineNumber(documentText, match.index),
        ruleId: 'inline-percentage-mismatch',
        autoApplicable: true,
        explanation: `${rawPct}% × ${base.value} evaluates to ${expected}, which differs from ${res.value}.`,
      });
    }
  }

  return issues;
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

  // Supports both international (1,250,000) and Indian (12,50,000) comma grouping plus INR/Rs. and cents/paise/fractions
  const dualRegex = /((?:[$€£¥₹]|Rs\.?|INR|USD|EUR|GBP)?\s*\d+(?:,\d{2,3})*(?:\.\d+)?)\s*\(\s*([a-zA-Z\s-]+?(?:\s+and\s+(?:[a-zA-Z\s-]+?\s+(?:cents|paise)|\d{1,2}\/100))?)(?:\s*(?:dollars|rupees|euros|pounds|days|months|hours|percent|only))*\s*\)/gi;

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
