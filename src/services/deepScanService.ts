import { QAIssue } from '../types';
import { getLineNumber } from './grammarRules';
import { maskNonProse, parseFlexibleNumber, formatCurrencyAmount } from './textSanitizer';

export interface ExtractedTableItem {
  metricName: string;
  normalizedKey: string;
  rawValue: string;
  numericValue: number;
  unit?: string;
  tableContext: string;
  rawSnippet: string;
  startOffset: number;
  endOffset: number;
  lineNumber: number;
}

export interface ExtractedTable {
  title?: string;
  headers: string[];
  items: ExtractedTableItem[];
  startOffset: number;
  endOffset: number;
  startLine: number;
  endLine: number;
  statedTotal?: {
    rawValue: string;
    numericValue: number;
    offset: number;
    line: number;
    snippet: string;
  };
  markdownRows?: Array<{
    label: string;
    cells: Array<{ raw: string; numeric: number | null; startOffset: number; endOffset: number }>;
    lineNumber: number;
  }>;
}

/**
 * Normalizes metric labels for fuzzy cross-referencing between tables and text blocks
 */
function normalizeKey(text: string): string {
  return text
    .toLowerCase()
    .replace(/\b(less|add|net|gross|the|our|total|estimated|assessed|adjusted|value|amount)\b/g, '')
    .replace(/[^a-z0-9]/g, ' ')
    .trim()
    .replace(/\s+/g, ' ');
}

/**
 * Parses numeric and monetary values with unit multipliers (including INR/Rs/lakhs/crores)
 */
function parseNumber(str: string): number | null {
  const parsed = parseFlexibleNumber(str);
  return parsed ? parsed.value : null;
}

/**
 * Extracts markdown tables and structured itemized tabular schedules from document text
 */
export function extractTablesAndSchedules(text: string): ExtractedTable[] {
  const tables: ExtractedTable[] = [];
  const lines = text.split('\n');
  let currentOffset = 0;

  let inMarkdownTable = false;
  let mdHeaders: string[] = [];
  let mdItems: ExtractedTableItem[] = [];
  let mdRows: NonNullable<ExtractedTable['markdownRows']> = [];
  let tableStartOffset = 0;
  let tableStartLine = 1;
  let tableTitle = '';

  for (let i = 0; i < lines.length; i++) {
    const line = lines[i];
    const lineOffset = currentOffset;
    const trimmed = line.trim();

    // Check for table title/header before table
    if (trimmed.startsWith('#') || trimmed.match(/^(?:table|schedule|exhibit)\s+\d+/i)) {
      tableTitle = trimmed.replace(/^[#\s]+/, '');
    }

    // A. Markdown Table: lines starting and ending with '|'
    if (trimmed.startsWith('|') && trimmed.endsWith('|') && trimmed.includes('|', 1)) {
      if (!inMarkdownTable) {
        inMarkdownTable = true;
        tableStartOffset = lineOffset;
        tableStartLine = i + 1;
        mdHeaders = trimmed
          .split('|')
          .slice(1, -1)
          .map(c => c.trim());
        mdItems = [];
        mdRows = [];
      } else if (trimmed.match(/^\|(?:\s*:?-+:?\s*\|)+$/)) {
        // Divider line, skip
      } else {
        // Data row in markdown table
        const cells = trimmed
          .split('|')
          .slice(1, -1)
          .map(c => c.trim());
        if (cells.length >= 2) {
          const rowLabel = cells[0];
          const rowParsedCells: Array<{ raw: string; numeric: number | null; startOffset: number; endOffset: number }> = [];
          let searchFrom = 0;
          // Check subsequent cells for numerical values
          for (let c = 1; c < cells.length; c++) {
            const cellVal = cells[c];
            const num = parseNumber(cellVal);
            const foundIdx = cellVal ? line.indexOf(cellVal, searchFrom) : -1;
            const cellOffset = foundIdx >= 0 ? lineOffset + foundIdx : lineOffset;
            if (foundIdx >= 0) searchFrom = foundIdx + cellVal.length;
            rowParsedCells.push({
              raw: cellVal,
              numeric: num,
              startOffset: cellOffset,
              endOffset: cellOffset + cellVal.length,
            });
            if (num !== null && num > 0) {
              mdItems.push({
                metricName: rowLabel,
                normalizedKey: normalizeKey(rowLabel),
                rawValue: cellVal,
                numericValue: num,
                tableContext: tableTitle || 'Markdown Table',
                rawSnippet: trimmed,
                startOffset: cellOffset,
                endOffset: cellOffset + cellVal.length,
                lineNumber: i + 1,
              });
            }
          }
          mdRows.push({
            label: rowLabel,
            cells: rowParsedCells,
            lineNumber: i + 1,
          });
        }
      }
    } else {
      if (inMarkdownTable) {
        // End of markdown table
        if (mdItems.length > 0) {
          tables.push({
            title: tableTitle || 'Structured Table',
            headers: mdHeaders,
            items: mdItems,
            startOffset: tableStartOffset,
            endOffset: lineOffset,
            startLine: tableStartLine,
            endLine: i,
            markdownRows: mdRows,
          });
        }
        inMarkdownTable = false;
        mdHeaders = [];
        mdItems = [];
        mdRows = [];
      }
    }

    currentOffset += line.length + 1; // +1 for newline
  }

  // Handle table at end of document
  if (inMarkdownTable && mdItems.length > 0) {
    tables.push({
      title: tableTitle || 'Structured Table',
      headers: mdHeaders,
      items: mdItems,
      startOffset: tableStartOffset,
      endOffset: text.length,
      startLine: tableStartLine,
      endLine: lines.length,
      markdownRows: mdRows,
    });
  }

  // B. Itemized Tabular Assessment / Schedule Blocks
  // Sections explicitly titled "Schedule of Assessment", "Loss Computation Table", "Cost Center Ledger", etc.
  const scheduleRegex = /(?:##\s*[^#\n\r]*?(?:schedule|computation|breakdown|ledger|matrix|summary\s+table)[^\n\r]*\n)([\s\S]*?)(?=\n##|\n#|$)/gi;
  let schedMatch: RegExpExecArray | null;

  while ((schedMatch = scheduleRegex.exec(text)) !== null) {
    const blockContent = schedMatch[1];
    const blockOffset = schedMatch.index + (schedMatch[0].length - blockContent.length);
    const blockLines = blockContent.split('\n');
    const items: ExtractedTableItem[] = [];
    let statedTotal: ExtractedTable['statedTotal'] = undefined;

    let localOffset = blockOffset;
    for (let j = 0; j < blockLines.length; j++) {
      const bLine = blockLines[j];
      const trimmedBLine = bLine.trim();

      // Look for bullet items or key-value rows like: "- Gross Loss Assessed: $140,000" or "Salvage Value: ₹12,500"
      const kvMatch = trimmedBLine.match(/^(?:[-*•]\s*)?([^:\n\r]+?)\s*:\s*((?:[$€£¥₹]|Rs\.?|INR|USD|EUR|GBP)?\s*\d+(?:,\d{2,3})*(?:\.\d+)?\s*(?:%|M|B|k|million|billion|thousand|lakhs?|lacs?|crores?|USD|EUR|GBP|INR)?)\b/i);
      if (kvMatch) {
        const rawLabel = kvMatch[1].trim();
        const rawVal = kvMatch[2].trim();
        const num = parseNumber(rawVal);
        if (num !== null && num > 0) {
          const itemOffset = localOffset + bLine.indexOf(rawVal);
          const item: ExtractedTableItem = {
            metricName: rawLabel,
            normalizedKey: normalizeKey(rawLabel),
            rawValue: rawVal,
            numericValue: num,
            tableContext: 'Schedule of Assessment / Loss Computation',
            rawSnippet: trimmedBLine,
            startOffset: itemOffset >= 0 ? itemOffset : localOffset,
            endOffset: (itemOffset >= 0 ? itemOffset : localOffset) + rawVal.length,
            lineNumber: getLineNumber(text, localOffset),
          };
          items.push(item);

          if (rawLabel.match(/\b(net|total|final|balance)\b/i)) {
            statedTotal = {
              rawValue: rawVal,
              numericValue: num,
              offset: itemOffset,
              line: item.lineNumber,
              snippet: trimmedBLine,
            };
          }
        }
      }
      localOffset += bLine.length + 1;
    }

    if (items.length >= 2) {
      tables.push({
        title: 'Schedule / Tabular Computation Block',
        headers: ['Particulars', 'Amount'],
        items,
        startOffset: blockOffset,
        endOffset: blockOffset + blockContent.length,
        startLine: getLineNumber(text, blockOffset),
        endLine: getLineNumber(text, blockOffset + blockContent.length),
        statedTotal,
      });
    }
  }

  return tables;
}

/**
 * Performs Deep Scan cross-referencing between tables and text blocks:
 * 1. Narrative Text Blocks vs Table Cell figures (flags conflicting mentions of the same item)
 * 2. Schedule Arithmetic Verification (validates Net Assessed = Gross - Deductions, or Column Sums)
 * 3. Text Block Claims vs Tabular Backing
 */
export function performDeepTableTextCrossScan(rawText: string): QAIssue[] {
  const text = maskNonProse(rawText);
  const issues: QAIssue[] = [];
  let idCounter = 1;

  const tables = extractTablesAndSchedules(text);
  if (tables.length === 0) {
    return issues;
  }

  // Collect all table items into a lookup
  const allTableItems: ExtractedTableItem[] = [];
  for (const t of tables) {
    allTableItems.push(...t.items);
  }

  // Find all narrative text blocks outside table boundaries
  const isInsideTable = (offset: number) => {
    return tables.some(t => offset >= t.startOffset && offset <= t.endOffset);
  };

  // CHECK 1: Deep Cross-Referencing Table Figures with Narrative Notes & Disclosures
  for (const tableItem of allTableItems) {
    if (tableItem.normalizedKey.length < 3) continue;

    // Build regex to find mentions of this concept in narrative text blocks
    const escapedKey = tableItem.normalizedKey.replace(/[.*+?^${}()|[\]\\]/g, '\\$&').replace(/\s+/g, '\\s+');
    const escapedMetric = tableItem.metricName.replace(/[^a-zA-Z0-9\s]/g, '').trim();

    const narrativeMentionRegex = new RegExp(
      `\\b(?:${escapedKey}${escapedMetric ? `|${escapedMetric}` : ''})\\b[^\n\r$€£¥₹\\d]{0,65}?(?:[:=–-]|was|is|at|of|less|totaling|stands at|amounted to)?\\s*((?:[$€£¥₹]|Rs\\.?|INR|USD|EUR|GBP)?\\s*\\d+(?:,\\d{2,3})*(?:\\.\\d+)?\\s*(?:M|B|k|million|billion|thousand|lakhs?|lacs?|crores?|USD|EUR|GBP|INR)?)`,
      'gi'
    );

    let match: RegExpExecArray | null;
    while ((match = narrativeMentionRegex.exec(text)) !== null) {
      const matchOffset = match.index;
      const narrativeRawVal = match[1].trim();
      const leadingWs = match[0].length - match[0].trimStart().length;
      const narrativeSnippet = match[0].trim();
      const exactStartOffset = matchOffset + leadingWs;
      const exactEndOffset = exactStartOffset + narrativeSnippet.length;
      const narrativeLine = getLineNumber(text, exactStartOffset);

      // Skip if this mention is inside the table itself
      if (isInsideTable(exactStartOffset)) {
        continue;
      }

      // Skip if the captured number is actually preceded by an identifier label (PIN, Policy, Case ID, etc.)
      const textBeforeNum = narrativeSnippet.slice(0, Math.max(0, narrativeSnippet.lastIndexOf(narrativeRawVal)));
      if (/\b(?:pin|postal|zip|case\s*id|policy|claim|licen[sc]e|chassis|engine|reg(?:istration)?|phone|tel|account|a\/c)\s*(?:no\.?|number|code|#|:)*\s*$/i.test(textBeforeNum)) {
        continue;
      }

      const narrativeNum = parseNumber(narrativeRawVal);
      if (narrativeNum === null || narrativeNum <= 0) continue;

      // Tighten unit/currency & standalone year safety to avoid comparing % or calendar years with currency amounts
      const tableIsPct = tableItem.rawValue.includes('%');
      const narrativeIsPct = narrativeRawVal.includes('%');
      if (tableIsPct !== narrativeIsPct) continue;
      if (/^(19|20)\d{2}$/.test(narrativeRawVal) && /[$€£¥₹]|Rs\.?|INR|USD|EUR|GBP/i.test(tableItem.rawValue)) {
        continue;
      }

      // Compare numeric values (tolerance for floating point)
      if (Math.abs(narrativeNum - tableItem.numericValue) > 0.01) {
        // Prevent duplicate issue for the exact same offset
        if (issues.some(iss => Math.abs(iss.startOffset - exactStartOffset) < 10)) {
          continue;
        }

        const variance = Math.abs(narrativeNum - tableItem.numericValue);
        const varianceFormatted = variance >= 1000 ? variance.toLocaleString() : variance.toString();

        issues.push({
          id: `deep-scan-table-text-diff-${idCounter++}`,
          category: 'data-continuity',
          severity: 'critical',
          title: `[Deep Scan] Table vs. Text Divergence: "${tableItem.metricName}"`,
          description: `Deep Scan detected a discrepancy for "${tableItem.metricName}": Tabular schedule defines "${tableItem.rawValue}" on line ${tableItem.lineNumber}, but narrative remarks cite "${narrativeRawVal}" on line ${narrativeLine} (Variance: ${varianceFormatted}). Tabular schedules and narrative notes must strictly reconcile.`,
          originalText: narrativeSnippet,
          suggestedText: narrativeSnippet.replace(narrativeRawVal, tableItem.rawValue),
          startOffset: exactStartOffset,
          endOffset: exactEndOffset,
          lineNumber: narrativeLine,
          ruleId: 'deep-scan-table-text-divergence',
          autoApplicable: true,
          explanation: `Rigorous cross-referencing between tables and text blocks ensures regulatory and audit compliance. When numbers differ between summary tables and explanatory text, underwriters and auditors flag reports as defective.`,
        });
      }
    }
  }

  // CHECK 2: Tabular Schedule Math & Deduction Arithmetic
  for (const table of tables) {
    if (table.items.length >= 3) {
      // Look for Gross, Less/Deductions, and Net Assessed in schedules
      const grossItem = table.items.find(i => i.metricName.match(/\b(gross\s+(?:loss|amount|revenue|total)|total\s+gross)\b/i));
      const netItem = table.items.find(i => i.metricName.match(/\b(net\s+(?:assessed|adjusted|loss|liability|claim|payable|profit|income))\b/i));
      const deductionItems = table.items.filter(i => 
        i.metricName.match(/\b(depreciation|salvage|excess|deductible|scrap|allowance|tax|discount)\b/i) ||
        i.metricName.toLowerCase().startsWith('less')
      );

      if (grossItem && netItem && deductionItems.length >= 1) {
        const totalDeductions = deductionItems.reduce((sum, item) => sum + item.numericValue, 0);
        const expectedNet = grossItem.numericValue - totalDeductions;
        const actualNet = netItem.numericValue;

        if (Math.abs(expectedNet - actualNet) > 0.05) {
          const diff = Math.abs(expectedNet - actualNet);
          const parsedNet = parseFlexibleNumber(netItem.rawValue);
          const parsedGross = parseFlexibleNumber(grossItem.rawValue);
          const formattedNet = formatCurrencyAmount(expectedNet, {
            currencySymbol: parsedNet?.currencySymbol || parsedGross?.currencySymbol,
            currencyCode: parsedNet?.currencyCode || parsedGross?.currencyCode,
            isIndianFormat: parsedNet?.isIndianFormat || parsedGross?.isIndianFormat,
            decimals: netItem.rawValue.includes('.') ? 2 : 0,
          });
          issues.push({
            id: `deep-scan-table-math-${idCounter++}`,
            category: 'data-continuity',
            severity: 'critical',
            title: `[Deep Scan] Schedule Arithmetic Variance in ${table.title}`,
            description: `Table computation arithmetic mismatch: Gross (${grossItem.rawValue}) minus deductions (${deductionItems.map(d => `${d.metricName}: ${d.rawValue}`).join(', ')}) computes to ${formattedNet}, but Net Assessed is entered as ${netItem.rawValue} (Variance of ${diff.toLocaleString()}).`,
            originalText: netItem.rawValue,
            suggestedText: formattedNet,
            startOffset: netItem.startOffset,
            endOffset: netItem.endOffset,
            lineNumber: netItem.lineNumber,
            ruleId: 'deep-scan-schedule-arithmetic',
            autoApplicable: true,
            explanation: `Insurance loss computation schedules and accounting tables must balance mathematically. Stated net totals must exactly equal gross loss minus all itemized deductions.`,
          });
        }
      }
    }

    // CHECK 3: Vertical Column Total Verification in Markdown Tables
    if (table.markdownRows && table.markdownRows.length >= 3) {
      const lastRow = table.markdownRows[table.markdownRows.length - 1];
      if (/\b(?:total|grand\s+total|sum|aggregate)\b/i.test(lastRow.label)) {
        const dataRows = table.markdownRows
          .slice(0, -1)
          .filter((r) => !/\b(?:sub-?total|subtotal)\b/i.test(r.label));
        if (dataRows.length >= 2) {
          for (let colIdx = 0; colIdx < lastRow.cells.length; colIdx++) {
            const totalCell = lastRow.cells[colIdx];
            if (totalCell.numeric === null || totalCell.raw.includes('%')) continue;
            const colHeader = table.headers[colIdx + 1] || `Column ${colIdx + 2}`;
            if (/\b(?:rate|qty|quantity|%|percent|unit|sl|s\.?no|id)\b/i.test(colHeader)) continue;

            let colSum = 0;
            let numericCount = 0;
            for (const dr of dataRows) {
              const cell = dr.cells[colIdx];
              if (cell && cell.numeric !== null && !cell.raw.includes('%')) {
                colSum += cell.numeric;
                numericCount++;
              }
            }

            if (numericCount >= 2 && Math.abs(colSum - totalCell.numeric) > 0.05) {
              const parsedTotal = parseFlexibleNumber(totalCell.raw);
              const expectedFormatted = formatCurrencyAmount(colSum, {
                currencySymbol: parsedTotal?.currencySymbol,
                currencyCode: parsedTotal?.currencyCode,
                isIndianFormat: parsedTotal?.isIndianFormat,
                decimals: totalCell.raw.includes('.') ? 2 : 0,
              });
              issues.push({
                id: `deep-scan-col-sum-${idCounter++}`,
                category: 'data-continuity',
                severity: 'critical',
                title: `[Deep Scan] Column Total Mismatch in ${table.title || 'Table'} (${colHeader})`,
                description: `Vertical sum of "${colHeader}" column across ${numericCount} rows equals ${expectedFormatted}, but stated "${lastRow.label}" row shows ${totalCell.raw} on line ${lastRow.lineNumber}.`,
                originalText: totalCell.raw,
                suggestedText: expectedFormatted,
                startOffset: totalCell.startOffset,
                endOffset: totalCell.endOffset,
                lineNumber: lastRow.lineNumber,
                ruleId: 'deep-scan-column-sum',
                autoApplicable: true,
                explanation: `Table column totals must reconcile exactly with the sum of their constituent rows.`,
              });
            }
          }
        }
      }
    }
  }

  return issues;
}
