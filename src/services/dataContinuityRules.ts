import { QAIssue, DataContinuityStats } from '../types';
import { getLineNumber } from './grammarRules';
import { maskNonProse, parseFlexibleNumber, formatCurrencyAmount } from './textSanitizer';

export function checkDataContinuity(rawText: string): { issues: QAIssue[]; stats: DataContinuityStats } {
  const text = maskNonProse(rawText);
  const issues: QAIssue[] = [];
  let idCounter = 1;

  const stats: DataContinuityStats = {
    numbersChecked: 0,
    inconsistenciesDetected: 0,
    currenciesFound: [],
    unitsFound: [],
    datesFound: [],
    tablesReferenced: [],
    tablesDefined: [],
    repeatedMetricsChecked: 0,
    conflictingMetricsFound: 0,
    staleCopiedDataFound: 0,
    unchangedDefaultsFound: 0,
  };

  // 1. Percentage Breakdown Sum Validation
  // Safely scans sentences with breakdown keywords to prevent regex backtracking
  const sentenceRegex = /([^\r\n.?!]+[.?!])/g;
  let sentMatch: RegExpExecArray | null;
  while ((sentMatch = sentenceRegex.exec(text)) !== null) {
    const sentence = sentMatch[0];
    if (!/(?:breakdown|comprise|composed of|consist of|accounted for|share of|split|distribution)/i.test(sentence)) {
      continue;
    }
    const sentenceOffset = sentMatch.index;
    const pcts = [...sentence.matchAll(/(\d+(?:\.\d+)?)%/g)].map(m => parseFloat(m[1]));
    
    if (pcts.length >= 2) {
      stats.numbersChecked += pcts.length;
      const sum = pcts.reduce((acc, val) => acc + val, 0);
      // If the sentence sounds like an exhaustive breakdown and sum != 100
      if (Math.abs(sum - 100) > 0.1 && (sum > 100 || sum < 99)) {
        stats.inconsistenciesDetected++;
        issues.push({
          id: `dc-pct-${idCounter++}`,
          category: 'data-continuity',
          severity: 'critical',
          title: 'Percentage Distribution Mismatch',
          description: `The percentages in this breakdown sum to ${sum.toFixed(1)}%, which deviates from the expected 100% total (${pcts.join('% + ')}%).`,
          originalText: sentence.trim(),
          suggestedText: `${sentence.trim()} [VERIFY SUM: currently ${sum.toFixed(1)}%]`,
          startOffset: sentenceOffset,
          endOffset: sentenceOffset + sentence.length,
          lineNumber: getLineNumber(text, sentenceOffset),
          ruleId: 'percentage-breakdown-sum',
          autoApplicable: false,
          explanation: `When presenting an exhaustive categorical breakdown (comprising, distribution, split), the individual segments must logically sum to exactly 100%. Current sum is ${sum.toFixed(1)}%.`,
        });
      }
    }
  }

  // 2. Directional Contradiction (handles commas, ₹/$/€/£, and scale suffixes like $500K to $1.2M or 15 lakhs to 2 crores)
  const directionRegex = /\b(increased|rose|climbed|grown|jumped|decreased|dropped|fell|declined)\s+(?:by\s+[^,\n.]+?\s+)?from\s+((?:[$€£¥₹]|Rs\.?|INR|USD|EUR|GBP)?\s*\d+(?:,\d{2,3})*(?:\.\d+)?(?:\s*(?:lakhs?|lacs?|crores?|million|billion|thousand|M|B|k|%))?)\s+to\s+((?:[$€£¥₹]|Rs\.?|INR|USD|EUR|GBP)?\s*\d+(?:,\d{2,3})*(?:\.\d+)?(?:\s*(?:lakhs?|lacs?|crores?|million|billion|thousand|M|B|k|%))?)\b/gi;
  let dirMatch: RegExpExecArray | null;
  while ((dirMatch = directionRegex.exec(text)) !== null) {
    const [fullMatch, verb, rawStart, rawEnd] = dirMatch;
    const parsedStart = parseFlexibleNumber(rawStart);
    const parsedEnd = parseFlexibleNumber(rawEnd);
    if (!parsedStart || !parsedEnd) continue;

    const startVal = parsedStart.value;
    const endVal = parsedEnd.value;

    stats.numbersChecked += 2;
    const isUpVerb = ['increased', 'rose', 'climbed', 'grown', 'jumped'].includes(verb.toLowerCase());
    const isDownVerb = ['decreased', 'dropped', 'fell', 'declined'].includes(verb.toLowerCase());

    if (isUpVerb && endVal < startVal) {
      stats.inconsistenciesDetected++;
      const fixedVerb = verb.toLowerCase() === 'rose' ? 'fell' : 'decreased';
      const corrected = fullMatch.replace(new RegExp(`\\b${verb}\\b`, 'i'), fixedVerb);
      issues.push({
        id: `dc-dir-${idCounter++}`,
        category: 'data-continuity',
        severity: 'critical',
        title: 'Directional Numerical Contradiction',
        description: `Stated that values "${verb}" from ${rawStart.trim()} to ${rawEnd.trim()}, but ${rawEnd.trim()} is lower than ${rawStart.trim()}.`,
        originalText: fullMatch,
        suggestedText: corrected,
        startOffset: dirMatch.index,
        endOffset: dirMatch.index + fullMatch.length,
        lineNumber: getLineNumber(text, dirMatch.index),
        ruleId: 'directional-contradiction',
        autoApplicable: true,
        explanation: `A metric moving from ${rawStart.trim()} down to ${rawEnd.trim()} represents a decrease, not an increase.`,
      });
    } else if (isDownVerb && endVal > startVal) {
      stats.inconsistenciesDetected++;
      const fixedVerb = verb.toLowerCase() === 'fell' ? 'rose' : 'increased';
      const corrected = fullMatch.replace(new RegExp(`\\b${verb}\\b`, 'i'), fixedVerb);
      issues.push({
        id: `dc-dir-${idCounter++}`,
        category: 'data-continuity',
        severity: 'critical',
        title: 'Directional Numerical Contradiction',
        description: `Stated that values "${verb}" from ${rawStart.trim()} to ${rawEnd.trim()}, but ${rawEnd.trim()} is higher than ${rawStart.trim()}.`,
        originalText: fullMatch,
        suggestedText: corrected,
        startOffset: dirMatch.index,
        endOffset: dirMatch.index + fullMatch.length,
        lineNumber: getLineNumber(text, dirMatch.index),
        ruleId: 'directional-contradiction',
        autoApplicable: true,
        explanation: `A metric moving from ${rawStart.trim()} up to ${rawEnd.trim()} represents an increase, not a decrease.`,
      });
    } else if (startVal !== 0) {
      // Check stated percentage change inside the surrounding clause/sentence
      const clauseTail = text.slice(dirMatch.index, Math.min(text.length, dirMatch.index + fullMatch.length + 75)).split(/[.!?\n\r]/)[0];
      // Skip "percentage points" or "bps" so basis-point commentary doesn't falsely trigger
      if (!/\b(?:percentage\s+points?|pts|bps|basis\s+points?)\b/i.test(clauseTail)) {
        const pctMentionMatch = clauseTail.match(/\b(\d+(?:\.\d+)?)%\s*(?:increase|decrease|growth|drop|decline|rise|reduction|gain|loss|jump|fall|higher|lower)?/i);
        if (pctMentionMatch && pctMentionMatch.index !== undefined) {
          const statedPct = parseFloat(pctMentionMatch[1]);
          const actualPct = Math.abs((endVal - startVal) / startVal) * 100;
          const absDiff = Math.abs(actualPct - statedPct);
          if (absDiff > 0.6 && absDiff / (actualPct || 1) > 0.02) {
            stats.inconsistenciesDetected++;
            const roundedActual = Number.isInteger(actualPct) ? String(actualPct) : actualPct.toFixed(1).replace(/\.0$/, '');
            const snippetStart = dirMatch.index;
            const snippetEnd = dirMatch.index + Math.max(fullMatch.length, (pctMentionMatch.index ?? 0) + pctMentionMatch[0].length);
            const snippet = text.slice(snippetStart, snippetEnd);
            issues.push({
              id: `dc-pct-chg-${idCounter++}`,
              category: 'data-continuity',
              severity: 'critical',
              title: 'Stated Percentage Change Mismatch',
              description: `Moving from ${rawStart.trim()} to ${rawEnd.trim()} is a ${roundedActual}% change, not ${pctMentionMatch[1]}%.`,
              originalText: snippet,
              suggestedText: snippet.replace(`${pctMentionMatch[1]}%`, `${roundedActual}%`),
              startOffset: snippetStart,
              endOffset: snippetEnd,
              lineNumber: getLineNumber(text, snippetStart),
              ruleId: 'percentage-change-mismatch',
              autoApplicable: true,
              explanation: `Calculated rate of change |(${endVal} - ${startVal}) / ${startVal}| × 100 = ${actualPct.toFixed(2)}%, which conflicts with the stated ${statedPct}%.`,
            });
          }
        }
      }
    }
  }

  // 3. Stated Total vs Additive Components check
  // e.g. "Total of $100M ($40M ... and $45M)" or "Total of ₹1,50,000 (₹60,000 and ₹50,000)"
  const sumCheckRegex = /\b(?:total|sum|combined)\s+(?:of\s+)?((?:[$€£¥₹]|Rs\.?|INR|USD|EUR|GBP)?\s*\d+(?:,\d{2,3})*(?:\.\d+)?(?:\s*(?:lakhs?|lacs?|crores?|million|billion|thousand|M|B|k|%))?)\s*\(([^)]+)\)/gi;
  let sumMatch: RegExpExecArray | null;
  while ((sumMatch = sumCheckRegex.exec(text)) !== null) {
    const full = sumMatch[0];
    const rawTotalToken = sumMatch[1].trim();
    const parsedTotal = parseFlexibleNumber(rawTotalToken);
    if (!parsedTotal) continue;

    const parenthetical = sumMatch[2];
    const innerMatches = [...parenthetical.matchAll(/(?:[$€£¥₹]|Rs\.?|INR|USD|EUR|GBP)?\s*\d+(?:,\d{2,3})*(?:\.\d+)?(?:\s*(?:lakhs?|lacs?|crores?|million|billion|thousand|M|B|k))?/gi)];
    const innerParsed = innerMatches
      .map(m => parseFlexibleNumber(m[0]))
      .filter((p): p is NonNullable<typeof p> => p !== null);

    if (innerParsed.length >= 2) {
      const statedTotal = parsedTotal.value;
      stats.numbersChecked += innerParsed.length + 1;
      const componentSum = innerParsed.reduce((a, b) => a + b.value, 0);
      const diff = Math.abs(componentSum - statedTotal);
      if (diff > 0.05 && diff / (Math.abs(statedTotal) || 1) > 0.01) {
        stats.inconsistenciesDetected++;
        // Format componentSum matching original scale if multiplier > 1
        let suggestedTotalStr: string;
        if (parsedTotal.multiplier >= 1000) {
          const scaled = componentSum / parsedTotal.multiplier;
          const suffixMatch = rawTotalToken.match(/(lakhs?|lacs?|crores?|million|billion|thousand|M|B|k)$/i);
          const prefix = parsedTotal.currencySymbol || (parsedTotal.currencyCode ? `${parsedTotal.currencyCode} ` : '');
          suggestedTotalStr = `${prefix}${Number.isInteger(scaled) ? scaled : scaled.toFixed(2)}${suffixMatch ? (rawTotalToken.includes(' ') ? ' ' : '') + suffixMatch[1] : ''}`;
        } else {
          suggestedTotalStr = formatCurrencyAmount(componentSum, {
            currencySymbol: parsedTotal.currencySymbol,
            currencyCode: parsedTotal.currencyCode,
            isIndianFormat: parsedTotal.isIndianFormat,
            decimals: rawTotalToken.includes('.') ? 2 : 0,
          });
        }

        const formattedDisplay = formatCurrencyAmount(componentSum, {
          currencySymbol: parsedTotal.currencySymbol,
          currencyCode: parsedTotal.currencyCode,
          isIndianFormat: parsedTotal.isIndianFormat,
          decimals: rawTotalToken.includes('.') ? 2 : 0,
        });

        issues.push({
          id: `dc-sum-${idCounter++}`,
          category: 'data-continuity',
          severity: 'critical',
          title: 'Component Sum vs Stated Total Discrepancy',
          description: `Stated total is ${rawTotalToken}, but the listed components sum to ${formattedDisplay} (variance of ${formatCurrencyAmount(diff, { currencySymbol: parsedTotal.currencySymbol, isIndianFormat: parsedTotal.isIndianFormat })}).`,
          originalText: full,
          suggestedText: full.replace(rawTotalToken, suggestedTotalStr),
          startOffset: sumMatch.index,
          endOffset: sumMatch.index + full.length,
          lineNumber: getLineNumber(text, sumMatch.index),
          ruleId: 'component-sum-mismatch',
          autoApplicable: false,
          explanation: `Check whether one of the listed sub-components is misstated or if the aggregate figure requires updating.`,
        });
      }
    }
  }

  // 4. Chronological Inversions (e.g., "From 2026 to 2021" or "between 2025 and 2023")
  const yearInversionRegex = /\b(?:from|between)\s+(\d{4})\s+(?:to|and)\s+(\d{4})\b/gi;
  let yrMatch: RegExpExecArray | null;
  while ((yrMatch = yearInversionRegex.exec(text)) !== null) {
    const y1 = parseInt(yrMatch[1], 10);
    const y2 = parseInt(yrMatch[2], 10);
    if (y1 >= 1970 && y1 <= 2050 && y2 >= 1970 && y2 <= 2050) {
      if (y1 > y2) {
        stats.inconsistenciesDetected++;
        const corrected = yrMatch[0].replace(yrMatch[1], yrMatch[2]).replace(yrMatch[2], yrMatch[1]);
        issues.push({
          id: `dc-yr-${idCounter++}`,
          category: 'data-continuity',
          severity: 'critical',
          title: 'Chronological Inversion',
          description: `Start year (${y1}) is after end year (${y2}). Time periods should follow chronological sequence.`,
          originalText: yrMatch[0],
          suggestedText: corrected,
          startOffset: yrMatch.index,
          endOffset: yrMatch.index + yrMatch[0].length,
          lineNumber: getLineNumber(text, yrMatch.index),
          ruleId: 'chronological-order',
          autoApplicable: true,
          explanation: `Historical and projection timelines must proceed forward chronologically unless explicitly describing reverse order.`,
        });
      }
    }
  }

  // 5. Cross-Reference Validation stats collection (actual missing-ref issues emitted cleanly by citationIntelligence & surveyingRules)
  const definedTableRegex = /\b(Table|Figure|Exhibit|Appendix)\s+(\d+|[A-Z])(?:\s*:|\s*[-–]|\s*\n)/gi;
  let defMatch: RegExpExecArray | null;
  const definedRefs = new Set<string>();
  while ((defMatch = definedTableRegex.exec(text)) !== null) {
    const refKey = `${defMatch[1].toLowerCase()} ${defMatch[2].toLowerCase()}`;
    definedRefs.add(refKey);
    stats.tablesDefined.push(`${defMatch[1]} ${defMatch[2]}`);
  }

  const citedRefRegex = /\b(?:in|see|refer to|illustrated in|shown in|per)\s+(Table|Figure|Exhibit|Appendix)\s+(\d+|[A-Z])\b/gi;
  let citeMatch: RegExpExecArray | null;
  while ((citeMatch = citedRefRegex.exec(text)) !== null) {
    const refType = citeMatch[1];
    const refNum = citeMatch[2];
    const refKey = `${refType.toLowerCase()} ${refNum.toLowerCase()}`;
    stats.tablesReferenced.push(`${refType} ${refNum}`);

    // Emit only for Figure/Appendix here since Table/Exhibit/Annexure are tracked with full metadata in citationIntelligence
    if (
      /^(?:figure|appendix)$/i.test(refType) &&
      definedRefs.size > 0 &&
      !definedRefs.has(refKey)
    ) {
      stats.inconsistenciesDetected++;
      issues.push({
        id: `dc-ref-${idCounter++}`,
        category: 'data-continuity',
        severity: 'warning',
        title: `Unresolved Reference (${refType} ${refNum})`,
        description: `The document references "${refType} ${refNum}", but no caption or definition for "${refType} ${refNum}" exists in the text.`,
        originalText: citeMatch[0],
        suggestedText: citeMatch[0],
        startOffset: citeMatch.index,
        endOffset: citeMatch.index + citeMatch[0].length,
        lineNumber: getLineNumber(text, citeMatch.index),
        ruleId: 'broken-cross-reference',
        autoApplicable: false,
        explanation: `Reports should not contain dangling references to non-existent figures or appendices. Existing items defined: ${Array.from(definedRefs).join(', ')}.`,
      });
    }
  }

  return { issues, stats };
}
