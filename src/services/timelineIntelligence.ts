import { QAIssue } from '../types';
import { getLineNumber } from './grammarRules';
import { maskNonProse } from './textSanitizer';

export interface TimelineEvent {
  id: string;
  eventType:
    | 'loss'
    | 'police'
    | 'intimation'
    | 'survey'
    | 'reinspection'
    | 'estimate'
    | 'assessment_sharing'
    | 'consent'
    | 'report'
    | 'policy_start'
    | 'policy_end'
    | 'general';
  label: string;
  rawDateStr: string;
  dateObj: Date | null;
  lineNumber: number;
  offset: number;
  snippet: string;
  anomaly?: string;
}

const MONTH_NAMES: Record<string, number> = {
  jan: 0, january: 0,
  feb: 1, february: 1,
  mar: 2, march: 2,
  apr: 3, april: 3,
  may: 4,
  jun: 5, june: 5,
  jul: 6, july: 6,
  aug: 7, august: 7,
  sep: 8, sept: 8, september: 8,
  oct: 9, october: 9,
  nov: 10, november: 10,
  dec: 11, december: 11,
};

/**
 * Robust date parser supporting DD/MM/YYYY, MM/DD/YYYY, YYYY-MM-DD, and natural text (15-Oct-2023, October 15, 2023)
 */
export function parseDocumentDate(dateStr: string): Date | null {
  const clean = dateStr
    .trim()
    .replace(/[.,;:]+$/, '')
    .replace(/(\d)(?:st|nd|rd|th)\b/gi, '$1');

  // 1. Natural date: 15 October 2023, 15-Oct-2023, Oct 15, 2023
  const naturalMatch = clean.match(/(?:(\d{1,2})[\s\/-])?([a-zA-Z]{3,9})[\s\/-](\d{1,2})?(?:,?\s*(\d{4}))/i);
  if (naturalMatch) {
    const monthStr = naturalMatch[2].toLowerCase();
    const month = MONTH_NAMES[monthStr];
    const day = parseInt(naturalMatch[1] || naturalMatch[3] || '1', 10);
    const year = parseInt(naturalMatch[4], 10);

    if (month !== undefined && !isNaN(day) && !isNaN(year) && year > 1900 && year < 2100) {
      const d = new Date(year, month, day);
      if (d.getFullYear() === year && d.getMonth() === month && d.getDate() === day) {
        return d;
      }
    }
  }

  // 2. YYYY-MM-DD
  const isoMatch = clean.match(/^(\d{4})[-\/](\d{1,2})[-\/](\d{1,2})$/);
  if (isoMatch) {
    const y = parseInt(isoMatch[1], 10);
    const m = parseInt(isoMatch[2], 10) - 1;
    const d = parseInt(isoMatch[3], 10);
    const date = new Date(y, m, d);
    if (date.getFullYear() === y && date.getMonth() === m && date.getDate() === d) {
      return date;
    }
  }

  // 3. DD/MM/YYYY or DD-MM-YYYY
  const slashMatch = clean.match(/^(\d{1,2})[-\/.](\d{1,2})[-\/.](\d{4})$/);
  if (slashMatch) {
    const p1 = parseInt(slashMatch[1], 10);
    const p2 = parseInt(slashMatch[2], 10);
    const y = parseInt(slashMatch[3], 10);

    let d = p1;
    let m = p2 - 1;
    if (p1 > 12 && p2 <= 12) {
      d = p1;
      m = p2 - 1;
    } else if (p2 > 12 && p1 <= 12) {
      m = p1 - 1;
      d = p2;
    }

    const date = new Date(y, m, d);
    if (date.getFullYear() === y && date.getMonth() === m && date.getDate() === d) {
      return date;
    }
  }

  return null;
}

/**
 * Intelligent Chronological & Causality Timeline Engine
 */
export function analyzeDocumentTimeline(rawDocumentText: string): {
  issues: QAIssue[];
  events: TimelineEvent[];
} {
  const documentText = maskNonProse(rawDocumentText);
  const issues: QAIssue[] = [];
  const events: TimelineEvent[] = [];
  let idCounter = 1;

  const DATE_MILESTONES = [
    {
      type: 'policy_start' as const,
      label: 'Policy Inception Date',
      regex: /(?:policy\s*(?:inception|period\s*from|start|commencement)|valid\s*from|effective\s*from)\s*[:=–-]?\s*([A-Za-z0-9\/\-\s,\.]{8,26})/i,
    },
    {
      type: 'policy_end' as const,
      label: 'Policy Expiry Date',
      regex: /(?:policy\s*(?:expiry|period\s*to|expiration|valid\s*upto|valid\s*to)|effective\s*to)\s*[:=–-]?\s*([A-Za-z0-9\/\-\s,\.]{8,26})/i,
    },
    {
      type: 'loss' as const,
      label: 'Date of Loss / Accident',
      regex: /(?:date\s*of\s*(?:loss|accident|incident|occurrence|damage|casualty)|loss\s*date|accident\s*date)\s*[:=–-]?\s*([A-Za-z0-9\/\-\s,\.]{8,26})/i,
    },
    {
      type: 'police' as const,
      label: 'Date of Police FIR / GD Entry',
      regex: /(?:date\s*of\s*(?:fir|police\s*report|police\s*intimation|gd\s*entry)|fir\s*date)\s*[:=–-]?\s*([A-Za-z0-9\/\-\s,\.]{8,26})/i,
    },
    {
      type: 'intimation' as const,
      label: 'Date of Claim Intimation',
      regex: /(?:date\s*of\s*(?:intimation|claim\s*intimation|notification)|intimation\s*date)\s*[:=–-]?\s*([A-Za-z0-9\/\-\s,\.]{8,26})/i,
    },
    {
      type: 'survey' as const,
      label: 'Date of Survey / Inspection',
      regex: /(?:date\s*of\s*(?:survey|initial\s*survey|inspection|assessment|site\s*visit|examination)|survey\s*date|inspection\s*date)\s*[:=–-]?\s*([A-Za-z0-9\/\-\s,\.]{8,26})/i,
    },
    {
      type: 'reinspection' as const,
      label: 'Date of Re-inspection',
      regex: /(?:date\s*of\s*(?:re-?inspection|second\s*visit|joint\s*inspection)|re-?inspection\s*date)\s*[:=–-]?\s*([A-Za-z0-9\/\-\s,\.]{8,26})/i,
    },
    {
      type: 'estimate' as const,
      label: 'Date of Repair Estimate',
      regex: /(?:date\s*of\s*(?:estimate|quotation|repair\s*estimate|bill)|estimate\s*date)\s*[:=–-]?\s*([A-Za-z0-9\/\-\s,\.]{8,26})/i,
    },
    {
      type: 'assessment_sharing' as const,
      label: 'Date of Assessment Sharing',
      regex: /(?:date\s*of\s*(?:assessment\s*sharing|sharing\s*assessment)|assessment\s*shared\s*on)\s*[:=–-]?\s*([A-Za-z0-9\/\-\s,\.]{8,26})/i,
    },
    {
      type: 'consent' as const,
      label: 'Date of Consent Receipt',
      regex: /(?:date\s*of\s*(?:consent\s*receipt|insured\s*consent|consent)|consent\s*received\s*on)\s*[:=–-]?\s*([A-Za-z0-9\/\-\s,\.]{8,26})/i,
    },
    {
      type: 'report' as const,
      label: 'Date of Report Submission',
      regex: /(?:date\s*of\s*(?:report|submission|issuance|release)|report\s*date|dated)\s*[:=–-]?\s*([A-Za-z0-9\/\-\s,\.]{8,26})/i,
    },
  ];

  // Extract milestones (collect all occurrences to spot conflicting duplicates)
  DATE_MILESTONES.forEach(({ type, label, regex }) => {
    const globalRegex = new RegExp(regex.source, 'gi');
    let match: RegExpExecArray | null;
    while ((match = globalRegex.exec(documentText)) !== null) {
      if (match[1]) {
        const rawDate = match[1]
          .trim()
          .replace(/[\r\n].*$/, '')
          .replace(/[.,;:\s]+$/, '')
          .trim();
        const parsedDate = parseDocumentDate(rawDate);
        const lineNum = getLineNumber(documentText, match.index);
        const cleanSnippet = match[0].replace(/[\r\n][\s\S]*$/, '').trim();

        events.push({
          id: `tl-event-${type}-${idCounter++}`,
          eventType: type,
          label,
          rawDateStr: rawDate,
          dateObj: parsedDate,
          lineNumber: lineNum,
          offset: match.index,
          snippet: cleanSnippet,
        });
      }
    }
  });

  // Check conflicting duplicate milestone dates across sections (e.g., two different Dates of Loss or Survey Dates)
  const eventsByType = new Map<TimelineEvent['eventType'], TimelineEvent[]>();
  events.forEach((ev) => {
    if (!ev.dateObj) return;
    const arr = eventsByType.get(ev.eventType) || [];
    arr.push(ev);
    eventsByType.set(ev.eventType, arr);
  });

  eventsByType.forEach((list) => {
    if (list.length < 2) return;
    const first = list[0];
    for (let k = 1; k < list.length; k++) {
      const other = list[k];
      if (
        first.dateObj &&
        other.dateObj &&
        Math.abs(first.dateObj.getTime() - other.dateObj.getTime()) > 12 * 3600 * 1000
      ) {
        other.anomaly = `Conflicts with earlier ${first.label} (${first.rawDateStr} on line ${first.lineNumber})`;
        issues.push({
          id: `milestone-conflict-${idCounter++}`,
          category: 'data-continuity',
          severity: 'critical',
          title: `Conflicting ${first.label} Across Sections`,
          description: `${first.label} is stated as "${first.rawDateStr}" on line ${first.lineNumber}, but later cited as "${other.rawDateStr}" on line ${other.lineNumber}.`,
          originalText: other.snippet,
          suggestedText: other.snippet.replace(other.rawDateStr, first.rawDateStr),
          startOffset: other.offset,
          endOffset: other.offset + other.snippet.length,
          lineNumber: other.lineNumber,
          ruleId: 'conflicting-milestone-date',
          autoApplicable: false,
          explanation: `Milestone dates such as Date of Loss, Policy Inception, and Inspection Date must stay identical throughout the report.`,
        });
      }
    }
  });

  // Check Calendar Impossibilities:
  // A. Day-first / numeric forms: 31-Apr-2024, 29-Feb-2023, 30/02/2024
  const invalidDateRegex = /\b(?:(31)[-\/\s](?:0?4|0?6|0?9|11|Apr(?:il)?|Jun(?:e)?|Sep(?:t(?:ember)?)?|Nov(?:ember)?)|(29|30|31)[-\/\s](?:0?2|Feb(?:ruary)?))[-\/\s](\d{4})\b/gi;
  let invMatch: RegExpExecArray | null;
  while ((invMatch = invalidDateRegex.exec(documentText)) !== null) {
    const day = parseInt(invMatch[1] || invMatch[2], 10);
    const year = parseInt(invMatch[3], 10);
    const isLeap = (year % 4 === 0 && year % 100 !== 0) || (year % 400 === 0);

    let isInvalid = false;
    let reason = '';

    if (day === 31 && invMatch[1]) {
      isInvalid = true;
      reason = 'has only 30 days';
    } else if (invMatch[2]) {
      if (day > 29) {
        isInvalid = true;
        reason = 'February never has 30 or 31 days';
      } else if (day === 29 && !isLeap) {
        isInvalid = true;
        reason = `${year} is not a leap year (February 29 does not exist)`;
      }
    }

    if (isInvalid) {
      const lineNum = getLineNumber(documentText, invMatch.index);
      issues.push({
        id: `calendar-invalid-${idCounter++}`,
        category: 'data-continuity',
        severity: 'critical',
        title: 'Non-Existent Calendar Date',
        description: `The date "${invMatch[0]}" is impossible on the calendar: ${reason}.`,
        originalText: invMatch[0],
        suggestedText: invMatch[0],
        startOffset: invMatch.index,
        endOffset: invMatch.index + invMatch[0].length,
        lineNumber: lineNum,
        ruleId: 'calendar-date-validity',
        autoApplicable: false,
        explanation: `Reports must not cite invalid dates that do not exist on the Gregorian calendar.`,
      });
    }
  }

  // B. Month-first written forms: "February 30, 2024", "April 31, 2024"
  const invalidMonthFirstRegex = /\b(?:(April|Apr|June|Jun|September|Sept|Sep|November|Nov)\s+(31)|(February|Feb)\s+(29|30|31)),?\s+(\d{4})\b/gi;
  while ((invMatch = invalidMonthFirstRegex.exec(documentText)) !== null) {
    const day = parseInt(invMatch[2] || invMatch[4], 10);
    const year = parseInt(invMatch[5], 10);
    const isLeap = (year % 4 === 0 && year % 100 !== 0) || (year % 400 === 0);

    let isInvalid = false;
    let reason = '';
    if (invMatch[2] && day === 31) {
      isInvalid = true;
      reason = `${invMatch[1]} has only 30 days`;
    } else if (invMatch[4]) {
      if (day > 29) {
        isInvalid = true;
        reason = 'February never has 30 or 31 days';
      } else if (day === 29 && !isLeap) {
        isInvalid = true;
        reason = `${year} is not a leap year (February 29 does not exist)`;
      }
    }

    if (isInvalid) {
      const lineNum = getLineNumber(documentText, invMatch.index);
      issues.push({
        id: `calendar-invalid-mf-${idCounter++}`,
        category: 'data-continuity',
        severity: 'critical',
        title: 'Non-Existent Calendar Date',
        description: `The date "${invMatch[0]}" is impossible on the calendar: ${reason}.`,
        originalText: invMatch[0],
        suggestedText: invMatch[0],
        startOffset: invMatch.index,
        endOffset: invMatch.index + invMatch[0].length,
        lineNumber: lineNum,
        ruleId: 'calendar-date-validity',
        autoApplicable: false,
        explanation: `Reports must not cite invalid dates that do not exist on the Gregorian calendar.`,
      });
    }
  }

  // C. Weekday vs. Calendar Date Validation (e.g., "Monday, October 15, 2024" -> Oct 15, 2024 was Tuesday)
  const WEEKDAYS = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];
  const weekdayDateRegex = /\b(Sunday|Monday|Tuesday|Wednesday|Thursday|Friday|Saturday),?\s+((?:(?:Jan(?:uary)?|Feb(?:ruary)?|Mar(?:ch)?|Apr(?:il)?|May|Jun(?:e)?|Jul(?:y)?|Aug(?:ust)?|Sep(?:t(?:ember)?)?|Oct(?:ober)?|Nov(?:ember)?|Dec(?:ember)?)\s+\d{1,2}(?:st|nd|rd|th)?,?\s+\d{4})|(?:\d{1,2}(?:st|nd|rd|th)?[\s\/-]+(?:Jan(?:uary)?|Feb(?:ruary)?|Mar(?:ch)?|Apr(?:il)?|May|Jun(?:e)?|Jul(?:y)?|Aug(?:ust)?|Sep(?:t(?:ember)?)?|Oct(?:ober)?|Nov(?:ember)?|Dec(?:ember)?),?\s+\d{4})|(?:\d{4}[-\/]\d{1,2}[-\/]\d{1,2})|(?:\d{1,2}[-\/.]\d{1,2}[-\/.]\d{4}))\b/gi;
  let wdMatch: RegExpExecArray | null;
  while ((wdMatch = weekdayDateRegex.exec(documentText)) !== null) {
    const statedDayRaw = wdMatch[1];
    const datePart = wdMatch[2];
    const parsed = parseDocumentDate(datePart);
    if (!parsed) continue;
    const actualWeekday = WEEKDAYS[parsed.getDay()];
    if (actualWeekday.toLowerCase() !== statedDayRaw.toLowerCase()) {
      const lineNum = getLineNumber(documentText, wdMatch.index);
      const correctedSnippet = wdMatch[0].replace(new RegExp(`^${statedDayRaw}`, 'i'), actualWeekday);
      issues.push({
        id: `weekday-mismatch-${idCounter++}`,
        category: 'data-continuity',
        severity: 'critical',
        title: `Weekday Mismatch: ${datePart} was ${actualWeekday}`,
        description: `The date expression "${wdMatch[0]}" cites ${statedDayRaw}, but ${datePart} actually fell on ${actualWeekday}.`,
        originalText: wdMatch[0],
        suggestedText: correctedSnippet,
        startOffset: wdMatch.index,
        endOffset: wdMatch.index + wdMatch[0].length,
        lineNumber: lineNum,
        ruleId: 'weekday-calendar-mismatch',
        autoApplicable: true,
        explanation: `Stated day-of-week names must match the calendar date to preserve chronological credibility.`,
      });
    }
  }

  // Cross-Validate Causality Between Milestone Dates
  const getEvent = (type: TimelineEvent['eventType']) => events.find((e) => e.eventType === type && e.dateObj !== null);

  const lossEvent = getEvent('loss');
  const intimationEvent = getEvent('intimation');
  const surveyEvent = getEvent('survey');
  const reportEvent = getEvent('report');
  const policyStart = getEvent('policy_start');
  const policyEnd = getEvent('policy_end');
  const policeEvent = getEvent('police');

  // 1. Loss Date vs Policy Period (Coverage Causality)
  if (lossEvent?.dateObj && policyEnd?.dateObj && lossEvent.dateObj > policyEnd.dateObj) {
    lossEvent.anomaly = `Loss date is after Policy Expiry date (${policyEnd.rawDateStr})`;
    issues.push({
      id: `causality-policy-expired-${idCounter++}`,
      category: 'data-continuity',
      severity: 'critical',
      title: 'Chronological Contradiction: Loss After Policy Expiry',
      description: `Date of Loss (${lossEvent.rawDateStr}) occurs AFTER the Policy Expiry Date (${policyEnd.rawDateStr}). This would signify an uncovered loss unless policy was formally renewed.`,
      originalText: lossEvent.snippet,
      suggestedText: lossEvent.snippet,
      startOffset: lossEvent.offset,
      endOffset: lossEvent.offset + lossEvent.snippet.length,
      lineNumber: lossEvent.lineNumber,
      ruleId: 'chronological-coverage-continuity',
      autoApplicable: false,
      explanation: `In claims evaluation, loss dates must strictly fall within the active policy inception and expiration timeline.`,
    });
  }

  if (lossEvent?.dateObj && policyStart?.dateObj && lossEvent.dateObj < policyStart.dateObj) {
    lossEvent.anomaly = `Loss date precedes Policy Inception date (${policyStart.rawDateStr})`;
    issues.push({
      id: `causality-policy-before-${idCounter++}`,
      category: 'data-continuity',
      severity: 'critical',
      title: 'Chronological Contradiction: Loss Before Policy Inception',
      description: `Date of Loss (${lossEvent.rawDateStr}) is recorded as occurring BEFORE Policy Inception (${policyStart.rawDateStr}).`,
      originalText: lossEvent.snippet,
      suggestedText: lossEvent.snippet,
      startOffset: lossEvent.offset,
      endOffset: lossEvent.offset + lossEvent.snippet.length,
      lineNumber: lossEvent.lineNumber,
      ruleId: 'chronological-coverage-continuity',
      autoApplicable: false,
      explanation: `A loss cannot predate policy commencement. Verify the policy schedule and loss dates.`,
    });
  }

  // 2. Loss Date vs Police / Intimation
  if (lossEvent?.dateObj && policeEvent?.dateObj && policeEvent.dateObj < lossEvent.dateObj) {
    policeEvent.anomaly = `Police report date precedes Loss Date (${lossEvent.rawDateStr})`;
    issues.push({
      id: `causality-police-before-loss-${idCounter++}`,
      category: 'data-continuity',
      severity: 'critical',
      title: 'Chronological Anomaly: Police FIR Predates Loss',
      description: `Police FIR / GD entry (${policeEvent.rawDateStr}) predates the Date of Loss (${lossEvent.rawDateStr}).`,
      originalText: policeEvent.snippet,
      suggestedText: policeEvent.snippet,
      startOffset: policeEvent.offset,
      endOffset: policeEvent.offset + policeEvent.snippet.length,
      lineNumber: policeEvent.lineNumber,
      ruleId: 'police-loss-causality',
      autoApplicable: false,
      explanation: `An incident cannot be reported to authorities prior to occurring.`,
    });
  }

  if (lossEvent?.dateObj && intimationEvent?.dateObj && intimationEvent.dateObj < lossEvent.dateObj) {
    intimationEvent.anomaly = `Claim intimation date precedes Loss Date (${lossEvent.rawDateStr})`;
  }

  // 3. Loss Date vs Survey Date (Physical Inspection Causality)
  if (lossEvent?.dateObj && surveyEvent?.dateObj && surveyEvent.dateObj < lossEvent.dateObj) {
    surveyEvent.anomaly = `Survey date precedes reported Loss Date (${lossEvent.rawDateStr})`;
    issues.push({
      id: `causality-survey-before-loss-${idCounter++}`,
      category: 'data-continuity',
      severity: 'critical',
      title: 'Chronological Anomaly: Inspection Predates Loss',
      description: `Physical survey/inspection was conducted on ${surveyEvent.rawDateStr}, which is PRIOR to the stated Date of Loss (${lossEvent.rawDateStr}).`,
      originalText: surveyEvent.snippet,
      suggestedText: surveyEvent.snippet,
      startOffset: surveyEvent.offset,
      endOffset: surveyEvent.offset + surveyEvent.snippet.length,
      lineNumber: surveyEvent.lineNumber,
      ruleId: 'inspection-loss-causality',
      autoApplicable: false,
      explanation: `A surveyor cannot inspect accidental damage before the accident occurs. Check for typographical transposition of month or day.`,
    });
  }

  // 4. Survey Date vs Report Submission Date
  if (surveyEvent?.dateObj && reportEvent?.dateObj && reportEvent.dateObj < surveyEvent.dateObj) {
    reportEvent.anomaly = `Report submission date precedes Inspection date (${surveyEvent.rawDateStr})`;
    issues.push({
      id: `causality-report-before-survey-${idCounter++}`,
      category: 'data-continuity',
      severity: 'critical',
      title: 'Chronological Anomaly: Report Issued Prior to Survey',
      description: `Final report date (${reportEvent.rawDateStr}) precedes the on-site physical survey date (${surveyEvent.rawDateStr}).`,
      originalText: reportEvent.snippet,
      suggestedText: reportEvent.snippet,
      startOffset: reportEvent.offset,
      endOffset: reportEvent.offset + reportEvent.snippet.length,
      lineNumber: reportEvent.lineNumber,
      ruleId: 'report-issuance-causality',
      autoApplicable: false,
      explanation: `Final technical and survey reports cannot be signed and issued before the physical assessment has taken place.`,
    });
  }

  // 5. Assessment Sharing vs Consent Receipt
  const sharingEvent = getEvent('assessment_sharing');
  const consentEvent = getEvent('consent');
  if (sharingEvent?.dateObj && consentEvent?.dateObj && consentEvent.dateObj < sharingEvent.dateObj) {
    consentEvent.anomaly = `Consent receipt date precedes Assessment Sharing date (${sharingEvent.rawDateStr})`;
  }

  return { issues, events };
}
