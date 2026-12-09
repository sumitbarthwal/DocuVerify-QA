import { QAIssue } from '../types';
import { maskNonProse } from './textSanitizer';

interface SimpleReplacementRule {
  pattern: RegExp;
  title: string;
  description: string;
  replacement: string | ((match: string, ...args: any[]) => string);
  severity: 'critical' | 'warning' | 'suggestion';
  ruleId: string;
}

// High-confidence commonly confused words and typos
const TYPOS_AND_CONFUSIONS: Array<{
  regex: RegExp;
  fix: string | ((m: string) => string);
  title: string;
  desc: string;
  severity: 'critical' | 'warning';
}> = [
  {
    regex: /\b(definately|definitly)\b/gi,
    fix: (m) => preserveCase(m, 'definitely'),
    title: 'Spelling Correction',
    desc: 'Misspelling of "definitely".',
    severity: 'critical',
  },
  {
    regex: /\b(seperate|seperately)\b/gi,
    fix: (m) => m.toLowerCase().includes('ly') ? preserveCase(m, 'separately') : preserveCase(m, 'separate'),
    title: 'Spelling Correction',
    desc: 'Misspelling of "separate".',
    severity: 'critical',
  },
  {
    regex: /\b(occured|occurrance|occurance)\b/gi,
    fix: (m) => m.toLowerCase().includes('ance') ? preserveCase(m, 'occurrence') : preserveCase(m, 'occurred'),
    title: 'Spelling Correction',
    desc: 'Spelling error in "occurred" or "occurrence".',
    severity: 'critical',
  },
  {
    regex: /\b(recieve|recieved|recieving)\b/gi,
    fix: (m) => {
      if (m.toLowerCase().endsWith('ing')) return preserveCase(m, 'receiving');
      if (m.toLowerCase().endsWith('ed')) return preserveCase(m, 'received');
      return preserveCase(m, 'receive');
    },
    title: 'Spelling Correction ("i before e")',
    desc: 'Misspelling of "receive". Remember: "i before e except after c".',
    severity: 'critical',
  },
  {
    regex: /\b(untill)\b/gi,
    fix: (m) => preserveCase(m, 'until'),
    title: 'Spelling Correction',
    desc: '"until" is spelled with a single "l".',
    severity: 'critical',
  },
  {
    regex: /\b(enviroment|enviromental)\b/gi,
    fix: (m) => m.toLowerCase().endsWith('al') ? preserveCase(m, 'environmental') : preserveCase(m, 'environment'),
    title: 'Spelling Correction',
    desc: 'Missing "n" in "environment".',
    severity: 'critical',
  },
  {
    regex: /\b(goverment)\b/gi,
    fix: (m) => preserveCase(m, 'government'),
    title: 'Spelling Correction',
    desc: 'Missing "n" in "government".',
    severity: 'critical',
  },
  {
    regex: /\b(maintainance)\b/gi,
    fix: (m) => preserveCase(m, 'maintenance'),
    title: 'Spelling Correction',
    desc: 'Misspelling of "maintenance".',
    severity: 'critical',
  },
  {
    regex: /\b(accomodate|accomodation)\b/gi,
    fix: (m) => m.toLowerCase().endsWith('ion') ? preserveCase(m, 'accommodation') : preserveCase(m, 'accommodate'),
    title: 'Spelling Correction',
    desc: '"accommodate" requires double "c" and double "m".',
    severity: 'critical',
  },
  {
    regex: /\b(priviledge|priviledged)\b/gi,
    fix: (m) => m.toLowerCase().endsWith('ed') ? preserveCase(m, 'privileged') : preserveCase(m, 'privilege'),
    title: 'Spelling Correction',
    desc: 'Misspelling of "privilege".',
    severity: 'critical',
  },
  {
    regex: /\b(arguement|arguements)\b/gi,
    fix: (m) => m.toLowerCase().endsWith('s') ? preserveCase(m, 'arguments') : preserveCase(m, 'argument'),
    title: 'Spelling Correction',
    desc: 'Drop the "e" in "argument".',
    severity: 'critical',
  },
  {
    regex: /\b(alot)\b/gi,
    fix: (m) => preserveCase(m, 'a lot'),
    title: 'Two Words Required',
    desc: '"a lot" is always two words, not "alot".',
    severity: 'critical',
  },
  {
    regex: /\b(inorder to)\b/gi,
    fix: (m) => preserveCase(m, 'in order to'),
    title: 'Spacing Correction',
    desc: '"in order to" should be written as separate words.',
    severity: 'warning',
  },
  {
    regex: /\b(their is|their are)\b/gi,
    fix: (m) => m.toLowerCase().includes('are') ? preserveCase(m, 'there are') : preserveCase(m, 'there is'),
    title: 'Homophone Confusion (their vs there)',
    desc: 'Possessive "their" used instead of existential "there".',
    severity: 'critical',
  },
  {
    regex: /\b(its a|its an|its not|its been)\b/gi,
    fix: (m) => `it's ${m.slice(4)}`,
    title: 'Contraction Apostrophe (it\'s vs its)',
    desc: 'Use "it\'s" for "it is" or "it has". "Its" is the possessive pronoun.',
    severity: 'warning',
  },
  {
    regex: /\b(lead to the|has lead to|have lead to|had lead to)\b/gi,
    fix: (m) => m.replace(/lead/i, (w) => preserveCase(w, 'led')),
    title: 'Past Tense (led vs lead)',
    desc: 'The past tense of "lead" is spelled "led".',
    severity: 'critical',
  },
  {
    regex: /\b(more then|less then|better then|worse then|greater then|higher then|lower then)\b/gi,
    fix: (m) => m.replace(/then/i, (w) => preserveCase(w, 'than')),
    title: 'Comparison (than vs then)',
    desc: 'Use "than" for comparisons. "Then" relates to time sequence.',
    severity: 'critical',
  },
  {
    regex: /\b(effecting the outcome|effecting our|effecting results)\b/gi,
    fix: (m) => m.replace(/effecting/i, (w) => preserveCase(w, 'affecting')),
    title: 'Word Choice (affect vs effect)',
    desc: '"Affect" is generally a verb meaning to influence; "effect" is typically a noun meaning result.',
    severity: 'warning',
  },
  {
    regex: /\b(teh)\b/gi,
    fix: (m) => preserveCase(m, 'the'),
    title: 'Spelling Correction',
    desc: 'Common transposition typo for "the".',
    severity: 'critical',
  },
  {
    regex: /\b(reccomend|reccommended|reccommendation)\b/gi,
    fix: (m) => {
      const lower = m.toLowerCase();
      if (lower.endsWith('tion')) return preserveCase(m, 'recommendation');
      if (lower.endsWith('ed')) return preserveCase(m, 'recommended');
      return preserveCase(m, 'recommend');
    },
    title: 'Spelling Correction',
    desc: '"recommend" has one "c" and double "m".',
    severity: 'critical',
  },
  {
    regex: /\b(neccessary|necesary)\b/gi,
    fix: (m) => preserveCase(m, 'necessary'),
    title: 'Spelling Correction',
    desc: '"necessary" has one "c" and double "s".',
    severity: 'critical',
  },
  {
    regex: /\b(succesful|succesfully|sucessful)\b/gi,
    fix: (m) => m.toLowerCase().endsWith('ly') ? preserveCase(m, 'successfully') : preserveCase(m, 'successful'),
    title: 'Spelling Correction',
    desc: '"successful" requires double "c" and double "s".',
    severity: 'critical',
  },
  {
    regex: /\b(benifit|benifits|benifited)\b/gi,
    fix: (m) => {
      const lower = m.toLowerCase();
      if (lower.endsWith('ed')) return preserveCase(m, 'benefited');
      if (lower.endsWith('s')) return preserveCase(m, 'benefits');
      return preserveCase(m, 'benefit');
    },
    title: 'Spelling Correction',
    desc: 'Misspelling of "benefit".',
    severity: 'critical',
  },
  {
    regex: /\b(commitee|comittee)\b/gi,
    fix: (m) => preserveCase(m, 'committee'),
    title: 'Spelling Correction',
    desc: '"committee" requires double "m", double "t", and double "e".',
    severity: 'critical',
  },
  {
    regex: /\b(consistant|consistantly)\b/gi,
    fix: (m) => m.toLowerCase().endsWith('ly') ? preserveCase(m, 'consistently') : preserveCase(m, 'consistent'),
    title: 'Spelling Correction',
    desc: '"consistent" ends in "-ent", not "-ant".',
    severity: 'critical',
  },
  {
    regex: /\b(discrepency|discrepencies)\b/gi,
    fix: (m) => m.toLowerCase().endsWith('ies') ? preserveCase(m, 'discrepancies') : preserveCase(m, 'discrepancy'),
    title: 'Spelling Correction',
    desc: '"discrepancy" is spelled with "-ancy".',
    severity: 'critical',
  },
  {
    regex: /\b(existance|independant|independantly|persistant)\b/gi,
    fix: (m) => {
      const lower = m.toLowerCase();
      if (lower === 'existance') return preserveCase(m, 'existence');
      if (lower === 'persistant') return preserveCase(m, 'persistent');
      return lower.endsWith('ly') ? preserveCase(m, 'independently') : preserveCase(m, 'independent');
    },
    title: 'Spelling Correction',
    desc: 'Suffix uses "-ence"/"-ent" rather than "-ance"/"-ant".',
    severity: 'critical',
  },
  {
    regex: /\b(guarentee|guarenteed|guarentees)\b/gi,
    fix: (m) => {
      const lower = m.toLowerCase();
      if (lower.endsWith('ed')) return preserveCase(m, 'guaranteed');
      if (lower.endsWith('s')) return preserveCase(m, 'guarantees');
      return preserveCase(m, 'guarantee');
    },
    title: 'Spelling Correction',
    desc: 'Misspelling of "guarantee".',
    severity: 'critical',
  },
  {
    regex: /\b(liason|noticable|noticably|paralell|questionaire|refered|transfered|withold|witholding|assesment|managment|developement|knowlege|calender|grammer|proceedure)\b/gi,
    fix: (m) => {
      const map: Record<string, string> = {
        liason: 'liaison',
        noticable: 'noticeable',
        noticably: 'noticeably',
        paralell: 'parallel',
        questionaire: 'questionnaire',
        refered: 'referred',
        transfered: 'transferred',
        withold: 'withhold',
        witholding: 'withholding',
        assesment: 'assessment',
        managment: 'management',
        developement: 'development',
        knowlege: 'knowledge',
        calender: 'calendar',
        grammer: 'grammar',
        proceedure: 'procedure',
      };
      return preserveCase(m, map[m.toLowerCase()] || m);
    },
    title: 'Spelling Correction',
    desc: 'Common corporate/technical spelling typo.',
    severity: 'critical',
  },
  {
    regex: /\b(inaddition|aswell|eachother|infact)\b/gi,
    fix: (m) => {
      const map: Record<string, string> = {
        inaddition: 'in addition',
        aswell: 'as well',
        eachother: 'each other',
        infact: 'in fact',
      };
      return preserveCase(m, map[m.toLowerCase()] || m);
    },
    title: 'Missing Word Space',
    desc: 'This phrase must be separated into two words.',
    severity: 'warning',
  },
  {
    regex: /\b(comprise|comprises)\s+of\b/gi,
    fix: (m) => m.replace(/\s+of\b/i, ''),
    title: 'Grammar Usage ("comprise of")',
    desc: '"Comprise" means "include" or "consist of"; omit "of" after "comprise".',
    severity: 'warning',
  },
  {
    regex: /\b(between you and I)\b/gi,
    fix: (m) => m.replace(/\bI$/, 'me'),
    title: 'Pronoun Case ("between you and me")',
    desc: 'Use the object pronoun "me" after the preposition "between".',
    severity: 'warning',
  },
  {
    regex: /\b(could|would|should)\s+of\b/gi,
    fix: (m) => m.replace(/\bof\b/i, 'have'),
    title: 'Modal Verb Error ("of" vs "have")',
    desc: 'Use "have" (e.g., "could have") instead of "of".',
    severity: 'critical',
  }
];

// Redundant phrases (conciseness & professional polish)
const REDUNDANCIES: Array<{
  regex: RegExp;
  fix: string;
  title: string;
  desc: string;
}> = [
  {
    regex: /\bpast history\b/gi,
    fix: 'history',
    title: 'Tautology / Redundancy',
    desc: '"History" is already in the past. Use "history" directly.',
  },
  {
    regex: /\bcompletely eliminate\b/gi,
    fix: 'eliminate',
    title: 'Redundant Modifier',
    desc: '"Eliminate" is absolute; "completely" is redundant.',
  },
  {
    regex: /\bend result\b/gi,
    fix: 'result',
    title: 'Redundancy',
    desc: '"Result" implies the end. Simplify to "result" or "outcome".',
  },
  {
    regex: /\bclose proximity\b/gi,
    fix: 'proximity',
    title: 'Redundancy',
    desc: '"Proximity" means closeness. Use "proximity" or "near".',
  },
  {
    regex: /\brevert back\b/gi,
    fix: 'revert',
    title: 'Redundancy',
    desc: '"Revert" already means to return back. Use "revert".',
  },
  {
    regex: /\bfuture plans\b/gi,
    fix: 'plans',
    title: 'Redundancy',
    desc: 'Plans are inherently future-oriented. Use "plans".',
  },
  {
    regex: /\bcollaborate together\b/gi,
    fix: 'collaborate',
    title: 'Redundancy',
    desc: '"Collaborate" means to work together. Use "collaborate".',
  },
  {
    regex: /\bbasic fundamentals\b/gi,
    fix: 'fundamentals',
    title: 'Redundancy',
    desc: '"Fundamentals" are basic principles. Use "fundamentals".',
  },
  {
    regex: /\bsum total\b/gi,
    fix: 'total',
    title: 'Redundancy',
    desc: 'Use "total" or "sum", not both.',
  },
  {
    regex: /\bunexpected surprise\b/gi,
    fix: 'surprise',
    title: 'Redundancy',
    desc: 'A surprise is inherently unexpected. Use "surprise".',
  },
  {
    regex: /\bfree gift\b/gi,
    fix: 'gift',
    title: 'Redundancy',
    desc: 'Gifts are free by definition. Use "gift".',
  },
  {
    regex: /\badvance planning\b/gi,
    fix: 'planning',
    title: 'Redundancy',
    desc: 'Planning occurs in advance. Use "planning".',
  },
  {
    regex: /\btrue facts\b/gi,
    fix: 'facts',
    title: 'Redundancy',
    desc: 'Facts are inherently true. Use "facts".',
  }
];

function preserveCase(original: string, replacement: string): string {
  if (!original || !replacement) return replacement;
  if (original === original.toUpperCase()) {
    return replacement.toUpperCase();
  }
  if (original[0] === original[0].toUpperCase()) {
    return replacement[0].toUpperCase() + replacement.slice(1);
  }
  return replacement;
}

export function detectGrammarAndPunctuationIssues(rawText: string): QAIssue[] {
  const text = maskNonProse(rawText);
  const issues: QAIssue[] = [];
  let idCounter = 1;

  // 1. Double repeated words ("the the", "is is", "in in", etc.)
  const doubleWordRegex = /\b([a-zA-Z]{2,})\s+\1\b/gi;
  let match: RegExpExecArray | null;
  while ((match = doubleWordRegex.exec(text)) !== null) {
    const word = match[1];
    // Ignore legitimate double words like "that" or "had" in past perfect ("had had")
    if (word.toLowerCase() !== 'that' && word.toLowerCase() !== 'had') {
      issues.push({
        id: `g-dup-${idCounter++}`,
        category: 'grammar',
        severity: 'critical',
        title: 'Repeated Word',
        description: `The word "${word}" is duplicated consecutively.`,
        originalText: match[0],
        suggestedText: word,
        startOffset: match.index,
        endOffset: match.index + match[0].length,
        lineNumber: getLineNumber(text, match.index),
        ruleId: 'repeated-words',
        autoApplicable: true,
      });
    }
  }

  // 2. Typos & Common Confusions
  for (const rule of TYPOS_AND_CONFUSIONS) {
    rule.regex.lastIndex = 0;
    while ((match = rule.regex.exec(text)) !== null) {
      const orig = match[0];
      const fix = typeof rule.fix === 'function' ? rule.fix(orig) : rule.fix;
      if (orig !== fix) {
        issues.push({
          id: `g-typo-${idCounter++}`,
          category: 'grammar',
          severity: rule.severity,
          title: rule.title,
          description: rule.desc,
          originalText: orig,
          suggestedText: fix,
          startOffset: match.index,
          endOffset: match.index + orig.length,
          lineNumber: getLineNumber(text, match.index),
          ruleId: 'common-typos',
          autoApplicable: true,
        });
      }
    }
  }

  // 3. Redundancies
  for (const rule of REDUNDANCIES) {
    rule.regex.lastIndex = 0;
    while ((match = rule.regex.exec(text)) !== null) {
      const orig = match[0];
      const fix = preserveCase(orig, rule.fix);
      issues.push({
        id: `g-red-${idCounter++}`,
        category: 'grammar',
        severity: 'suggestion',
        title: rule.title,
        description: rule.desc,
        originalText: orig,
        suggestedText: fix,
        startOffset: match.index,
        endOffset: match.index + orig.length,
        lineNumber: getLineNumber(text, match.index),
        ruleId: 'redundancy',
        autoApplicable: true,
      });
    }
  }

  // 4. Punctuation spacing: Space before punctuation (`word , next`)
  const spaceBeforePunctRegex = /(\w+)\s+([,;:?!])/g;
  while ((match = spaceBeforePunctRegex.exec(text)) !== null) {
    const orig = match[0];
    if (rawText.slice(match.index, match.index + orig.length) !== orig) continue;
    const fix = `${match[1]}${match[2]}`;
    issues.push({
      id: `p-spc-bef-${idCounter++}`,
      category: 'typography',
      severity: 'warning',
      title: 'Unnecessary Space Before Punctuation',
      description: `Remove space before "${match[2]}".`,
      originalText: orig,
      suggestedText: fix,
      startOffset: match.index,
      endOffset: match.index + orig.length,
      lineNumber: getLineNumber(text, match.index),
      ruleId: 'space-before-punctuation',
      autoApplicable: true,
    });
  }

  const spaceBeforePeriodRegex = /([a-zA-Z]{2,})[ \t]+(\.)(?![\w.])/g;
  while ((match = spaceBeforePeriodRegex.exec(text)) !== null) {
    const orig = match[0];
    if (rawText.slice(match.index, match.index + orig.length) !== orig) continue;
    const fix = `${match[1]}.`;
    issues.push({
      id: `p-spc-per-${idCounter++}`,
      category: 'typography',
      severity: 'warning',
      title: 'Unnecessary Space Before Period',
      description: 'Remove extraneous space before the period.',
      originalText: orig,
      suggestedText: fix,
      startOffset: match.index,
      endOffset: match.index + orig.length,
      lineNumber: getLineNumber(text, match.index),
      ruleId: 'space-before-punctuation',
      autoApplicable: true,
    });
  }

  // 5. Missing space after comma/semicolon (`word,next` when not a number/url)
  const missingSpaceAfterCommaRegex = /([a-zA-Z]{2,}),([a-zA-Z]{2,})/g;
  while ((match = missingSpaceAfterCommaRegex.exec(text)) !== null) {
    const orig = match[0];
    const fix = `${match[1]}, ${match[2]}`;
    issues.push({
      id: `p-spc-aft-${idCounter++}`,
      category: 'typography',
      severity: 'warning',
      title: 'Missing Space After Comma',
      description: 'Add a space after the comma to ensure proper readability.',
      originalText: orig,
      suggestedText: fix,
      startOffset: match.index,
      endOffset: match.index + orig.length,
      lineNumber: getLineNumber(text, match.index),
      ruleId: 'missing-space-after-comma',
      autoApplicable: true,
    });
  }

  // 6. Double space within sentences (excluding indentation, table columns, and masked URL/code spaces)
  const doubleSpaceRegex = /([^\n\r ])  +([^\n\r ])/g;
  while ((match = doubleSpaceRegex.exec(text)) !== null) {
    const orig = match[0];
    if (rawText.slice(match.index, match.index + orig.length) !== orig) continue;

    // Skip if within a markdown table row (table alignment legitimately uses space padding)
    const lineStart = text.lastIndexOf('\n', match.index - 1) + 1;
    let lineEnd = text.indexOf('\n', match.index);
    if (lineEnd === -1) lineEnd = text.length;
    const currentLine = text.slice(lineStart, lineEnd);
    if (currentLine.includes('|')) continue;

    const fix = `${match[1]} ${match[2]}`;
    issues.push({
      id: `p-dbl-spc-${idCounter++}`,
      category: 'typography',
      severity: 'suggestion',
      title: 'Multiple Consecutive Spaces',
      description: 'Replace double space with a single space.',
      originalText: orig,
      suggestedText: fix,
      startOffset: match.index,
      endOffset: match.index + orig.length,
      lineNumber: getLineNumber(text, match.index),
      ruleId: 'consecutive-spaces',
      autoApplicable: true,
    });
  }

  // 7. Double punctuation (`,,`, `;;`, `??`, `!!`, and `..` except ellipsis `...`)
  const doublePunctRegex = /([a-zA-Z0-9])([,;?!])\2+/g;
  while ((match = doublePunctRegex.exec(text)) !== null) {
    const orig = match[0];
    const fix = `${match[1]}${match[2]}`;
    issues.push({
      id: `p-dbl-pct-${idCounter++}`,
      category: 'typography',
      severity: 'warning',
      title: 'Duplicate Punctuation',
      description: `Remove duplicate "${match[2]}" mark.`,
      originalText: orig,
      suggestedText: fix,
      startOffset: match.index,
      endOffset: match.index + orig.length,
      lineNumber: getLineNumber(text, match.index),
      ruleId: 'duplicate-punctuation',
      autoApplicable: true,
    });
  }

  const doublePeriodRegex = /([a-zA-Z0-9])\.\.(?!\.)/g;
  while ((match = doublePeriodRegex.exec(text)) !== null) {
    const orig = match[0];
    const fix = `${match[1]}.`;
    issues.push({
      id: `p-dbl-per-${idCounter++}`,
      category: 'typography',
      severity: 'warning',
      title: 'Double Period',
      description: 'Replace unintended double period ".." with a single period (or "..." if ellipsis).',
      originalText: orig,
      suggestedText: fix,
      startOffset: match.index,
      endOffset: match.index + orig.length,
      lineNumber: getLineNumber(text, match.index),
      ruleId: 'duplicate-punctuation',
      autoApplicable: true,
    });
  }

  // 8. Subject-verb agreement rules
  const svAgreementRules: Array<{ regex: RegExp; fix: string; title: string; desc: string }> = [
    {
      regex: /\b(there is several|there is many|there is multiple)\b/gi,
      fix: 'there are several',
      title: 'Subject-Verb Agreement',
      desc: 'Plural subject requires "there are" instead of "there is".',
    },
    {
      regex: /\b(these criteria is)\b/gi,
      fix: 'these criteria are',
      title: 'Subject-Verb Agreement (Plural)',
      desc: '"Criteria" is plural (singular: criterion), so use "are".',
    },
    {
      regex: /\b(this phenomenon are)\b/gi,
      fix: 'this phenomenon is',
      title: 'Subject-Verb Agreement (Singular)',
      desc: '"Phenomenon" is singular (plural: phenomena), so use "is".',
    },
    {
      regex: /\b(each of the reports have)\b/gi,
      fix: 'each of the reports has',
      title: 'Subject-Verb Agreement',
      desc: '"Each" takes a singular verb "has", not "have".',
    },
    {
      regex: /\b(a number of [a-z]{3,} is)\b/gi,
      fix: 'are',
      title: 'Subject-Verb Agreement ("a number of")',
      desc: '"A number of ..." takes a plural verb ("are").',
    },
    {
      regex: /\b(the number of [a-z]{3,} are)\b/gi,
      fix: 'is',
      title: 'Subject-Verb Agreement ("the number of")',
      desc: '"The number of ..." takes a singular verb ("is").',
    },
    {
      regex: /\b(one of the [a-z]{3,}s are)\b/gi,
      fix: 'is',
      title: 'Subject-Verb Agreement ("one of the ...")',
      desc: 'The subject "one" takes a singular verb ("is"), not "are".',
    }
  ];

  for (const rule of svAgreementRules) {
    rule.regex.lastIndex = 0;
    while ((match = rule.regex.exec(text)) !== null) {
      const orig = match[0];
      let fix: string;
      if (rule.fix === 'are' || rule.fix === 'is') {
        fix = orig.replace(/\b(is|are)$/i, (v) => preserveCase(v, rule.fix));
      } else {
        fix = preserveCase(orig, rule.fix);
      }
      issues.push({
        id: `g-sv-${idCounter++}`,
        category: 'grammar',
        severity: 'critical',
        title: rule.title,
        description: rule.desc,
        originalText: orig,
        suggestedText: fix,
        startOffset: match.index,
        endOffset: match.index + orig.length,
        lineNumber: getLineNumber(text, match.index),
        ruleId: 'subject-verb-agreement',
        autoApplicable: true,
      });
    }
  }

  // 9. Contextual Article Agreement ("a" vs "an")
  const aBeforeVowelRegex = /\b(a)\s+([aeiouAEIOU][a-zA-Z]{1,})\b/g;
  const consonantSoundVowelPrefixes = /^(?:uni(?:form|que|t|ted|ty|on|vers|lateral|directional)|use(?:d|ful|less|r|rs)?|usual(?:ly)?|util(?:ity|ize|ized|izing)?|one|once|eu[a-z]+)/i;
  while ((match = aBeforeVowelRegex.exec(text)) !== null) {
    const article = match[1];
    const nextWord = match[2];
    if (nextWord === nextWord.toUpperCase() && nextWord.length <= 5) continue;
    if (consonantSoundVowelPrefixes.test(nextWord)) continue;
    const replacement = article === 'A' ? 'An' : 'an';
    issues.push({
      id: `g-art-an-${idCounter++}`,
      category: 'grammar',
      severity: 'warning',
      title: 'Article Agreement ("a" vs "an")',
      description: `Use "${replacement}" before the vowel sound in "${nextWord}".`,
      originalText: match[0],
      suggestedText: `${replacement} ${nextWord}`,
      startOffset: match.index,
      endOffset: match.index + match[0].length,
      lineNumber: getLineNumber(text, match.index),
      ruleId: 'article-agreement',
      autoApplicable: true,
    });
  }

  const anBeforeConsonantRegex = /\b(an)\s+([bcdfghjklmnpqrstvwxyzBCDFGHJKLMNPQRSTVWXYZ][a-zA-Z]{1,})\b/g;
  const silentHWords = /^(?:hours?|hourly|honest(?:ly|y)?|honor(?:able)?|honour(?:able)?|heirs?|heiress|historic(?:al)?)$/i;
  while ((match = anBeforeConsonantRegex.exec(text)) !== null) {
    const article = match[1];
    const nextWord = match[2];
    // Skip vowel-sound acronyms like MBA, SQL, HTML, HTTP, ROI, SLA, SMS, HR, NDA, RFP
    if (nextWord === nextWord.toUpperCase() && /^[FHLMNRSX]/.test(nextWord)) continue;
    if (silentHWords.test(nextWord)) continue;
    const replacement = article === 'An' ? 'A' : 'a';
    issues.push({
      id: `g-art-a-${idCounter++}`,
      category: 'grammar',
      severity: 'warning',
      title: 'Article Agreement ("an" vs "a")',
      description: `Use "${replacement}" before the consonant sound in "${nextWord}".`,
      originalText: match[0],
      suggestedText: `${replacement} ${nextWord}`,
      startOffset: match.index,
      endOffset: match.index + match[0].length,
      lineNumber: getLineNumber(text, match.index),
      ruleId: 'article-agreement',
      autoApplicable: true,
    });
  }

  // 10. Missing Space After Period (sentence boundary run-on e.g., "completed.The")
  const missingSpacePeriodRegex = /\b([a-z]{2,})\.([A-Z][a-z]{2,})\b/g;
  const knownExtensionOrTld = /^(?:com|org|net|edu|gov|io|ai|co|pdf|docx|doc|xlsx|xls|csv|json|xml|png|jpg|jpeg|svg|txt|html)$/i;
  while ((match = missingSpacePeriodRegex.exec(text)) !== null) {
    if (knownExtensionOrTld.test(match[2])) continue;
    if (rawText.slice(match.index, match.index + match[0].length) !== match[0]) continue;
    issues.push({
      id: `p-spc-per-aft-${idCounter++}`,
      category: 'typography',
      severity: 'warning',
      title: 'Missing Space After Period',
      description: `Add a space after the period between "${match[1]}." and "${match[2]}".`,
      originalText: match[0],
      suggestedText: `${match[1]}. ${match[2]}`,
      startOffset: match.index,
      endOffset: match.index + match[0].length,
      lineNumber: getLineNumber(text, match.index),
      ruleId: 'missing-space-after-period',
      autoApplicable: true,
    });
  }

  // 11. Unmatched Parentheses Per Paragraph
  const paragraphLines = text.split('\n');
  let offsetAcc = 0;
  for (let li = 0; li < paragraphLines.length; li++) {
    const lineStr = paragraphLines[li];
    const openStack: number[] = [];
    for (let ci = 0; ci < lineStr.length; ci++) {
      const ch = lineStr[ci];
      if (ch === '(') {
        openStack.push(offsetAcc + ci);
      } else if (ch === ')') {
        // Ignore numbered/lettered list items like "1)" or "a)" at start of line
        const prefixSlice = lineStr.slice(0, ci);
        if (/^\s*(?:\d{1,2}|[a-zA-Z])$/.test(prefixSlice)) {
          continue;
        }
        if (openStack.length > 0) {
          openStack.pop();
        } else {
          issues.push({
            id: `p-paren-extra-${idCounter++}`,
            category: 'typography',
            severity: 'warning',
            title: 'Unmatched Closing Parenthesis',
            description: `Stray closing parenthesis ")" on line ${li + 1} has no matching opening "(".`,
            originalText: lineStr.slice(Math.max(0, ci - 15), Math.min(lineStr.length, ci + 10)).trim(),
            suggestedText: '',
            startOffset: offsetAcc + ci,
            endOffset: offsetAcc + ci + 1,
            lineNumber: li + 1,
            ruleId: 'unmatched-parenthesis',
            autoApplicable: false,
          });
        }
      }
    }
    if (openStack.length > 0) {
      const unclosedPos = openStack[openStack.length - 1];
      const localCi = unclosedPos - offsetAcc;
      issues.push({
        id: `p-paren-open-${idCounter++}`,
        category: 'typography',
        severity: 'warning',
        title: 'Unclosed Opening Parenthesis',
        description: `Opening parenthesis "(" on line ${li + 1} is never closed on the same paragraph/line.`,
        originalText: lineStr.slice(Math.max(0, localCi - 10), Math.min(lineStr.length, localCi + 25)).trim(),
        suggestedText: '',
        startOffset: unclosedPos,
        endOffset: unclosedPos + 1,
        lineNumber: li + 1,
        ruleId: 'unmatched-parenthesis',
        autoApplicable: false,
      });
    }
    offsetAcc += lineStr.length + 1;
  }

  return issues;
}

// Fast line number lookup with memoized newline offset cache
let cachedTextForLines: string | null = null;
let cachedLineOffsets: number[] = [];

export function getLineOffsets(text: string): number[] {
  if (cachedTextForLines === text) {
    return cachedLineOffsets;
  }
  const offsets: number[] = [0];
  for (let i = 0; i < text.length; i++) {
    if (text.charCodeAt(i) === 10) { // '\n'
      offsets.push(i + 1);
    }
  }
  cachedTextForLines = text;
  cachedLineOffsets = offsets;
  return offsets;
}

export function getLineNumber(text: string, offset: number): number {
  if (offset <= 0) return 1;
  const offsets = getLineOffsets(text);
  let low = 0;
  let high = offsets.length - 1;
  let result = 0;

  while (low <= high) {
    const mid = (low + high) >> 1;
    if (offsets[mid] <= offset) {
      result = mid;
      low = mid + 1;
    } else {
      high = mid - 1;
    }
  }
  return result + 1;
}
