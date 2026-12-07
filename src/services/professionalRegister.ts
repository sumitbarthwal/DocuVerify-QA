import { QAIssue } from '../types';
import { getLineNumber } from './grammarRules';
import { maskNonProse } from './textSanitizer';

interface HomophoneRule {
  pattern: RegExp;
  confusedWord: string;
  correctWord: string;
  explanation: string;
  severity?: 'critical' | 'warning' | 'suggestion';
}

const PROFESSIONAL_REGISTER_RULES: HomophoneRule[] = [
  {
    pattern: /\bto\s+(insure)\s+(?:that|quality|safety|compliance|integrity|accuracy|timely)\b/gi,
    confusedWord: 'insure',
    correctWord: 'ensure',
    explanation: '"Ensure" means to make certain. "Insure" means to issue or obtain insurance coverage.',
    severity: 'warning',
  },
  {
    pattern: /\bto\s+(assure)\s+(?:that|quality|safety|compliance|integrity|accuracy)\b/gi,
    confusedWord: 'assure',
    correctWord: 'ensure',
    explanation: '"Assure" means to tell someone something positively to dispel doubts. Use "ensure" to mean make certain.',
    severity: 'suggestion',
  },
  {
    pattern: /\b(?:claimant|insured)\s+(?:shall|agrees\s+to|must)\s+(indemnity)\b/gi,
    confusedWord: 'indemnity',
    correctWord: 'indemnify',
    explanation: '"Indemnity" is a noun. The verb form required here is "indemnify".',
    severity: 'warning',
  },
  {
    pattern: /\bphysical\s+(damages)\b/gi,
    confusedWord: 'damages',
    correctWord: 'damage',
    explanation: 'In insurance and technical surveys, "damage" refers to physical harm/loss, whereas "damages" refers to monetary legal compensation awarded by a court.',
    severity: 'warning',
  },
  {
    pattern: /\b(?:could|would|should|might)\s+(of)\b/gi,
    confusedWord: 'of',
    correctWord: 'have',
    explanation: 'Informal error: use "could have", "would have", or "should have", never "could of".',
    severity: 'critical',
  },
  {
    pattern: /\b(loose)\s+(?:coverage|claim|status|entitlement|eligibility|money|value)\b/gi,
    confusedWord: 'loose',
    correctWord: 'lose',
    explanation: '"Loose" means not tight. "Lose" means to suffer the loss of something.',
    severity: 'critical',
  },
  {
    pattern: /\b(stationary)\s+(?:items|supplies|paper|letterhead|invoices)\b/gi,
    confusedWord: 'stationary',
    correctWord: 'stationery',
    explanation: '"Stationary" means not moving. "Stationery" with an "e" refers to writing materials and paper.',
    severity: 'warning',
  },
  {
    pattern: /\b(compliment)\s+(?:the\s+system|the\s+structure|each\s+other|the\s+report)\b/gi,
    confusedWord: 'compliment',
    correctWord: 'complement',
    explanation: '"Compliment" means praise. "Complement" means to complete or enhance.',
    severity: 'warning',
  },
  {
    pattern: /\b(principal)\s+(?:behind|of\s+insurance|of\s+indemnity|of\s+subrogation)\b/gi,
    confusedWord: 'principal',
    correctWord: 'principle',
    explanation: '"Principle" is a foundational rule, doctrine, or truth (e.g. Principle of Indemnity). "Principal" refers to a person or original capital sum.',
    severity: 'critical',
  },
  {
    pattern: /\b(precede)\s+with\s+(?:the\s+repair|the\s+survey|the\s+claim|the\s+investigation)\b/gi,
    confusedWord: 'precede',
    correctWord: 'proceed',
    explanation: '"Proceed" means to continue or go forward. "Precede" means to come before in time.',
    severity: 'warning',
  },
  {
    pattern: /\b(wave)\s+(?:the\s+(?:fee|deductible|excess|requirement|right|claim|condition))\b/gi,
    confusedWord: 'wave',
    correctWord: 'waive',
    explanation: '"Waive" means to relinquish a right, fee, or requirement. "Wave" refers to a hand gesture or fluid motion.',
    severity: 'warning',
  },
  {
    pattern: /\b(breech)\s+of\s+(?:contract|warranty|policy|duty|trust|terms)\b/gi,
    confusedWord: 'breech',
    correctWord: 'breach',
    explanation: '"Breach" denotes a violation or failure to uphold a contract/warranty.',
    severity: 'critical',
  },
  {
    pattern: /\b(?:regulatory|governing|statutory)\s+(statue|statues)\b/gi,
    confusedWord: 'statue',
    correctWord: 'statute',
    explanation: '"Statute" is a written law/enactment. "Statue" refers to a sculpted figure.',
    severity: 'critical',
  },
  {
    pattern: /\b(appraise)\s+(?:the\s+(?:insured|board|client|underwriter|committee))\s+of\b/gi,
    confusedWord: 'appraise',
    correctWord: 'apprise',
    explanation: '"Apprise" means to inform or notify someone. "Appraise" means to assess the monetary value of an asset.',
    severity: 'warning',
  },
  {
    pattern: /\blegal\s+(council)\b/gi,
    confusedWord: 'council',
    correctWord: 'counsel',
    explanation: '"Counsel" refers to a legal advisor or advice. "Council" is a deliberative assembly or board.',
    severity: 'warning',
  },
];

/**
 * Intelligent Professional Register & Homophone Quality Engine
 */
export function checkProfessionalRegister(rawDocumentText: string): QAIssue[] {
  const documentText = maskNonProse(rawDocumentText);
  const issues: QAIssue[] = [];
  let idCounter = 1;

  for (const rule of PROFESSIONAL_REGISTER_RULES) {
    let match: RegExpExecArray | null;
    const regex = new RegExp(rule.pattern.source, rule.pattern.flags);

    while ((match = regex.exec(documentText)) !== null) {
      const fullMatch = match[0];
      const confused = match[1];
      const corrected = fullMatch.replace(new RegExp(`\\b${confused}\\b`, 'i'), (m) => {
        const target =
          m.toLowerCase().endsWith('s') && !rule.correctWord.endsWith('s')
            ? `${rule.correctWord}s`
            : rule.correctWord;
        return m[0] === m[0].toUpperCase()
          ? target.charAt(0).toUpperCase() + target.slice(1)
          : target;
      });

      const lineNum = getLineNumber(documentText, match.index);

      issues.push({
        id: `prof-homophone-${idCounter++}`,
        category: 'grammar',
        severity: rule.severity || 'warning',
        title: `Confusable Word: "${confused}" vs "${rule.correctWord}"`,
        description: rule.explanation,
        originalText: fullMatch,
        suggestedText: corrected,
        startOffset: match.index,
        endOffset: match.index + fullMatch.length,
        lineNumber: lineNum,
        ruleId: 'professional-homophone-precision',
        autoApplicable: true,
        explanation: rule.explanation,
      });
    }
  }

  return issues;
}
