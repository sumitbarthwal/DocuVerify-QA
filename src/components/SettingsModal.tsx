import React, { useState } from 'react';
import { Sliders, X, Check, SearchCheck, RotateCcw, Plus, BookMarked } from 'lucide-react';
import { RuleConfig } from '../types';
import { DEFAULT_RULE_CONFIG } from '../services/qaEngine';

interface SettingsModalProps {
  isOpen: boolean;
  onClose: () => void;
  config: RuleConfig;
  onChangeConfig: (newConfig: RuleConfig) => void;
}

export const SettingsModal: React.FC<SettingsModalProps> = ({
  isOpen,
  onClose,
  config,
  onChangeConfig,
}) => {
  const [newTerm, setNewTerm] = useState('');

  if (!isOpen) return null;

  const toggle = (key: keyof RuleConfig) => {
    onChangeConfig({
      ...config,
      [key]: !config[key],
    });
  };

  const applyPreset = (preset: 'standard' | 'strict' | 'reset') => {
    if (preset === 'reset') {
      onChangeConfig({
        ...DEFAULT_RULE_CONFIG,
        customIgnoredTerms: config.customIgnoredTerms || [],
      });
      return;
    }
    if (preset === 'strict') {
      onChangeConfig({
        ...config,
        checkGrammar: true,
        checkDataContinuity: true,
        checkRepetitiveData: true,
        checkStaleCopyPaste: true,
        checkUniformity: true,
        checkPlaceholders: true,
        checkPunctuation: true,
        strictNumberValidation: true,
        currencyConsistency: true,
        unitConsistency: true,
        deepScan: true,
        checkTableMath: true,
        checkTimelineCausality: true,
        checkCitationIntegrity: true,
      });
      return;
    }
    onChangeConfig({
      ...DEFAULT_RULE_CONFIG,
      deepScan: false,
      customIgnoredTerms: config.customIgnoredTerms || [],
    });
  };

  const handleAddTerm = (e?: React.FormEvent) => {
    if (e) e.preventDefault();
    const cleaned = newTerm.trim();
    if (cleaned.length < 2) return;
    const existing = config.customIgnoredTerms || [];
    if (!existing.some(t => t.toLowerCase() === cleaned.toLowerCase())) {
      onChangeConfig({
        ...config,
        customIgnoredTerms: [...existing, cleaned],
      });
    }
    setNewTerm('');
  };

  const handleRemoveTerm = (term: string) => {
    const existing = config.customIgnoredTerms || [];
    onChangeConfig({
      ...config,
      customIgnoredTerms: existing.filter(t => t !== term),
    });
  };

  const toggleItems: Array<{ key: keyof RuleConfig; title: string; subtitle: string; defaultVal?: boolean }> = [
    {
      key: 'checkDataContinuity',
      title: 'Data Continuity & Formula Sums',
      subtitle: 'Flags sum variances, % sums ≠ 100%, and directional contradictions.',
      defaultVal: true,
    },
    {
      key: 'checkTableMath',
      title: 'Table Arithmetic & Dual Words Audit',
      subtitle: 'Recalculates table column sums (incl. deductions) and digits vs. written words.',
      defaultVal: true,
    },
    {
      key: 'checkTimelineCausality',
      title: 'Timeline & Calendar Date Causality',
      subtitle: 'Detects impossible dates (e.g. Feb 30) and workflow sequence inversions.',
      defaultVal: true,
    },
    {
      key: 'checkCitationIntegrity',
      title: 'Cross-References & Photo Plate Integrity',
      subtitle: 'Audits Table, Exhibit, Annexure, and Photo Plate numbering & targets.',
      defaultVal: true,
    },
    {
      key: 'checkRepetitiveData',
      title: 'Repetitive Data & Cross-Section Consistency',
      subtitle: 'Flags conflicting figures for the same metric across different sections.',
      defaultVal: true,
    },
    {
      key: 'checkStaleCopyPaste',
      title: 'Stale Copy-Paste & Unchanged Defaults',
      subtitle: 'Detects identical numbers repeated across periods and unpopulated defaults.',
      defaultVal: true,
    },
    {
      key: 'strictNumberValidation',
      title: 'Identifier & Numerical Rigor',
      subtitle: 'Guards Case IDs, Policy numbers, PINs, and chassis numbers against stray commas.',
      defaultVal: true,
    },
    {
      key: 'currencyConsistency',
      title: 'Currency Symbol / ISO Notation Consistency',
      subtitle: 'Checks mixed $ vs USD, € vs EUR, £ vs GBP, and ₹ vs INR/Rs. conventions.',
      defaultVal: true,
    },
    {
      key: 'unitConsistency',
      title: 'Unit & Measurement Uniformity',
      subtitle: 'Detects mixed metric vs imperial units (km/mi, kg/lbs, sq ft/m², %/percent).',
      defaultVal: true,
    },
    {
      key: 'checkGrammar',
      title: 'Grammar, Syntax & Register',
      subtitle: 'Detects duplicated words, subject-verb agreement, and legal/insurance homophones.',
      defaultVal: true,
    },
    {
      key: 'checkPlaceholders',
      title: 'Draft Placeholders & Leaks',
      subtitle: 'Purges [TODO], [TBD], [INSERT], and scaffold text from final reports.',
      defaultVal: true,
    },
    {
      key: 'checkUniformity',
      title: 'Date, Bullet & Heading Uniformity',
      subtitle: 'Standardizes date conventions, bullet punctuation, and heading outlines.',
      defaultVal: true,
    },
    {
      key: 'checkPunctuation',
      title: 'Spacing & Typographical Cleanliness',
      subtitle: 'Detects double spaces, double periods, and misplaced punctuation spacing.',
      defaultVal: true,
    },
  ];

  const customTerms = config.customIgnoredTerms || [];

  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center p-4 bg-slate-900/60 backdrop-blur-xs" onClick={onClose}>
      <div
        className="bg-white rounded-2xl max-w-lg w-full border border-slate-200 shadow-2xl overflow-hidden animate-in fade-in zoom-in-95 duration-150"
        onClick={(e) => e.stopPropagation()}
      >
        {/* Header */}
        <div className="p-5 border-b border-slate-100 flex items-center justify-between bg-slate-50">
          <div className="flex items-center gap-2.5">
            <div className="w-8 h-8 rounded-lg bg-blue-600 text-white flex items-center justify-center shadow-xs">
              <Sliders className="w-4 h-4" />
            </div>
            <div>
              <h3 className="font-bold text-slate-900 text-sm">QA Inspection Rules & Dictionary</h3>
              <p className="text-[11px] text-slate-500">Configure deterministic QA rules and ignored terminology</p>
            </div>
          </div>
          <button
            onClick={onClose}
            className="p-1.5 text-slate-400 hover:text-slate-600 rounded-lg hover:bg-slate-100 transition cursor-pointer"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        {/* Presets Bar */}
        <div className="px-5 py-2.5 bg-slate-50/60 border-b border-slate-100 flex items-center justify-between gap-2 flex-wrap">
          <span className="text-[11px] font-semibold text-slate-500 uppercase tracking-wider">Audit Profile</span>
          <div className="flex items-center gap-1.5">
            <button
              type="button"
              onClick={() => applyPreset('standard')}
              className="px-2.5 py-1 text-[11px] font-semibold rounded-md border border-slate-200 bg-white hover:bg-slate-100 text-slate-700 transition cursor-pointer whitespace-nowrap"
            >
              Standard Audit
            </button>
            <button
              type="button"
              onClick={() => applyPreset('strict')}
              className="px-2.5 py-1 text-[11px] font-semibold rounded-md border border-blue-200 bg-blue-50 hover:bg-blue-100 text-blue-700 transition cursor-pointer whitespace-nowrap"
            >
              Strict Assurance
            </button>
            <button
              type="button"
              onClick={() => applyPreset('reset')}
              className="px-2 py-1 text-[11px] font-medium rounded-md text-slate-500 hover:text-slate-800 hover:bg-slate-100 transition flex items-center gap-1 cursor-pointer whitespace-nowrap"
              title="Reset rule toggles to defaults"
            >
              <RotateCcw className="w-3 h-3" />
              <span>Reset</span>
            </button>
          </div>
        </div>

        {/* Rule Toggles + Custom Dictionary */}
        <div className="p-5 space-y-3 text-xs text-slate-700 max-h-[65vh] overflow-y-auto">
          {/* Deep Scan Rigorous Cross-Referencing Toggle */}
          <div 
            onClick={() => toggle('deepScan')}
            className={`p-3.5 rounded-xl border transition cursor-pointer relative overflow-hidden ${
              config.deepScan 
                ? 'bg-blue-50/80 border-blue-400 ring-2 ring-blue-500/20 shadow-xs' 
                : 'border-slate-200 hover:bg-slate-50'
            }`}
          >
            <div className="flex items-start justify-between gap-3">
              <div className="flex items-start gap-2.5">
                <div className={`w-8 h-8 rounded-lg flex items-center justify-center shrink-0 mt-0.5 transition ${
                  config.deepScan ? 'bg-blue-600 text-white shadow-xs' : 'bg-slate-100 text-slate-500'
                }`}>
                  <SearchCheck className="w-4 h-4" />
                </div>
                <div>
                  <div className="flex items-center gap-2">
                    <span className="font-bold text-slate-900 text-xs">Deep Scan Mode</span>
                    <span className={`text-[10px] font-bold px-1.5 py-0.2 rounded ${
                      config.deepScan 
                        ? 'bg-blue-600 text-white' 
                        : 'bg-slate-200 text-slate-600'
                    }`}>
                      {config.deepScan ? 'Active' : 'Standard'}
                    </span>
                  </div>
                  <div className="text-[11px] font-semibold text-slate-800 mt-0.5">
                    Rigorous Table & Text Block Cross-Referencing
                  </div>
                  <p className="text-[11px] text-slate-500 mt-1 leading-relaxed">
                    Performs multi-pass cross-referencing between assessment tables and narrative remarks to catch subtle figure divergences.
                  </p>
                </div>
              </div>
              <div className={`w-10 h-5 rounded-full transition-colors relative shrink-0 mt-1.5 p-0.5 flex items-center ${
                config.deepScan ? 'bg-blue-600 justify-end' : 'bg-slate-300 justify-start'
              }`}>
                <div className="w-4 h-4 rounded-full bg-white shadow-xs" />
              </div>
            </div>
          </div>

          {toggleItems.map((item) => {
            const checked = config[item.key] !== undefined ? Boolean(config[item.key]) : Boolean(item.defaultVal);
            return (
              <div
                key={item.key}
                onClick={() => toggle(item.key)}
                className="flex items-center justify-between p-3 rounded-xl border border-slate-200 hover:bg-slate-50 cursor-pointer transition gap-3"
              >
                <div>
                  <div className="font-bold text-slate-900">{item.title}</div>
                  <div className="text-[11px] text-slate-500">{item.subtitle}</div>
                </div>
                <div className={`w-5 h-5 rounded shrink-0 flex items-center justify-center transition ${
                  checked ? 'bg-blue-600 text-white' : 'bg-slate-200'
                }`}>
                  {checked && <Check className="w-3.5 h-3.5" />}
                </div>
              </div>
            );
          })}

          {/* Custom Ignored Dictionary */}
          <div className="p-3.5 rounded-xl border border-slate-200 bg-slate-50/70 space-y-2.5">
            <div className="flex items-center justify-between">
              <div className="flex items-center gap-1.5">
                <BookMarked className="w-4 h-4 text-blue-600" />
                <span className="font-bold text-slate-900 text-xs">Custom Ignored Dictionary</span>
              </div>
              <span className="text-[10px] font-semibold text-slate-500 tabular-nums">
                {customTerms.length} {customTerms.length === 1 ? 'term' : 'terms'}
              </span>
            </div>
            <p className="text-[11px] text-slate-500">
              Suppress false-positive alerts on domain acronyms, brand names, or approved phrasing.
            </p>
            <form onSubmit={handleAddTerm} className="flex items-center gap-1.5">
              <input
                type="text"
                value={newTerm}
                onChange={(e) => setNewTerm(e.target.value)}
                placeholder="e.g., SLA, EBITDA, Apex Logistics..."
                className="flex-1 bg-white border border-slate-200 rounded-lg px-2.5 py-1.5 text-xs text-slate-800 placeholder:text-slate-400 outline-hidden focus:border-blue-500"
              />
              <button
                type="submit"
                className="px-3 py-1.5 bg-slate-900 hover:bg-slate-800 text-white rounded-lg text-xs font-semibold flex items-center gap-1 cursor-pointer whitespace-nowrap"
              >
                <Plus className="w-3.5 h-3.5" />
                <span>Add</span>
              </button>
            </form>
            {customTerms.length > 0 && (
              <div className="flex flex-wrap gap-1.5 pt-1">
                {customTerms.map((term) => (
                  <span
                    key={term}
                    className="inline-flex items-center gap-1 px-2 py-0.5 rounded-md bg-white border border-slate-200 text-slate-700 text-[11px] font-medium"
                  >
                    <span>{term}</span>
                    <button
                      type="button"
                      onClick={() => handleRemoveTerm(term)}
                      className="text-slate-400 hover:text-rose-600 cursor-pointer"
                      title={`Remove "${term}"`}
                    >
                      <X className="w-3 h-3" />
                    </button>
                  </span>
                ))}
              </div>
            )}
          </div>
        </div>

        {/* Footer */}
        <div className="p-4 border-t border-slate-100 bg-slate-50 flex justify-end">
          <button
            onClick={onClose}
            className="px-4 py-2 bg-blue-600 hover:bg-blue-700 text-white rounded-lg text-xs font-semibold transition cursor-pointer whitespace-nowrap"
          >
            Save &amp; Apply
          </button>
        </div>
      </div>
    </div>
  );
};
