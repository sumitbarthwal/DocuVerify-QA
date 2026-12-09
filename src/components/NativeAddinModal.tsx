import React, { useMemo, useState } from 'react';
import { 
  X, 
  Download, 
  Copy, 
  Check, 
  FileText, 
  FileSpreadsheet, 
  Printer, 
  CheckCircle2, 
  AlertTriangle,
  XCircle,
  Monitor, 
  Laptop, 
  Globe, 
  ShieldCheck, 
  Zap,
  Play,
  RotateCcw
} from 'lucide-react';
import {
  generateOfficeManifestXml,
  generateAcrobatScript,
  generateGoogleDocsScript,
  normalizeOfficeAddinBaseUrl,
  validateOfficeManifestConfig,
} from '../services/officeAddinService';

interface NativeAddinModalProps {
  isOpen: boolean;
  onClose: () => void;
  onLaunchWordSimulator: () => void;
  onLaunchLiveTaskpane?: () => void;
}

function getDefaultHostBaseUrl(): string {
  if (typeof window === 'undefined') return 'https://localhost:3000';
  const pathPrefix = window.location.pathname
    .replace(/\/(index\.html|taskpane\.html)$/i, '')
    .replace(/\/+$/, '');
  return `${window.location.origin}${pathPrefix}`;
}

export const NativeAddinModal: React.FC<NativeAddinModalProps> = ({
  isOpen,
  onClose,
  onLaunchWordSimulator,
  onLaunchLiveTaskpane,
}) => {
  const [activeTab, setActiveTab] = useState<'word' | 'excel' | 'acrobat' | 'gdocs'>('word');
  const [copiedUrl, setCopiedUrl] = useState(false);
  const [copiedMacCmd, setCopiedMacCmd] = useState(false);
  const [customBaseUrl, setCustomBaseUrl] = useState<string>(() => getDefaultHostBaseUrl());

  const validation = useMemo(() => validateOfficeManifestConfig(customBaseUrl), [customBaseUrl]);
  const normalizedBaseUrl = validation.normalizedUrl;

  const isAiStudioDevHost = useMemo(() => {
    try {
      return new URL(normalizedBaseUrl).hostname.toLowerCase().startsWith('ais-dev-');
    } catch {
      return false;
    }
  }, [normalizedBaseUrl]);

  const suggestedSharedUrl = useMemo(() => {
    try {
      const parsed = new URL(normalizedBaseUrl);
      if (parsed.hostname.toLowerCase().startsWith('ais-dev-')) {
        parsed.hostname = parsed.hostname.replace(/^ais-dev-/i, 'ais-pre-');
        return parsed.toString().replace(/\/+$/, '');
      }
    } catch {
      // ignore invalid URL
    }
    return null;
  }, [normalizedBaseUrl]);

  if (!isOpen) return null;

  const manifestUrl = `${normalizedBaseUrl}/manifest.xml`;

  const handleCopyManifestUrl = () => {
    navigator.clipboard.writeText(manifestUrl);
    setCopiedUrl(true);
    setTimeout(() => setCopiedUrl(false), 2000);
  };

  const handleCopyMacWefCommand = () => {
    const cmd = 'mkdir -p ~/Library/Containers/com.microsoft.Word/Data/Documents/wef && cp ~/Downloads/DocuVerify_Word_Manifest.xml ~/Library/Containers/com.microsoft.Word/Data/Documents/wef/';
    navigator.clipboard.writeText(cmd);
    setCopiedMacCmd(true);
    setTimeout(() => setCopiedMacCmd(false), 2000);
  };

  const handleDownloadWordManifest = () => {
    const xml = generateOfficeManifestXml(normalizedBaseUrl);
    const blob = new Blob([xml], { type: 'application/xml;charset=utf-8' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = 'DocuVerify_Word_Manifest.xml';
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
  };

  const handleDownloadAcrobatScript = () => {
    const js = generateAcrobatScript(normalizedBaseUrl);
    const blob = new Blob([js], { type: 'application/javascript' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = 'DocuVerify_Acrobat_QA.js';
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
  };

  const handleDownloadGoogleDocsScript = () => {
    const gs = generateGoogleDocsScript(normalizedBaseUrl);
    const blob = new Blob([gs], { type: 'text/plain' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = 'DocuVerify_GoogleDocs.gs';
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
  };

  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/60 backdrop-blur-xs p-3 sm:p-6 overflow-y-auto animate-in fade-in duration-200">
      <div 
        className="bg-white rounded-2xl shadow-2xl border border-slate-200 w-full max-w-4xl max-h-[92vh] flex flex-col overflow-hidden"
        onClick={(e) => e.stopPropagation()}
      >
        {/* Header */}
        <div className="px-6 py-4 bg-gradient-to-r from-blue-700 via-indigo-700 to-blue-800 text-white flex items-center justify-between">
          <div className="flex items-center gap-3">
            <div className="w-10 h-10 rounded-xl bg-white/10 backdrop-blur-md border border-white/20 flex items-center justify-center text-white shrink-0 shadow-xs">
              <Zap className="w-5 h-5 text-amber-300" />
            </div>
            <div>
              <div className="flex items-center gap-2">
                <h2 className="text-lg font-bold tracking-tight">Native Editor Add-in &amp; Extension Suite</h2>
                <span className="px-2 py-0.5 rounded-full text-[10px] font-bold bg-amber-400 text-amber-950 uppercase tracking-wider">
                  Zero Rendering Loss
                </span>
              </div>
              <p className="text-xs text-blue-100 mt-0.5">
                Integrates directly inside native MS Word, Excel, Adobe Acrobat &amp; Google Docs
              </p>
            </div>
          </div>
          <button 
            onClick={onClose}
            className="p-1.5 rounded-lg text-white/80 hover:text-white hover:bg-white/10 transition cursor-pointer"
          >
            <X className="w-5 h-5" />
          </button>
        </div>

        {/* Value Proposition Callout */}
        <div className="bg-emerald-50 border-b border-emerald-100 px-6 py-2.5 flex items-center justify-between gap-3 text-xs text-emerald-900">
          <div className="flex items-center gap-2">
            <ShieldCheck className="w-4 h-4 text-emerald-600 shrink-0" />
            <span>
              <strong>100% Native Fidelity Guaranteed:</strong> By running as an embedded Add-in taskpane, the native editor handles all layout, styles, tables, headers, footers &amp; PDF exports directly. No markdown conversion or layout degradation.
            </span>
          </div>
          <button
            onClick={() => {
              onClose();
              onLaunchWordSimulator();
            }}
            className="shrink-0 flex items-center gap-1.5 px-3 py-1 bg-emerald-600 hover:bg-emerald-700 text-white rounded-lg font-semibold transition shadow-xs text-xs cursor-pointer"
          >
            <Play className="w-3.5 h-3.5" />
            <span>Launch Word Simulator</span>
          </button>
        </div>

        {/* Tab Selection */}
        <div className="flex border-b border-slate-200 bg-slate-50 px-6 pt-3 gap-2 overflow-x-auto">
          <button
            onClick={() => setActiveTab('word')}
            className={`flex items-center gap-2 px-4 py-2.5 rounded-t-xl text-xs font-bold border-t border-x transition cursor-pointer ${
              activeTab === 'word'
                ? 'bg-white text-blue-700 border-slate-200 border-b-transparent shadow-xs'
                : 'text-slate-600 hover:text-slate-900 border-transparent hover:bg-slate-100'
            }`}
          >
            <FileText className="w-4 h-4 text-blue-600" />
            <span>Microsoft Word (Office.js)</span>
            <span className="px-1.5 py-0.2 bg-blue-100 text-blue-800 rounded text-[10px] font-semibold">Recommended</span>
          </button>

          <button
            onClick={() => setActiveTab('excel')}
            className={`flex items-center gap-2 px-4 py-2.5 rounded-t-xl text-xs font-bold border-t border-x transition cursor-pointer ${
              activeTab === 'excel'
                ? 'bg-white text-emerald-700 border-slate-200 border-b-transparent shadow-xs'
                : 'text-slate-600 hover:text-slate-900 border-transparent hover:bg-slate-100'
            }`}
          >
            <FileSpreadsheet className="w-4 h-4 text-emerald-600" />
            <span>Microsoft Excel</span>
          </button>

          <button
            onClick={() => setActiveTab('acrobat')}
            className={`flex items-center gap-2 px-4 py-2.5 rounded-t-xl text-xs font-bold border-t border-x transition cursor-pointer ${
              activeTab === 'acrobat'
                ? 'bg-white text-rose-700 border-slate-200 border-b-transparent shadow-xs'
                : 'text-slate-600 hover:text-slate-900 border-transparent hover:bg-slate-100'
            }`}
          >
            <Printer className="w-4 h-4 text-rose-600" />
            <span>Adobe Acrobat Pro</span>
          </button>

          <button
            onClick={() => setActiveTab('gdocs')}
            className={`flex items-center gap-2 px-4 py-2.5 rounded-t-xl text-xs font-bold border-t border-x transition cursor-pointer ${
              activeTab === 'gdocs'
                ? 'bg-white text-indigo-700 border-slate-200 border-b-transparent shadow-xs'
                : 'text-slate-600 hover:text-slate-900 border-transparent hover:bg-slate-100'
            }`}
          >
            <Globe className="w-4 h-4 text-indigo-600" />
            <span>Google Docs (Workspace)</span>
          </button>
        </div>

        {/* Tab Body */}
        <div className="p-6 overflow-y-auto flex-1 space-y-6">
          {/* TAB 1: MICROSOFT WORD */}
          {activeTab === 'word' && (
            <div className="space-y-5">
              {/* Feature Highlights Grid */}
              <div className="grid grid-cols-1 md:grid-cols-3 gap-3">
                <div className="p-3.5 bg-blue-50/70 border border-blue-100 rounded-xl">
                  <div className="flex items-center gap-2 text-blue-900 font-bold text-xs">
                    <CheckCircle2 className="w-4 h-4 text-blue-600" />
                    <span>Word Tables &amp; OOXML Indexing</span>
                  </div>
                  <p className="text-[11px] text-slate-600 mt-1 leading-relaxed">
                    Reads Word headings, lists, and multi-column tables via Word OOXML so table math, timelines, and cross-checks run natively inside Word.
                  </p>
                </div>

                <div className="p-3.5 bg-blue-50/70 border border-blue-100 rounded-xl">
                  <div className="flex items-center gap-2 text-blue-900 font-bold text-xs">
                    <CheckCircle2 className="w-4 h-4 text-blue-600" />
                    <span>Atomic Fixes &amp; Margin Comments</span>
                  </div>
                  <p className="text-[11px] text-slate-600 mt-1 leading-relaxed">
                    Apply single or batch Word.run replacements without altering styles, or insert native Word review comments on complex findings.
                  </p>
                </div>

                <div className="p-3.5 bg-blue-50/70 border border-blue-100 rounded-xl">
                  <div className="flex items-center gap-2 text-blue-900 font-bold text-xs">
                    <CheckCircle2 className="w-4 h-4 text-blue-600" />
                    <span>Home Ribbon + Taskpane.html</span>
                  </div>
                  <p className="text-[11px] text-slate-600 mt-1 leading-relaxed">
                    Adds DocuVerify QA directly to Microsoft Word&apos;s Home ribbon with dedicated <code className="font-mono text-[10px]">taskpane.html</code> Office.js bootstrap.
                  </p>
                </div>
              </div>

              {/* Add-in Hosting Base URL + Pre-Flight Checker */}
              <div className="p-4 bg-slate-50 border border-slate-200 rounded-xl space-y-3">
                <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-2">
                  <div>
                    <h4 className="text-xs font-bold text-slate-800">1. Add-in Hosting URL &amp; Pre-Flight Check</h4>
                    <p className="text-[11px] text-slate-500 mt-0.5">
                      Microsoft Word fetches <code className="font-mono text-[10px]">/taskpane.html</code> and PNG icons from this public HTTPS URL.
                    </p>
                  </div>
                  {isAiStudioDevHost && suggestedSharedUrl && (
                    <button
                      onClick={() => setCustomBaseUrl(suggestedSharedUrl)}
                      className="shrink-0 px-2.5 py-1 bg-amber-100 hover:bg-amber-200 border border-amber-300 text-amber-900 rounded-lg text-[11px] font-bold transition cursor-pointer"
                    >
                      Use Public Shared URL (ais-pre-...)
                    </button>
                  )}
                </div>

                <div className="flex items-center gap-2">
                  <input
                    type="url"
                    value={customBaseUrl}
                    onChange={(e) => setCustomBaseUrl(e.target.value)}
                    placeholder="https://your-published-app-url.example.com"
                    className="flex-1 px-3 py-2 bg-white border border-slate-300 rounded-lg text-xs font-mono text-slate-800 focus:outline-none focus:ring-2 focus:ring-blue-500"
                  />
                  <button
                    onClick={() => setCustomBaseUrl(getDefaultHostBaseUrl())}
                    className="p-2 bg-white hover:bg-slate-100 border border-slate-300 rounded-lg text-slate-600 transition cursor-pointer"
                    title="Reset to current window URL"
                  >
                    <RotateCcw className="w-3.5 h-3.5" />
                  </button>
                </div>

                <div className="grid grid-cols-1 gap-1.5">
                  {validation.checks.map((chk) => (
                    <div
                      key={chk.id}
                      className={`px-3 py-2 rounded-lg border text-[11px] flex items-start gap-2 ${
                        chk.status === 'pass'
                          ? 'bg-emerald-50/70 border-emerald-200 text-emerald-900'
                          : chk.status === 'warn'
                          ? 'bg-amber-50 border-amber-200 text-amber-950'
                          : 'bg-rose-50 border-rose-200 text-rose-900'
                      }`}
                    >
                      {chk.status === 'pass' ? (
                        <CheckCircle2 className="w-3.5 h-3.5 text-emerald-600 shrink-0 mt-0.5" />
                      ) : chk.status === 'warn' ? (
                        <AlertTriangle className="w-3.5 h-3.5 text-amber-600 shrink-0 mt-0.5" />
                      ) : (
                        <XCircle className="w-3.5 h-3.5 text-rose-600 shrink-0 mt-0.5" />
                      )}
                      <div>
                        <span className="font-bold">{chk.label}: </span>
                        <span>{chk.detail}</span>
                      </div>
                    </div>
                  ))}
                </div>

                {/* Download & Copy Manifest Bar */}
                <div className="pt-2 border-t border-slate-200 flex flex-col sm:flex-row items-center justify-between gap-3">
                  <div className="text-[11px] text-slate-600 truncate max-w-full">
                    Target Taskpane: <code className="font-mono text-blue-700">{normalizeOfficeAddinBaseUrl(normalizedBaseUrl)}/taskpane.html</code>
                  </div>
                  <div className="flex items-center gap-2 w-full sm:w-auto shrink-0">
                    <button
                      onClick={handleCopyManifestUrl}
                      className="flex-1 sm:flex-none flex items-center justify-center gap-1.5 px-3 py-2 bg-white hover:bg-slate-100 border border-slate-200 text-slate-700 text-xs font-semibold rounded-lg transition cursor-pointer"
                      title="Copy direct manifest URL"
                    >
                      {copiedUrl ? <Check className="w-3.5 h-3.5 text-emerald-600" /> : <Copy className="w-3.5 h-3.5 text-slate-500" />}
                      <span>{copiedUrl ? 'Copied URL!' : 'Copy Manifest URL'}</span>
                    </button>
                    <button
                      onClick={handleDownloadWordManifest}
                      className="flex-1 sm:flex-none flex items-center justify-center gap-1.5 px-4 py-2 bg-blue-600 hover:bg-blue-700 text-white text-xs font-bold rounded-lg shadow-xs transition cursor-pointer"
                    >
                      <Download className="w-3.5 h-3.5" />
                      <span>Download manifest.xml</span>
                    </button>
                  </div>
                </div>
              </div>

              {/* Step-by-Step Installation Guides */}
              <div className="space-y-4">
                <h4 className="text-xs font-bold text-slate-800 uppercase tracking-wider">
                  2. How to Sideload &amp; Install into Microsoft Word
                </h4>

                <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
                  {/* Method A: Word for the Web (Office 365) */}
                  <div className="p-4 border border-slate-200 rounded-xl bg-white space-y-3">
                    <div className="flex items-center gap-2">
                      <div className="w-7 h-7 rounded-lg bg-blue-100 text-blue-700 flex items-center justify-center">
                        <Globe className="w-4 h-4" />
                      </div>
                      <div>
                        <h5 className="text-xs font-bold text-slate-800">Option 1: Word for the Web (Fastest)</h5>
                        <p className="text-[10px] text-slate-500">Works on Windows, Mac &amp; Linux — zero registry/share setup</p>
                      </div>
                    </div>
                    <ol className="text-xs text-slate-600 space-y-2 list-decimal list-inside pl-1">
                      <li>Make sure the Hosting URL above is your public HTTPS URL (publish this app or deploy to GitHub Pages first—Word rejects private <code className="font-mono text-[10px]">ais-dev-</code> or <code className="font-mono text-[10px]">http://localhost</code> URLs).</li>
                      <li>Open any document in <strong className="text-slate-800">Word on the Web (word.cloud.microsoft / office.com)</strong>.</li>
                      <li>Click <strong className="text-slate-800">Home &gt; Add-ins</strong> (or <strong className="text-slate-800">More Add-ins</strong>) &gt; <strong className="text-slate-800">My Add-ins</strong> &gt; <strong className="text-slate-800">Upload My Add-in</strong>.</li>
                      <li>Select <code className="bg-slate-100 px-1 py-0.5 rounded text-blue-700 font-mono text-[11px]">DocuVerify_Word_Manifest.xml</code> and click <strong className="text-slate-800">Upload</strong>.</li>
                      <li>Open the <strong className="text-slate-800">Home</strong> tab &gt; <strong className="text-slate-800">Open QA Taskpane</strong>!</li>
                    </ol>
                  </div>

                  {/* Method B: Word Desktop (Windows / Mac) */}
                  <div className="p-4 border border-slate-200 rounded-xl bg-white space-y-3">
                    <div className="flex items-center gap-2">
                      <div className="w-7 h-7 rounded-lg bg-indigo-100 text-indigo-700 flex items-center justify-center">
                        <Laptop className="w-4 h-4" />
                      </div>
                      <div>
                        <h5 className="text-xs font-bold text-slate-800">Option 2: Microsoft Word Desktop (Win / Mac)</h5>
                        <p className="text-[10px] text-slate-500">Requires Network Share (Windows) or WEF folder (macOS)</p>
                      </div>
                    </div>
                    <div className="text-xs text-slate-600 space-y-2.5">
                      <div>
                        <p className="font-bold text-slate-800 text-[11px]">Windows:</p>
                        <p className="text-[11px] leading-relaxed">
                          Modern Word blocks local <code className="font-mono text-[10px]">C:\</code> paths. Right-click your manifest folder &gt; <em>Properties &gt; Sharing &gt; Share</em> to get a network path (<code className="font-mono text-[10px]">\\YOUR-PC\Share</code>), add that network path under <strong>File &gt; Options &gt; Trust Center &gt; Trusted Add-in Catalogs</strong> (check <em>Show in Menu</em>), restart Word, then go to <strong>Home &gt; Add-ins &gt; Shared Folder</strong>.
                        </p>
                      </div>
                      <div>
                        <div className="flex items-center justify-between">
                          <p className="font-bold text-slate-800 text-[11px]">macOS:</p>
                          <button
                            onClick={handleCopyMacWefCommand}
                            className="text-[10px] text-indigo-600 hover:underline font-semibold cursor-pointer"
                          >
                            {copiedMacCmd ? 'Copied!' : 'Copy Terminal Command'}
                          </button>
                        </div>
                        <p className="text-[11px] leading-relaxed">
                          Copy the XML into <code className="bg-slate-100 px-1 py-0.5 rounded font-mono text-[10px]">~/Library/Containers/com.microsoft.Word/Data/Documents/wef/</code>, restart Word, and open <strong>Home &gt; Add-ins &gt; Developer Add-ins</strong>.
                        </p>
                      </div>
                    </div>
                  </div>

                  {/* Method C: Microsoft 365 Admin Center */}
                  <div className="md:col-span-2 p-4 border border-indigo-200 rounded-xl bg-indigo-50/40 space-y-2">
                    <div className="flex items-center gap-2">
                      <ShieldCheck className="w-4 h-4 text-indigo-700" />
                      <h5 className="text-xs font-bold text-indigo-950">Option 3: Organization-Wide Deployment (Microsoft 365 Admin Center)</h5>
                    </div>
                    <p className="text-xs text-slate-600 leading-relaxed">
                      In <strong className="text-slate-800">Microsoft 365 Admin Center &gt; Settings &gt; Integrated Apps &gt; Upload custom apps</strong>, choose <em>Office Add-in</em> and upload <code className="bg-white px-1 py-0.5 rounded border border-indigo-100 text-indigo-700 font-mono text-[11px]">DocuVerify_Word_Manifest.xml</code> (or paste the HTTPS manifest URL) to roll out the <strong>DocuVerify QA</strong> button onto every user&apos;s Word Home ribbon.
                    </p>
                  </div>
                </div>
              </div>

              {/* Try Interactive Simulator / Live Taskpane Callout */}
              <div className="p-4 bg-gradient-to-r from-blue-50 to-indigo-50 border border-blue-200 rounded-xl flex flex-col sm:flex-row items-center justify-between gap-4">
                <div className="flex items-center gap-3">
                  <div className="w-9 h-9 rounded-lg bg-blue-600 text-white flex items-center justify-center shrink-0 shadow-xs">
                    <Monitor className="w-5 h-5" />
                  </div>
                  <div>
                    <h5 className="text-xs font-bold text-blue-950">Preview Word Experience Before Deploying</h5>
                    <p className="text-[11px] text-blue-800 mt-0.5">
                      Test the simulated Word ribbon &amp; table highlighting or open the live Office.js Taskpane view directly.
                    </p>
                  </div>
                </div>
                <div className="flex items-center gap-2 shrink-0">
                  {onLaunchLiveTaskpane && (
                    <button
                      onClick={() => {
                        onClose();
                        onLaunchLiveTaskpane();
                      }}
                      className="px-3 py-2 bg-white hover:bg-blue-50 border border-blue-300 text-blue-700 text-xs font-bold rounded-lg transition cursor-pointer"
                    >
                      Open Live Taskpane
                    </button>
                  )}
                  <button
                    onClick={() => {
                      onClose();
                      onLaunchWordSimulator();
                    }}
                    className="px-4 py-2 bg-blue-600 hover:bg-blue-700 text-white text-xs font-bold rounded-lg shadow-xs transition flex items-center gap-1.5 cursor-pointer"
                  >
                    <Play className="w-3.5 h-3.5" />
                    <span>Open Simulator</span>
                  </button>
                </div>
              </div>
            </div>
          )}

          {/* TAB 2: MICROSOFT EXCEL */}
          {activeTab === 'excel' && (
            <div className="space-y-6">
              <div className="p-4 bg-amber-50 border border-amber-200 rounded-xl flex items-start gap-3">
                <FileSpreadsheet className="w-5 h-5 text-amber-600 shrink-0 mt-0.5" />
                <div>
                  <h4 className="text-xs font-bold text-amber-950">Excel Workbook Support (Word First)</h4>
                  <p className="text-[11px] text-amber-900 mt-1 leading-relaxed">
                    The active Office Add-in manifest targets <strong>Microsoft Word</strong> (<code className="font-mono">WordApi 1.1+</code>) for full OOXML table extraction, margin commenting, and batch fixes. For spreadsheet data, you can export or import <code className="font-mono">.csv</code> schedules directly in the main DocuVerify Studio.
                  </p>
                </div>
              </div>
            </div>
          )}

          {/* TAB 3: ADOBE ACROBAT PRO */}
          {activeTab === 'acrobat' && (
            <div className="space-y-6">
              <div className="p-4 bg-rose-50 border border-rose-200 rounded-xl flex items-start gap-3">
                <Printer className="w-5 h-5 text-rose-600 shrink-0 mt-0.5" />
                <div>
                  <h4 className="text-xs font-bold text-rose-950">Adobe Acrobat Pro Automation &amp; Action Wizard</h4>
                  <p className="text-[11px] text-rose-800 mt-1 leading-relaxed">
                    Install the DocuVerify QA Preflight script into Adobe Acrobat Pro to verify PDF documents, detect unresolved placeholders ([TBD], [DRAFT]), audit document metadata (Title, Author, Permissions), and ensure print compliance directly in Acrobat.
                  </p>
                </div>
              </div>

              <div className="p-4 bg-slate-50 border border-slate-200 rounded-xl flex items-center justify-between gap-3">
                <div>
                  <h4 className="text-xs font-bold text-slate-800">DocuVerify Acrobat Pro Script (JavaScript Plugin)</h4>
                  <p className="text-[11px] text-slate-500 mt-0.5">
                    Folder-level Acrobat script that registers a "DocuVerify QA Audit..." tool in Acrobat's menu
                  </p>
                </div>
                <button
                  onClick={handleDownloadAcrobatScript}
                  className="flex items-center gap-1.5 px-4 py-2 bg-rose-600 hover:bg-rose-700 text-white text-xs font-bold rounded-lg shadow-xs transition"
                >
                  <Download className="w-3.5 h-3.5" />
                  <span>Download DocuVerify_Acrobat_QA.js</span>
                </button>
              </div>

              <div className="border border-slate-200 rounded-xl p-4 space-y-3 bg-white">
                <h5 className="text-xs font-bold text-slate-800">How to Install in Adobe Acrobat Pro:</h5>
                <div className="space-y-2 text-xs text-slate-600">
                  <p>Copy the downloaded <code className="bg-slate-100 px-1 py-0.5 rounded text-rose-700 font-mono text-[11px]">DocuVerify_Acrobat_QA.js</code> file to your Acrobat JavaScript folder:</p>
                  <div className="p-2.5 bg-slate-900 text-slate-200 rounded-lg font-mono text-[11px] space-y-1">
                    <p className="text-slate-400"># Windows:</p>
                    <p>C:\Users\&lt;YourUsername&gt;\AppData\Roaming\Adobe\Acrobat\Privileged\DC\JavaScripts\</p>
                    <p className="text-slate-400 mt-1"># macOS:</p>
                    <p>~/Library/Application Support/Adobe/Acrobat/DC/JavaScripts/</p>
                  </div>
                  <p>Restart Adobe Acrobat Pro. A new item <strong className="text-slate-800">Tools &gt; DocuVerify QA Audit...</strong> will now appear whenever any PDF report is open.</p>
                </div>
              </div>
            </div>
          )}

          {/* TAB 4: GOOGLE DOCS */}
          {activeTab === 'gdocs' && (
            <div className="space-y-6">
              <div className="p-4 bg-indigo-50 border border-indigo-200 rounded-xl flex items-start gap-3">
                <Globe className="w-5 h-5 text-indigo-600 shrink-0 mt-0.5" />
                <div>
                  <h4 className="text-xs font-bold text-indigo-950">Google Docs &amp; Google Workspace Add-on</h4>
                  <p className="text-[11px] text-indigo-800 mt-1 leading-relaxed">
                    Embed the DocuVerify QA taskpane directly as a sidebar in Google Docs using Apps Script. Audits live document text with zero formatting alterations.
                  </p>
                </div>
              </div>

              <div className="p-4 bg-slate-50 border border-slate-200 rounded-xl flex items-center justify-between gap-3">
                <div>
                  <h4 className="text-xs font-bold text-slate-800">Google Apps Script Connector (.gs)</h4>
                  <p className="text-[11px] text-slate-500 mt-0.5">
                    Embeds the live DocuVerify QA sidebar directly into any Google Doc
                  </p>
                </div>
                <button
                  onClick={handleDownloadGoogleDocsScript}
                  className="flex items-center gap-1.5 px-4 py-2 bg-indigo-600 hover:bg-indigo-700 text-white text-xs font-bold rounded-lg shadow-xs transition"
                >
                  <Download className="w-3.5 h-3.5" />
                  <span>Download Code.gs</span>
                </button>
              </div>

              <div className="border border-slate-200 rounded-xl p-4 space-y-2 bg-white">
                <h5 className="text-xs font-bold text-slate-800">3-Minute Setup in Google Docs:</h5>
                <ol className="text-xs text-slate-600 space-y-2 list-decimal list-inside pl-1">
                  <li>In Google Docs, click <strong className="text-slate-800">Extensions &gt; Apps Script</strong>.</li>
                  <li>Paste the code from <code className="bg-slate-100 px-1 py-0.5 rounded text-indigo-700 font-mono text-[11px]">DocuVerify_GoogleDocs.gs</code> into <strong className="text-slate-800">Code.gs</strong>.</li>
                  <li>Click <strong className="text-slate-800">Save</strong> and then <strong className="text-slate-800">Run &gt; onOpen</strong>.</li>
                  <li>Return to your Google Doc. Click <strong className="text-slate-800">DocuVerify QA &gt; Open QA Taskpane</strong> in the top menu bar!</li>
                </ol>
              </div>
            </div>
          )}
        </div>

        {/* Footer */}
        <div className="px-6 py-3.5 bg-slate-50 border-t border-slate-200 flex items-center justify-between">
          <div className="flex items-center gap-2 text-xs text-slate-500">
            <ShieldCheck className="w-4 h-4 text-emerald-600" />
            <span>Zero cloud transfer &bull; Client-side security &bull; Compatible with Office 365, 2021, 2019</span>
          </div>
          <button
            onClick={onClose}
            className="px-4 py-2 bg-white hover:bg-slate-100 border border-slate-200 text-slate-700 text-xs font-semibold rounded-lg transition"
          >
            Close
          </button>
        </div>
      </div>
    </div>
  );
};
