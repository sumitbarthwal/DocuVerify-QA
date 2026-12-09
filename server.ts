import express from 'express';
import path from 'path';
import { GoogleGenAI, Type } from '@google/genai';
import { createServer as createViteServer } from 'vite';
import { generateOfficeManifestXml } from './src/services/officeAddinService';

const PORT = 3000;

// Lazy initialization of Gemini client with recommended telemetry User-Agent
let aiClient: GoogleGenAI | null = null;
function getAIClient(): GoogleGenAI {
  if (!aiClient) {
    const apiKey = process.env.GEMINI_API_KEY;
    if (!apiKey) {
      throw new Error('GEMINI_API_KEY environment variable is not configured');
    }
    aiClient = new GoogleGenAI({ 
      apiKey,
      httpOptions: {
        headers: {
          'User-Agent': 'aistudio-build',
        },
      },
    });
  }
  return aiClient;
}

// Allowed non-paid fallback models from @google/genai guidelines in priority order
const FALLBACK_MODELS = ['gemini-4-hydrogen', 'gemini-3.1-flash-lite'];

function isHighDemandOrTransientError(error: any): boolean {
  if (!error) return false;
  const str = String(error.message || error.status || error || '').toLowerCase();
  const code = error.status || error.code || (error.error && error.error.code);
  return (
    code === 503 ||
    code === 429 ||
    code === 'UNAVAILABLE' ||
    code === 'RESOURCE_EXHAUSTED' ||
    str.includes('503') ||
    str.includes('high demand') ||
    str.includes('unavailable') ||
    str.includes('resource_exhausted') ||
    str.includes('overloaded') ||
    str.includes('try again later') ||
    str.includes('rate limit')
  );
}

function sleep(ms: number): Promise<void> {
  return new Promise((resolve) => setTimeout(resolve, ms));
}

/**
 * Resilient Gemini caller that handles transient 503 high-demand spikes
 * via exponential jittered backoff and automatic model failover across supported models.
 */
async function callGeminiWithResilience(
  ai: GoogleGenAI,
  options: { contents: string | Array<any>; config?: any }
): Promise<{ text: string; modelUsed: string }> {
  let lastError: any = null;

  for (const model of FALLBACK_MODELS) {
    for (let attempt = 1; attempt <= 2; attempt++) {
      try {
        const response = await ai.models.generateContent({
          model,
          contents: options.contents,
          config: options.config,
        });
        return {
          text: response.text || '',
          modelUsed: model,
        };
      } catch (err: any) {
        lastError = err;
        const isTransient = isHighDemandOrTransientError(err);
        console.warn(`[Gemini API] Model ${model} (attempt ${attempt}/2) encountered:`, err?.message || err);

        if (isTransient && attempt < 2) {
          // Brief jittered pause before retrying the same model
          const delay = 600 + Math.random() * 400;
          await sleep(delay);
          continue;
        }

        // If high demand, immediately break to fail over to next model
        if (isTransient) {
          break;
        }

        // Non-transient error (invalid prompt / syntax)
        throw err;
      }
    }
  }

  throw lastError;
}

async function startServer() {
  const app = express();

  // Middleware for parsing JSON with generous payload limits for reports
  app.use(express.json({ limit: '15mb' }));

  // -------------------------------------------------------------
  // API ROUTES (Always before Vite / static fallback)
  // -------------------------------------------------------------

  // Health & AI capability check
  app.get('/api/health', (req, res) => {
    const hasKey = Boolean(process.env.GEMINI_API_KEY && process.env.GEMINI_API_KEY.trim().length > 0);
    res.json({
      status: 'ok',
      service: "Chingham's DocuVerify QA Engine",
      aiAvailable: hasKey,
      timestamp: new Date().toISOString(),
    });
  });

  // -------------------------------------------------------------
  // NATIVE EDITOR ADD-IN & MANIFEST ENDPOINTS
  // Microsoft Word Office.js, Adobe Acrobat & Google Docs
  // -------------------------------------------------------------
  const setOfficeCorsHeaders = (res: express.Response) => {
    res.setHeader('Access-Control-Allow-Origin', '*');
    res.setHeader('Access-Control-Allow-Methods', 'GET, HEAD, OPTIONS');
    res.setHeader('Access-Control-Allow-Headers', 'Content-Type');
    res.setHeader('Cache-Control', 'no-cache');
  };

  app.use(['/manifest.xml', '/office-manifest.xml', '/api/addin', '/addin-icon-16.png', '/addin-icon-32.png', '/addin-icon-64.png', '/addin-icon-80.png', '/taskpane.html'], (req, res, next) => {
    setOfficeCorsHeaders(res);
    if (req.method === 'OPTIONS') {
      return res.sendStatus(204);
    }
    next();
  });

  const resolveHostUrl = (req: express.Request) => {
    const requestedBase = typeof req.query.baseUrl === 'string' ? req.query.baseUrl.trim() : '';
    if (requestedBase && /^https?:\/\//i.test(requestedBase)) {
      return requestedBase;
    }
    const rawProto = String(req.headers['x-forwarded-proto'] || req.protocol || 'https').split(',')[0].trim();
    const host = req.get('host') || 'localhost:3000';
    const isLocal = /^(localhost|127\.0\.0\.1)(:|$)/i.test(host);
    const proto = !isLocal ? 'https' : rawProto;
    return `${proto}://${host}`;
  };

  // Direct Office Add-in manifest route
  app.get(['/manifest.xml', '/office-manifest.xml'], (req, res) => {
    const hostUrl = resolveHostUrl(req);
    res.setHeader('Content-Type', 'application/xml; charset=utf-8');
    res.send(generateOfficeManifestXml(hostUrl));
  });

  // Downloadable manifest file
  app.get('/api/addin/manifest.xml', (req, res) => {
    const hostUrl = resolveHostUrl(req);
    res.setHeader('Content-Type', 'application/xml; charset=utf-8');
    res.setHeader('Content-Disposition', 'attachment; filename="DocuVerify_Word_Manifest.xml"');
    res.send(generateOfficeManifestXml(hostUrl));
  });

  // Downloadable Adobe Acrobat Pro Action Script
  app.get('/api/addin/acrobat-action.js', (req, res) => {
    const proto = req.headers['x-forwarded-proto'] || req.protocol || 'https';
    const host = req.get('host');
    const hostUrl = `${proto}://${host}`;
    const script = `/* DocuVerify QA - Adobe Acrobat Pro Automation Script */
app.addMenuItem({
  cName: "DocuVerifyQA",
  cUser: "DocuVerify QA Audit...",
  cParent: "Tools",
  cExec: "runDocuVerifyAudit();",
  cEnable: "event.rc = (event.target != null);",
  nPos: 0
});
function runDocuVerifyAudit() {
  if (!this.numPages) {
    app.alert("No PDF document open.", 3);
    return;
  }
  app.beginPriv();
  var fullText = "";
  for (var i = 0; i < Math.min(this.numPages, 100); i++) {
    var words = this.getPageNumWords(i);
    for (var w = 0; w < words; w++) fullText += this.getPageNthWord(i, w, false) + " ";
  }
  var issues = 0;
  var rep = "DocuVerify PDF Preflight QA for: " + this.documentFileName + "\\n\\n";
  if (/\\[(TBD|TODO|PENDING|INSERT|DRAFT)\\]/i.test(fullText)) {
    issues++;
    rep += "[CRITICAL] Unresolved draft placeholders found.\\n";
  }
  rep += "\\nPages: " + this.numPages + " | Title: " + (this.info.title || "None");
  rep += "\\n\\nOpen full interactive studio at: ${hostUrl}";
  app.alert(rep, issues === 0 ? 3 : 1);
  app.endPriv();
}`;
    res.setHeader('Content-Type', 'application/javascript; charset=utf-8');
    res.setHeader('Content-Disposition', 'attachment; filename="DocuVerify_Acrobat_QA.js"');
    res.send(script);
  });

  // Downloadable Google Docs Apps Script
  app.get('/api/addin/google-docs.gs', (req, res) => {
    const proto = req.headers['x-forwarded-proto'] || req.protocol || 'https';
    const host = req.get('host');
    const hostUrl = `${proto}://${host}`;
    const script = `function onOpen() {
  DocumentApp.getUi()
    .createMenu('DocuVerify QA')
    .addItem('Open QA Taskpane', 'showSidebar')
    .addToUi();
}
function showSidebar() {
  var html = HtmlService.createHtmlOutput(
    '<iframe src="${hostUrl}/?mode=taskpane" style="width:100%;height:100%;border:none;"></iframe>'
  ).setTitle('DocuVerify QA Assistant').setWidth(360);
  DocumentApp.getUi().showSidebar(html);
}`;
    res.setHeader('Content-Type', 'text/plain; charset=utf-8');
    res.setHeader('Content-Disposition', 'attachment; filename="DocuVerify_GoogleDocs.gs"');
    res.send(script);
  });

  // POST /api/ai/audit - Extended Online AI QA Audit
  app.post('/api/ai/audit', async (req, res) => {
    try {
      const { content, filename } = req.body;
      if (!content || typeof content !== 'string') {
        return res.status(400).json({ error: 'Document content is required for AI audit' });
      }

      if (!process.env.GEMINI_API_KEY) {
        return res.status(503).json({ 
          error: 'AI service currently offline. GEMINI_API_KEY secret is not configured in settings.',
          aiAvailable: false
        });
      }

      const ai = getAIClient();

      const prompt = `You are a world-class Quality Assurance, Insurance Survey, and Technical Document Audit Expert.
Analyze the following document and identify critical inconsistencies, calculation errors, grammar mistakes, ambiguous statements, missing annexures/photos, and formatting issues.

DOCUMENT TO AUDIT (${filename || 'Document'}):
"""
${content.slice(0, 24000)}
"""

Respond ONLY with a JSON array of issues (maximum 12 most important issues).
Each object MUST have this exact schema:
{
  "category": "grammar" | "data-continuity" | "uniformity" | "placeholder" | "typography",
  "severity": "critical" | "warning" | "suggestion",
  "title": "Short title (3-6 words)",
  "description": "Clear explanation of the error or discrepancy",
  "originalText": "The exact verbatim substring in the document that contains the issue",
  "suggestedText": "The precise professional replacement text",
  "explanation": "Why this change is needed",
  "autoApplicable": boolean
}
Do not wrap in markdown quotes if possible, output pure JSON array.`;

      const result = await callGeminiWithResilience(ai, {
        contents: prompt,
        config: {
          responseMimeType: 'application/json',
          responseSchema: {
            type: Type.ARRAY,
            items: {
              type: Type.OBJECT,
              properties: {
                category: { type: Type.STRING },
                severity: { type: Type.STRING },
                title: { type: Type.STRING },
                description: { type: Type.STRING },
                originalText: { type: Type.STRING },
                suggestedText: { type: Type.STRING },
                explanation: { type: Type.STRING },
                autoApplicable: { type: Type.BOOLEAN },
              },
              required: ['category', 'severity', 'title', 'description', 'originalText', 'suggestedText'],
            },
          },
        },
      });

      const responseText = result.text || '[]';
      let parsedIssues: any[] = [];
      try {
        parsedIssues = JSON.parse(responseText);
      } catch (parseErr) {
        // Fallback cleanup if response contains markdown block
        const cleaned = responseText.replace(/```json/gi, '').replace(/```/g, '').trim();
        parsedIssues = JSON.parse(cleaned);
      }

      const allowedCategories = new Set(['grammar', 'data-continuity', 'uniformity', 'placeholder', 'typography']);
      const allowedSeverities = new Set(['critical', 'warning', 'suggestion']);

      // Format and strictly ground offsets against document content
      const validatedIssues = (Array.isArray(parsedIssues) ? parsedIssues : [])
        .map((item, idx) => {
          const originalText = String(item.originalText || '').trim();
          if (!originalText) return null;

          let matchedSlice = originalText;
          let startOffset = content.indexOf(originalText);
          if (startOffset === -1) {
            // Case-insensitive fallback if model altered casing slightly
            const lowerIdx = content.toLowerCase().indexOf(originalText.toLowerCase());
            if (lowerIdx !== -1) {
              startOffset = lowerIdx;
              matchedSlice = content.slice(lowerIdx, lowerIdx + originalText.length);
            }
          }

          if (startOffset === -1) {
            return null; // Reject ungrounded AI hallucinations that do not exist in the document
          }

          const endOffset = startOffset + matchedSlice.length;
          const textBefore = content.slice(0, startOffset);
          const lineNumber = (textBefore.match(/\n/g) || []).length + 1;
          const suggestedText = String(item.suggestedText ?? matchedSlice);
          const category = allowedCategories.has(item.category) ? item.category : 'data-continuity';
          const severity = allowedSeverities.has(item.severity) ? item.severity : 'warning';

          return {
            id: `ai-issue-${Date.now()}-${idx}-${Math.random().toString(36).slice(2, 6)}`,
            category,
            severity,
            title: String(item.title || 'AI Audit Finding').slice(0, 80),
            description: String(item.description || ''),
            originalText: matchedSlice,
            suggestedText,
            startOffset,
            endOffset,
            lineNumber,
            ruleId: `ai-extended-${category}`,
            autoApplicable: Boolean(item.autoApplicable) && suggestedText !== matchedSlice,
            explanation: String(item.explanation || 'Identified via Gemini Extended Audit scan'),
            isAiGenerated: true,
            aiConfidence: 0.94,
          };
        })
        .filter((x): x is NonNullable<typeof x> => x !== null);

      res.json({
        success: true,
        issues: validatedIssues,
        count: validatedIssues.length,
        model: result.modelUsed,
      });
    } catch (error: any) {
      console.error('Gemini Audit API error:', error);
      const isHighDemand = isHighDemandOrTransientError(error);
      const statusCode = isHighDemand ? 503 : 500;
      const userMessage = isHighDemand
        ? 'The Gemini AI model is currently experiencing high demand. Spikes are temporary—please try again in a moment.'
        : (error.message || 'Failed to complete AI document audit');

      res.status(statusCode).json({ 
        error: userMessage,
        isHighDemand,
        details: String(error)
      });
    }
  });

  // POST /api/ai/suggest-fix - Smart Rewrite & Fix Variations
  app.post('/api/ai/suggest-fix', async (req, res) => {
    try {
      const { originalText, context, description, issueType } = req.body;
      if (!originalText) {
        return res.status(400).json({ error: 'originalText is required' });
      }

      if (!process.env.GEMINI_API_KEY) {
        return res.status(503).json({ error: 'AI service unavailable - GEMINI_API_KEY not set' });
      }

      const ai = getAIClient();

      const prompt = `You are a professional survey and document editor.
An issue was flagged in a document:
- Original Text: "${originalText}"
- Context: "${(context || '').slice(0, 300)}"
- Issue Description: "${description || ''}"
- Issue Type: "${issueType || 'correction'}"

Provide exactly 3 distinct replacement options for "${originalText}":
1. "Formal/Technical": Highly formal, rigorous, insurance or corporate standard
2. "Direct/Concise": Clear, succinct, and eliminating redundancy
3. "Contextual Best Fit": Natural phrasing that preserves surrounding syntax

Respond ONLY with a JSON array of 3 objects:
[
  { "label": "Formal Technical", "replacementText": "...", "reason": "..." },
  { "label": "Direct & Concise", "replacementText": "...", "reason": "..." },
  { "label": "Contextual Fit", "replacementText": "...", "reason": "..." }
]`;

      const result = await callGeminiWithResilience(ai, {
        contents: prompt,
        config: {
          responseMimeType: 'application/json',
          responseSchema: {
            type: Type.ARRAY,
            items: {
              type: Type.OBJECT,
              properties: {
                label: { type: Type.STRING },
                replacementText: { type: Type.STRING },
                reason: { type: Type.STRING },
              },
              required: ['label', 'replacementText', 'reason'],
            },
          },
        },
      });

      const responseText = result.text || '[]';
      let suggestions: any[] = [];
      try {
        suggestions = JSON.parse(responseText);
      } catch {
        const cleaned = responseText.replace(/```json/gi, '').replace(/```/g, '').trim();
        suggestions = JSON.parse(cleaned);
      }

      res.json({
        success: true,
        suggestions: Array.isArray(suggestions) ? suggestions : [],
        model: result.modelUsed,
      });
    } catch (error: any) {
      console.error('Gemini Suggest Fix API error:', error);
      const isHighDemand = isHighDemandOrTransientError(error);
      const statusCode = isHighDemand ? 503 : 500;
      const userMessage = isHighDemand
        ? 'AI rewrite service is currently experiencing high demand. Please try again in a moment.'
        : (error.message || 'Failed to generate AI fix suggestions');

      res.status(statusCode).json({ 
        error: userMessage,
        isHighDemand,
      });
    }
  });

  // POST /api/ai/executive-summary - Generate Executive Audit Brief
  app.post('/api/ai/executive-summary', async (req, res) => {
    try {
      const { content, filename, issuesCount, qualityScore } = req.body;
      if (!content) {
        return res.status(400).json({ error: 'Document content is required' });
      }

      if (!process.env.GEMINI_API_KEY) {
        return res.status(503).json({ error: 'AI service unavailable - GEMINI_API_KEY not set' });
      }

      const ai = getAIClient();

      const prompt = `You are a Senior Lead Auditor and Surveyor Executive.
Review the following document and QA assessment metrics:
- Filename: ${filename || 'Report.docx'}
- Detected Inconsistencies/Errors: ${issuesCount ?? 0}
- Current Quality Score: ${qualityScore ?? 85}%

DOCUMENT EXCERPT:
"""
${content.slice(0, 18000)}
"""

Produce an Executive Audit Brief in JSON with the following structure:
{
  "executiveOverview": "A 2-3 sentence high-level executive summary of the document purpose and overall compliance status.",
  "keyFindings": ["Finding 1 with data points", "Finding 2 with figures", "Finding 3"],
  "riskFlags": ["Risk or liability gap 1", "Risk 2"],
  "dataQualityScore": number between 0 and 100,
  "recommendations": ["Recommendation 1 for surveyor/underwriter", "Recommendation 2"]
}`;

      const result = await callGeminiWithResilience(ai, {
        contents: prompt,
        config: {
          responseMimeType: 'application/json',
          responseSchema: {
            type: Type.OBJECT,
            properties: {
              executiveOverview: { type: Type.STRING },
              keyFindings: { type: Type.ARRAY, items: { type: Type.STRING } },
              riskFlags: { type: Type.ARRAY, items: { type: Type.STRING } },
              dataQualityScore: { type: Type.NUMBER },
              recommendations: { type: Type.ARRAY, items: { type: Type.STRING } },
            },
            required: ['executiveOverview', 'keyFindings', 'riskFlags', 'dataQualityScore', 'recommendations'],
          },
        },
      });

      const responseText = result.text || '{}';
      let summaryResult: any = {};
      try {
        summaryResult = JSON.parse(responseText);
      } catch {
        const cleaned = responseText.replace(/```json/gi, '').replace(/```/g, '').trim();
        summaryResult = JSON.parse(cleaned);
      }

      res.json({
        success: true,
        summary: summaryResult,
        model: result.modelUsed,
      });
    } catch (error: any) {
      console.error('Gemini Executive Summary API error:', error);
      const isHighDemand = isHighDemandOrTransientError(error);
      const statusCode = isHighDemand ? 503 : 500;
      const userMessage = isHighDemand
        ? 'AI Executive Brief service is currently experiencing high demand. Please try again in a moment.'
        : (error.message || 'Failed to generate AI executive summary');

      res.status(statusCode).json({ 
        error: userMessage,
        isHighDemand,
      });
    }
  });

  // POST /api/ai/ocr-cross-check - Multimodal Image OCR + Document Cross-Checking
  app.post('/api/ai/ocr-cross-check', async (req, res) => {
    try {
      const { documentText, filename, images } = req.body;
      if (!Array.isArray(images) || images.length === 0) {
        return res.status(400).json({ error: 'At least one photograph is required for OCR verification' });
      }

      if (!process.env.GEMINI_API_KEY) {
        return res.status(503).json({
          error: 'OCR AI service unavailable — GEMINI_API_KEY secret is not configured.',
          aiAvailable: false,
        });
      }

      const safeDocText = typeof documentText === 'string' ? documentText : '';
      const validImages = images
        .filter((img: any) => img && typeof img.base64Data === 'string' && img.base64Data.length > 20)
        .slice(0, 10);

      if (validImages.length === 0) {
        return res.status(400).json({ error: 'No valid decodable image payloads provided' });
      }

      const ai = getAIClient();

      const parts: Array<any> = [
        {
          text: `You are a Forensic Document Auditor and OCR Verification Specialist.
You are given ${validImages.length} photograph(s)/scan(s) from "${filename || 'Document'}" along with the document's body text.

TASKS:
1. For each photograph [Image #index], extract all visible text, numbers, table figures, invoice/receipt line items, formulas, labels, dates, serial/policy/VIN/meter IDs, and totals accurately in "extractedImages".
2. Verify internal calculations inside each image (e.g., line-item sums, subtotal + tax = total, quantity × rate, percentages, differences).
3. Cross-check every number, calculation total, date, measurement, name, and reference ID found inside the photographs against the document's prose and tables below.
4. Report any contradictions, calculation mismatches, date discrepancies, wrong reference IDs, or text errors in "findings". Do NOT invent mismatches if the photograph matches the document or has no readable text.

DOCUMENT TEXT CONTEXT:
"""
${safeDocText.slice(0, 22000)}
"""`,
        },
      ];

      for (const img of validImages) {
        const idx = typeof img.imageIndex === 'number' ? img.imageIndex : 0;
        const mimeType = typeof img.mimeType === 'string' && img.mimeType.startsWith('image/') ? img.mimeType : 'image/png';
        parts.push({
          text: `[Image #${idx}${img.alt ? ` — Caption/Alt: "${String(img.alt).slice(0, 120)}"` : ''}]`,
        });
        parts.push({
          inlineData: {
            mimeType,
            data: img.base64Data,
          },
        });
      }

      const result = await callGeminiWithResilience(ai, {
        contents: parts,
        config: {
          responseMimeType: 'application/json',
          responseSchema: {
            type: Type.OBJECT,
            properties: {
              extractedImages: {
                type: Type.ARRAY,
                items: {
                  type: Type.OBJECT,
                  properties: {
                    imageIndex: { type: Type.NUMBER },
                    summary: { type: Type.STRING },
                    extractedText: { type: Type.STRING },
                    detectedNumbers: { type: Type.ARRAY, items: { type: Type.STRING } },
                    calculationsFound: { type: Type.ARRAY, items: { type: Type.STRING } },
                  },
                  required: ['imageIndex', 'summary', 'extractedText'],
                },
              },
              findings: {
                type: Type.ARRAY,
                items: {
                  type: Type.OBJECT,
                  properties: {
                    imageIndex: { type: Type.NUMBER },
                    severity: { type: Type.STRING },
                    conflictType: { type: Type.STRING },
                    title: { type: Type.STRING },
                    description: { type: Type.STRING },
                    imageSnippet: { type: Type.STRING },
                    matchedDocumentText: { type: Type.STRING },
                    suggestedFix: { type: Type.STRING },
                  },
                  required: ['imageIndex', 'severity', 'conflictType', 'title', 'description', 'imageSnippet'],
                },
              },
            },
            required: ['extractedImages', 'findings'],
          },
        },
      });

      const rawText = result.text || '{}';
      let parsed: any = {};
      try {
        parsed = JSON.parse(rawText);
      } catch {
        const cleaned = rawText.replace(/```json/gi, '').replace(/```/g, '').trim();
        parsed = JSON.parse(cleaned);
      }

      const extractedImages = Array.isArray(parsed.extractedImages) ? parsed.extractedImages : [];
      const rawFindings = Array.isArray(parsed.findings) ? parsed.findings : [];
      const allowedSeverities = new Set(['critical', 'warning', 'suggestion']);

      const findings = rawFindings.map((item: any, idx: number) => {
        const matchedRaw = String(item.matchedDocumentText || '').trim();
        let startOffset = -1;
        let endOffset = -1;
        let matchedSlice = matchedRaw;

        if (matchedRaw && safeDocText) {
          startOffset = safeDocText.indexOf(matchedRaw);
          if (startOffset === -1) {
            const lowerIdx = safeDocText.toLowerCase().indexOf(matchedRaw.toLowerCase());
            if (lowerIdx !== -1) {
              startOffset = lowerIdx;
              matchedSlice = safeDocText.slice(lowerIdx, lowerIdx + matchedRaw.length);
            }
          }
          if (startOffset !== -1) {
            endOffset = startOffset + matchedSlice.length;
          }
        }

        const lineNumber =
          startOffset >= 0 ? (safeDocText.slice(0, startOffset).match(/\n/g) || []).length + 1 : 1;

        return {
          id: `ocr-ai-${Date.now()}-${idx}-${Math.random().toString(36).slice(2, 6)}`,
          imageIndex: typeof item.imageIndex === 'number' ? item.imageIndex : 0,
          severity: allowedSeverities.has(item.severity) ? item.severity : 'warning',
          conflictType: String(item.conflictType || 'cross-check-mismatch'),
          title: String(item.title || 'Photo OCR Discrepancy').slice(0, 90),
          description: String(item.description || ''),
          imageSnippet: String(item.imageSnippet || ''),
          matchedDocumentText: startOffset >= 0 ? matchedSlice : '',
          suggestedFix: String(item.suggestedFix || ''),
          startOffset,
          endOffset,
          lineNumber,
        };
      });

      res.json({
        success: true,
        extractedImages,
        findings,
        model: result.modelUsed,
      });
    } catch (error: any) {
      console.error('Gemini OCR Cross-Check API error:', error);
      const isHighDemand = isHighDemandOrTransientError(error);
      const statusCode = isHighDemand ? 503 : 500;
      const userMessage = isHighDemand
        ? 'OCR AI service is experiencing high demand. Please try again in a moment.'
        : (error.message || 'Failed to run OCR cross-check');

      res.status(statusCode).json({
        error: userMessage,
        isHighDemand,
      });
    }
  });

  // -------------------------------------------------------------
  // VITE / STATIC CLIENT DELIVERY
  // -------------------------------------------------------------
  if (process.env.NODE_ENV !== 'production') {
    const vite = await createViteServer({
      server: { middlewareMode: true },
      appType: 'spa',
    });
    app.use(vite.middlewares);
  } else {
    const distPath = path.join(process.cwd(), 'dist');
    app.use(express.static(distPath));
    app.get('*', (req, res) => {
      res.sendFile(path.join(distPath, 'index.html'));
    });
  }

  app.listen(PORT, '0.0.0.0', () => {
    console.log(`Chingham's DocuVerify QA Server running on port ${PORT}`);
  });
}

startServer();
