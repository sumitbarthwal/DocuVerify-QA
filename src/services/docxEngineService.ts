import JSZip from 'jszip';
import * as docxPreview from 'docx-preview';

export interface DocxGenerateOptions {
  title?: string;
  headerText?: string;
  footerText?: string;
  images?: Array<{ name: string; dataUrl: string }>;
}

/**
 * Escapes XML special characters for OpenXML text elements.
 */
function escapeXml(str: string): string {
  return str.replace(/[<>&'"]/g, (c) => {
    switch (c) {
      case '<': return '&lt;';
      case '>': return '&gt;';
      case '&': return '&amp;';
      case '\'': return '&apos;';
      case '"': return '&quot;';
      default: return c;
    }
  });
}

/**
 * Parses markdown inline formatting (**bold**, *italic*, <u>underline</u>, __underline__, ~~strike~~, <mark>highlight</mark>, `code`, sub, sup)
 * into authentic Microsoft Word OpenXML run (<w:r>) elements.
 */
function parseInlineMarkdownRuns(text: string): string {
  if (!text) return '';

  // Tokenize regex matching all supported inline formatting syntax
  const tokenRegex = /(\*\*\*[\s\S]+?\*\*\*|\*\*[\s\S]+?\*\*|__[\s\S]+?__|<u>[\s\S]+?<\/u>|~~[\s\S]+?~~|<del>[\s\S]+?<\/del>|<mark>[\s\S]+?<\/mark>|==[\s\S]+?==|`[^`]+?`|<code>[\s\S]+?<\/code>|<sub>[\s\S]+?<\/sub>|<sup>[\s\S]+?<\/sup>|\*[^*]+?\*)/g;

  const tokens = text.split(tokenRegex);

  return tokens.map(token => {
    if (!token) return '';

    // 1. Bold & Italic (***text***)
    if (token.startsWith('***') && token.endsWith('***') && token.length >= 6) {
      const inner = token.slice(3, -3);
      return `<w:r><w:rPr><w:b/><w:i/><w:color w:val="1E293B"/></w:rPr><w:t xml:space="preserve">${escapeXml(inner)}</w:t></w:r>`;
    }

    // 2. Bold (**text**)
    if (token.startsWith('**') && token.endsWith('**') && token.length >= 4) {
      const inner = token.slice(2, -2);
      return `<w:r><w:rPr><w:b/><w:color w:val="1E293B"/></w:rPr><w:t xml:space="preserve">${escapeXml(inner)}</w:t></w:r>`;
    }

    // 3. Underline (<u>text</u> or __text__)
    if ((token.startsWith('<u>') && token.endsWith('</u>') && token.length >= 7) ||
        (token.startsWith('__') && token.endsWith('__') && token.length >= 4)) {
      const inner = token.startsWith('<u>') ? token.slice(3, -4) : token.slice(2, -2);
      return `<w:r><w:rPr><w:u w:val="single"/><w:color w:val="1E293B"/></w:rPr><w:t xml:space="preserve">${escapeXml(inner)}</w:t></w:r>`;
    }

    // 4. Strikethrough (~~text~~ or <del>text</del>)
    if ((token.startsWith('~~') && token.endsWith('~~') && token.length >= 4) ||
        (token.startsWith('<del>') && token.endsWith('</del>') && token.length >= 11)) {
      const inner = token.startsWith('~~') ? token.slice(2, -2) : token.slice(5, -6);
      return `<w:r><w:rPr><w:strike/><w:color w:val="64748B"/></w:rPr><w:t xml:space="preserve">${escapeXml(inner)}</w:t></w:r>`;
    }

    // 5. Highlight (<mark>text</mark> or ==text==)
    if ((token.startsWith('<mark>') && token.endsWith('</mark>') && token.length >= 13) ||
        (token.startsWith('==') && token.endsWith('==') && token.length >= 4)) {
      const inner = token.startsWith('<mark>') ? token.slice(6, -7) : token.slice(2, -2);
      return `<w:r><w:rPr><w:highlight w:val="yellow"/><w:color w:val="0F172A"/></w:rPr><w:t xml:space="preserve">${escapeXml(inner)}</w:t></w:r>`;
    }

    // 6. Inline Code (`code` or <code>code</code>)
    if ((token.startsWith('`') && token.endsWith('`') && token.length >= 2) ||
        (token.startsWith('<code>') && token.endsWith('</code>') && token.length >= 13)) {
      const inner = token.startsWith('`') ? token.slice(1, -1) : token.slice(6, -7);
      return `<w:r><w:rPr><w:rFonts w:ascii="Courier New" w:hAnsi="Courier New"/><w:sz w:val="20"/><w:color w:val="0F172A"/></w:rPr><w:t xml:space="preserve">${escapeXml(inner)}</w:t></w:r>`;
    }

    // 7. Subscript (<sub>text</sub>)
    if (token.startsWith('<sub>') && token.endsWith('</sub>') && token.length >= 11) {
      const inner = token.slice(5, -6);
      return `<w:r><w:rPr><w:vertAlign w:val="subscript"/></w:rPr><w:t xml:space="preserve">${escapeXml(inner)}</w:t></w:r>`;
    }

    // 8. Superscript (<sup>text</sup>)
    if (token.startsWith('<sup>') && token.endsWith('</sup>') && token.length >= 11) {
      const inner = token.slice(5, -6);
      return `<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:t xml:space="preserve">${escapeXml(inner)}</w:t></w:r>`;
    }

    // 9. Italic (*text*)
    if (token.startsWith('*') && token.endsWith('*') && token.length >= 2) {
      const inner = token.slice(1, -1);
      return `<w:r><w:rPr><w:i/><w:color w:val="334155"/></w:rPr><w:t xml:space="preserve">${escapeXml(inner)}</w:t></w:r>`;
    }

    // Normal text run
    return `<w:r><w:t xml:space="preserve">${escapeXml(token)}</w:t></w:r>`;
  }).join('');
}

/**
 * Converts a dataUrl or blob url to binary Uint8Array for embedding in docx zip.
 */
async function fetchImageBytes(url: string): Promise<Uint8Array | null> {
  try {
    if (url.startsWith('data:')) {
      const parts = url.split(',');
      const b64 = parts[1];
      const binary = atob(b64);
      const bytes = new Uint8Array(binary.length);
      for (let i = 0; i < binary.length; i++) {
        bytes[i] = binary.charCodeAt(i);
      }
      return bytes;
    }
    const res = await fetch(url);
    const buf = await res.arrayBuffer();
    return new Uint8Array(buf);
  } catch (err) {
    console.warn('Could not fetch image bytes for docx packaging:', err);
    return null;
  }
}

/**
 * Builds an authentic, fully standard Microsoft Word OpenXML (.docx) ZIP package.
 * Produces native headers, footers, styles, tables, and images.
 */
export async function createStandardDocxPackage(
  content: string,
  options: DocxGenerateOptions = {}
): Promise<ArrayBuffer> {
  const zip = new JSZip();

  const title = options.title || 'Document Report';
  const headerText = options.headerText || `${title} | Confidential`;
  const footerText = options.footerText || "Chingham's DocuVerify QA Engine";

  // 1. Content Types
  zip.file('[Content_Types].xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="png" ContentType="image/png"/>
  <Default Extension="jpeg" ContentType="image/jpeg"/>
  <Default Extension="jpg" ContentType="image/jpeg"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
  <Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>
  <Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>
</Types>`);

  // 2. Package Relationships
  zip.file('_rels/.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`);

  // 3. Document Relationships
  zip.file('word/_rels/document.xml.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdHeader1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>
  <Relationship Id="rIdFooter1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>
  <Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>`);

  // 4. Styles Definition
  zip.file('word/styles.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:docDefaults>
    <w:rPrDefault>
      <w:rPr>
        <w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri"/>
        <w:sz w:val="22"/>
        <w:color w:val="1F2937"/>
        <w:lang w:val="en-US"/>
      </w:rPr>
    </w:rPrDefault>
    <w:pPrDefault>
      <w:pPr>
        <w:spacing w:line="276" w:lineRule="auto" w:after="160"/>
      </w:pPr>
    </w:pPrDefault>
  </w:docDefaults>

  <w:style w:type="paragraph" w:styleId="Normal" w:default="1">
    <w:name w:val="Normal"/>
  </w:style>

  <w:style w:type="paragraph" w:styleId="Heading1">
    <w:name w:val="heading 1"/>
    <w:pPr>
      <w:spacing w:before="360" w:after="140"/>
    </w:pPr>
    <w:rPr>
      <w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/>
      <w:b/>
      <w:sz w:val="34"/>
      <w:color w:val="1E3A8A"/>
    </w:rPr>
  </w:style>

  <w:style w:type="paragraph" w:styleId="Heading2">
    <w:name w:val="heading 2"/>
    <w:pPr>
      <w:spacing w:before="260" w:after="100"/>
    </w:pPr>
    <w:rPr>
      <w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/>
      <w:b/>
      <w:sz w:val="26"/>
      <w:color w:val="2563EB"/>
    </w:rPr>
  </w:style>

  <w:style w:type="paragraph" w:styleId="Heading3">
    <w:name w:val="heading 3"/>
    <w:pPr>
      <w:spacing w:before="180" w:after="80"/>
    </w:pPr>
    <w:rPr>
      <w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/>
      <w:b/>
      <w:sz w:val="22"/>
      <w:color w:val="334155"/>
    </w:rPr>
  </w:style>

  <w:style w:type="paragraph" w:styleId="Header">
    <w:name w:val="header"/>
    <w:rPr>
      <w:sz w:val="18"/>
      <w:color w:val="64748B"/>
    </w:rPr>
  </w:style>

  <w:style w:type="paragraph" w:styleId="Footer">
    <w:name w:val="footer"/>
    <w:rPr>
      <w:sz w:val="18"/>
      <w:color w:val="64748B"/>
    </w:rPr>
  </w:style>
</w:styles>`);

  // 5. Running Header
  zip.file('word/header1.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:tbl>
    <w:tblPr>
      <w:tblW w:w="5000" w:type="pct"/>
      <w:tblBorders>
        <w:bottom w:val="single" w:sz="6" w:space="0" w:color="CBD5E1"/>
      </w:tblBorders>
    </w:tblPr>
    <w:tr>
      <w:tc>
        <w:tcPr><w:tcW w:w="3500" w:type="pct"/></w:tcPr>
        <w:p>
          <w:pPr><w:pStyle w:val="Header"/><w:spacing w:after="60"/></w:pPr>
          <w:r>
            <w:rPr><w:b/><w:sz w:val="18"/><w:color w:val="1E293B"/></w:rPr>
            <w:t>${escapeXml(headerText)}</w:t>
          </w:r>
        </w:p>
      </w:tc>
      <w:tc>
        <w:tcPr><w:tcW w:w="1500" w:type="pct"/></w:tcPr>
        <w:p>
          <w:pPr><w:pStyle w:val="Header"/><w:jc w:val="right"/><w:spacing w:after="60"/></w:pPr>
          <w:r>
            <w:rPr><w:sz w:val="18"/><w:color w:val="64748B"/></w:rPr>
            <w:t>DocuVerify QA Verified</w:t>
          </w:r>
        </w:p>
      </w:tc>
    </w:tr>
  </w:tbl>
</w:hdr>`);

  // 6. Running Footer with page numbering
  zip.file('word/footer1.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:tbl>
    <w:tblPr>
      <w:tblW w:w="5000" w:type="pct"/>
      <w:tblBorders>
        <w:top w:val="single" w:sz="6" w:space="0" w:color="CBD5E1"/>
      </w:tblBorders>
    </w:tblPr>
    <w:tr>
      <w:tc>
        <w:tcPr><w:tcW w:w="3500" w:type="pct"/></w:tcPr>
        <w:p>
          <w:pPr><w:pStyle w:val="Footer"/><w:spacing w:before="60"/></w:pPr>
          <w:r>
            <w:rPr><w:sz w:val="18"/><w:color w:val="64748B"/></w:rPr>
            <w:t>${escapeXml(footerText)}</w:t>
          </w:r>
        </w:p>
      </w:tc>
      <w:tc>
        <w:tcPr><w:tcW w:w="1500" w:type="pct"/></w:tcPr>
        <w:p>
          <w:pPr><w:pStyle w:val="Footer"/><w:jc w:val="right"/><w:spacing w:before="60"/></w:pPr>
          <w:r><w:rPr><w:sz w:val="18"/><w:color w:val="64748B"/></w:rPr><w:t>Page </w:t></w:r>
          <w:fldSimple w:instr="PAGE"/>
          <w:r><w:rPr><w:sz w:val="18"/><w:color w:val="64748B"/></w:rPr><w:t> of </w:t></w:r>
          <w:fldSimple w:instr="NUMPAGES"/>
        </w:p>
      </w:tc>
    </w:tr>
  </w:tbl>
</w:ftr>`);

  // 7. Parse body content lines to OpenXML elements
  const lines = content.split('\n');
  const bodyXml: string[] = [];

  let i = 0;
  while (i < lines.length) {
    const rawLine = lines[i];
    const line = rawLine.trim();

    // 1. Page Break Divider (--- or *** or <!-- Page Break -->)
    if (line === '---' || line === '***' || line === '___' || line.includes('<!-- Page Break -->') || line.toLowerCase().includes('page-break')) {
      bodyXml.push('<w:p><w:r><w:br w:type="page"/></w:r></w:p>');
      i++;
      continue;
    }

    // 2. Table parsing
    if (line.includes('|') && i + 1 < lines.length && /^\s*\|?\s*[-:]+[-| :]*\|?\s*$/.test(lines[i + 1])) {
      const headerCells = line.replace(/^\|/, '').replace(/\|$/, '').split('|').map(c => c.trim());
      bodyXml.push('<w:tbl>');
      bodyXml.push(`
        <w:tblPr>
          <w:tblW w:w="5000" w:type="pct"/>
          <w:tblBorders>
            <w:top w:val="single" w:sz="6" w:space="0" w:color="CBD5E1"/>
            <w:left w:val="single" w:sz="6" w:space="0" w:color="CBD5E1"/>
            <w:bottom w:val="single" w:sz="8" w:space="0" w:color="185ABD"/>
            <w:right w:val="single" w:sz="6" w:space="0" w:color="CBD5E1"/>
            <w:insideH w:val="single" w:sz="4" w:space="0" w:color="E2E8F0"/>
            <w:insideV w:val="single" w:sz="4" w:space="0" w:color="E2E8F0"/>
          </w:tblBorders>
        </w:tblPr>
      `);

      // Header row
      bodyXml.push('<w:tr>');
      headerCells.forEach(cell => {
        bodyXml.push(`
          <w:tc>
            <w:tcPr>
              <w:shd w:val="clear" w:color="auto" w:fill="F1F5F9"/>
              <w:tcMar><w:top w:w="120" w:type="dxa"/><w:bottom w:w="120" w:type="dxa"/><w:left w:w="160" w:type="dxa"/><w:right w:w="160" w:type="dxa"/></w:tcMar>
            </w:tcPr>
            <w:p>
              <w:pPr><w:spacing w:after="0"/></w:pPr>
              <w:r><w:rPr><w:b/><w:sz w:val="20"/><w:color w:val="0F172A"/></w:rPr><w:t>${escapeXml(cell)}</w:t></w:r>
            </w:p>
          </w:tc>
        `);
      });
      bodyXml.push('</w:tr>');

      i += 2;
      while (i < lines.length && lines[i].includes('|') && lines[i].trim().length > 0) {
        const rowCells = lines[i].trim().replace(/^\|/, '').replace(/\|$/, '').split('|').map(c => c.trim());
        bodyXml.push('<w:tr>');
        rowCells.forEach(cell => {
          const isNum = /^[$€£¥₹]?\s*-?\d+(?:,\d{3})*(?:\.\d+)?%?$/.test(cell);
          bodyXml.push(`
            <w:tc>
              <w:tcPr>
                <w:tcMar><w:top w:w="100" w:type="dxa"/><w:bottom w:w="100" w:type="dxa"/><w:left w:w="160" w:type="dxa"/><w:right w:w="160" w:type="dxa"/></w:tcMar>
              </w:tcPr>
              <w:p>
                <w:pPr><w:jc w:val="${isNum ? 'right' : 'left'}"/><w:spacing w:after="0"/></w:pPr>
                ${parseInlineMarkdownRuns(cell)}
              </w:p>
            </w:tc>
          `);
        });
        bodyXml.push('</w:tr>');
        i++;
      }
      bodyXml.push('</w:tbl>');
      continue;
    }

    // 3. Blockquote
    if (line.startsWith('> ')) {
      bodyXml.push(`
        <w:p>
          <w:pPr>
            <w:pBdr><w:left w:val="single" w:sz="18" w:space="8" w:color="185ABD"/></w:pPr>
            <w:ind w:left="360"/>
            <w:spacing w:before="120" w:after="120"/>
          </w:pPr>
          ${parseInlineMarkdownRuns(line.slice(2))}
        </w:p>
      `);
      i++;
      continue;
    }

    // 4. Headings
    if (line.startsWith('# ')) {
      bodyXml.push(`
        <w:p>
          <w:pPr><w:pStyle w:val="Heading1"/></w:pPr>
          <w:r><w:t>${escapeXml(line.slice(2))}</w:t></w:r>
        </w:p>
      `);
    } else if (line.startsWith('## ')) {
      bodyXml.push(`
        <w:p>
          <w:pPr><w:pStyle w:val="Heading2"/></w:pPr>
          <w:r><w:t>${escapeXml(line.slice(3))}</w:t></w:r>
        </w:p>
      `);
    } else if (line.startsWith('### ')) {
      bodyXml.push(`
        <w:p>
          <w:pPr><w:pStyle w:val="Heading3"/></w:pPr>
          <w:r><w:t>${escapeXml(line.slice(4))}</w:t></w:r>
        </w:p>
      `);
    } else if (line.startsWith('- ') || line.startsWith('* ')) {
      bodyXml.push(`
        <w:p>
          <w:pPr>
            <w:ind w:left="400" w:hanging="200"/>
            <w:spacing w:after="80"/>
          </w:pPr>
          <w:r><w:rPr><w:b/><w:color w:val="185ABD"/></w:rPr><w:t>• </w:t></w:r>
          ${parseInlineMarkdownRuns(line.slice(2))}
        </w:p>
      `);
    } else if (line.length === 0) {
      bodyXml.push('<w:p><w:pPr><w:spacing w:after="80"/></w:pPr></w:p>');
    } else {
      // Normal paragraph with inline formatting
      bodyXml.push(`
        <w:p>
          <w:pPr><w:spacing w:line="276" w:lineRule="auto" w:after="140"/></w:pPr>
          ${parseInlineMarkdownRuns(line)}
        </w:p>
      `);
    }
    i++;
  }

  // 8. Section Properties with Header/Footer links, Page Size, and Margins
  bodyXml.push(`
    <w:sectPr>
      <w:headerReference w:type="default" r:id="rIdHeader1"/>
      <w:footerReference w:type="default" r:id="rIdFooter1"/>
      <w:pgSz w:w="12240" w:h="15840"/>
      <w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720"/>
    </w:sectPr>
  `);

  zip.file('word/document.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <w:body>
    ${bodyXml.join('\n')}
  </w:body>
</w:document>`);

  return await zip.generateAsync({
    type: 'arraybuffer',
    compression: 'DEFLATE',
    compressionOptions: { level: 6 }
  });
}

function unescapeXml(str: string): string {
  return str
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&amp;/g, '&');
}

function normalizeDocxComparable(str: string): string {
  return str
    .replace(/\u00A0/g, ' ')
    .replace(/[\u2018\u2019]/g, "'")
    .replace(/[\u201C\u201D]/g, '"');
}

function patchParagraphSplitRuns(
  xmlContent: string,
  oldText: string,
  newText: string
): { xml: string; changed: boolean } {
  let changed = false;
  const normalizedOld = normalizeDocxComparable(oldText);

  const updatedXml = xmlContent.replace(/<w:p(?:\s+[^>]*)?>[\s\S]*?<\/w:p>/g, (paraXml) => {
    const tNodes: Array<{
      fullStart: number;
      fullEnd: number;
      plainStart: number;
      plainEnd: number;
      decoded: string;
    }> = [];

    const tRegex = /<w:t(?:\s+[^>]*)?>([\s\S]*?)<\/w:t>/g;
    let tMatch: RegExpExecArray | null;
    let joined = '';
    while ((tMatch = tRegex.exec(paraXml)) !== null) {
      const decoded = unescapeXml(tMatch[1]);
      tNodes.push({
        fullStart: tMatch.index,
        fullEnd: tMatch.index + tMatch[0].length,
        plainStart: joined.length,
        plainEnd: joined.length + decoded.length,
        decoded,
      });
      joined += decoded;
    }

    if (tNodes.length === 0) {
      return paraXml;
    }

    // Try exact match first, then 1:1 normalized match, then collapsed-whitespace mapped match
    let searchHaystack = joined;
    let searchNeedle = oldText;
    const rawOccurrences: Array<{ start: number; end: number }> = [];

    if (searchHaystack.includes(searchNeedle)) {
      let searchPos = 0;
      while (searchPos <= searchHaystack.length - searchNeedle.length) {
        const found = searchHaystack.indexOf(searchNeedle, searchPos);
        if (found === -1) break;
        rawOccurrences.push({ start: found, end: found + searchNeedle.length });
        searchPos = found + searchNeedle.length;
      }
    } else {
      const normJoined = normalizeDocxComparable(joined);
      if (normJoined.length === joined.length && normJoined.includes(normalizedOld)) {
        let searchPos = 0;
        while (searchPos <= normJoined.length - normalizedOld.length) {
          const found = normJoined.indexOf(normalizedOld, searchPos);
          if (found === -1) break;
          rawOccurrences.push({ start: found, end: found + normalizedOld.length });
          searchPos = found + normalizedOld.length;
        }
      } else {
        // Build whitespace-collapsed string with exact index map back to joined string
        const compactNeedle = normalizedOld.replace(/\s+/g, ' ').trim();
        if (compactNeedle.length >= 2) {
          let compactStr = '';
          const origIndices: number[] = [];
          let prevSpace = false;
          for (let ci = 0; ci < normJoined.length; ci++) {
            const ch = normJoined[ci];
            if (/\s/.test(ch)) {
              if (!prevSpace && compactStr.length > 0) {
                compactStr += ' ';
                origIndices.push(ci);
                prevSpace = true;
              }
            } else {
              compactStr += ch;
              origIndices.push(ci);
              prevSpace = false;
            }
          }
          let searchPos = 0;
          while (searchPos <= compactStr.length - compactNeedle.length) {
            const found = compactStr.indexOf(compactNeedle, searchPos);
            if (found === -1) break;
            const origStart = origIndices[found];
            const origEnd = origIndices[found + compactNeedle.length - 1] + 1;
            rawOccurrences.push({ start: origStart, end: origEnd });
            searchPos = found + compactNeedle.length;
          }
        }
      }
    }

    if (rawOccurrences.length === 0) return paraXml;

    // Clone mutable decoded fragments per <w:t> node (preserves enclosing <w:r><w:rPr>...</w:rPr>)
    const nodeTexts = tNodes.map((n) => n.decoded);

    for (let k = rawOccurrences.length - 1; k >= 0; k--) {
      const matchStart = rawOccurrences[k].start;
      const matchEnd = rawOccurrences[k].end;

      let firstIdx = -1;
      for (let i = 0; i < tNodes.length; i++) {
        const n = tNodes[i];
        if (n.plainEnd <= matchStart || n.plainStart >= matchEnd) continue;

        if (firstIdx === -1) {
          firstIdx = i;
          const prefix = nodeTexts[i].slice(0, Math.max(0, matchStart - n.plainStart));
          const suffix =
            n.plainEnd > matchEnd
              ? nodeTexts[i].slice(matchEnd - n.plainStart)
              : '';
          nodeTexts[i] = `${prefix}${newText}${suffix}`;
        } else {
          const keepFrom = Math.max(0, matchEnd - n.plainStart);
          nodeTexts[i] = keepFrom < nodeTexts[i].length ? nodeTexts[i].slice(keepFrom) : '';
        }
      }
    }

    // Rebuild paragraph XML from right to left using updated <w:t> contents while retaining <w:rPr>
    let rebuiltPara = paraXml;
    for (let i = tNodes.length - 1; i >= 0; i--) {
      if (nodeTexts[i] === tNodes[i].decoded) continue;
      const replacementTag = `<w:t xml:space="preserve">${escapeXml(nodeTexts[i])}</w:t>`;
      rebuiltPara =
        rebuiltPara.slice(0, tNodes[i].fullStart) +
        replacementTag +
        rebuiltPara.slice(tNodes[i].fullEnd);
      changed = true;
    }

    return rebuiltPara;
  });

  return { xml: updatedXml, changed };
}

/**
 * Patches text inside an existing DOCX arrayBuffer across document.xml, headers,
 * footers, and footnotes while retaining 100% of styles, formatting, embedded media,
 * tables, and margins. Never modifies XML tag names or attributes.
 */
export async function patchDocxArrayBuffer(
  buffer: ArrayBuffer,
  replacements: Array<{ oldText: string; newText: string }>
): Promise<ArrayBuffer> {
  try {
    const zip = await JSZip.loadAsync(buffer);

    // Target all text-bearing XML files in the Word package
    const xmlTargetFiles = Object.keys(zip.files).filter(k => 
      /^word\/(document|header\d*|footer\d*|footnotes|endnotes)\.xml$/i.test(k)
    );

    if (xmlTargetFiles.length === 0) {
      return buffer;
    }

    let anyModified = false;

    for (const filename of xmlTargetFiles) {
      const file = zip.file(filename);
      if (!file) continue;

      let xmlContent = await file.async('text');
      let fileModified = false;
      let opCount = 0;

      for (const { oldText, newText } of replacements) {
        if (!oldText || oldText === newText) continue;

        opCount++;
        if (opCount % 25 === 0) {
          await new Promise((resolve) => setTimeout(resolve, 0));
        }

        // 1. Safe paragraph-level <w:t> run matching (preserves all <w:rPr> and <w:pPr> tags & XML attributes)
        const splitRunResult = patchParagraphSplitRuns(xmlContent, oldText, newText);
        if (splitRunResult.changed) {
          xmlContent = splitRunResult.xml;
          fileModified = true;
          continue;
        }

        // 2. Fallback: Whitespace-flexible match strictly inside single <w:t>...</w:t> body text
        try {
          const escapedOld = escapeXml(oldText);
          const escapedNew = escapeXml(newText);
          const escapedRegexStr = escapedOld
            .replace(/[.*+?^${}()|[\]\\]/g, '\\$&')
            .replace(/\s+/g, '\\s+');
          const regex = new RegExp(`(<w:t(?:\\s+[^>]*)?>[^<]*?)${escapedRegexStr}([^<]*?<\\/w:t>)`, 'g');
          if (regex.test(xmlContent)) {
            xmlContent = xmlContent.replace(regex, `$1${escapedNew}$2`);
            fileModified = true;
          }
        } catch {
          // Ignore regex syntax errors
        }
      }

      if (fileModified) {
        zip.file(filename, xmlContent);
        anyModified = true;
      }
    }

    if (!anyModified) {
      return buffer;
    }

    return await zip.generateAsync({
      type: 'arraybuffer',
      compression: 'DEFLATE',
      compressionOptions: { level: 5 }
    });
  } catch (err) {
    console.warn('Docx patching encountered issue, returning original:', err);
    return buffer;
  }
}

/**
 * Syncs direct paragraph-level edits from the interactive Word editor back into the DOCX ZIP
 * while keeping original fonts, colors, tables, styles, margins, and media untouched.
 */
export async function syncParagraphEditsInDocx(
  buffer: ArrayBuffer,
  edits: Array<{ oldText: string; newText: string }>
): Promise<ArrayBuffer> {
  const validEdits = edits.filter(e => e.oldText && e.oldText !== e.newText);
  if (validEdits.length === 0) return buffer;
  return patchDocxArrayBuffer(buffer, validEdits);
}

/**
 * Updates running header and footer text directly inside existing DOCX OpenXML package files,
 * preserving all formatting, styles, page numbers, and embedded images.
 */
export async function updateDocxHeaderFooter(
  buffer: ArrayBuffer,
  newHeader?: string,
  newFooter?: string
): Promise<ArrayBuffer> {
  try {
    const zip = await JSZip.loadAsync(buffer);
    let modified = false;

    // 1. Update headers
    if (newHeader !== undefined) {
      const headerFiles = Object.keys(zip.files).filter(k => /^word\/header\d*\.xml$/i.test(k));
      if (headerFiles.length > 0) {
        for (const hf of headerFiles) {
          let xml = await zip.file(hf)!.async('text');
          // Replace text inside the first <w:t> or all <w:t> elements
          if (/<w:t(?:\s+[^>]*)?>[\s\S]*?<\/w:t>/i.test(xml)) {
            // Replace first text run with new header and empty out subsequent ones in same paragraph
            let replacedFirst = false;
            xml = xml.replace(/<w:t(?:\s+[^>]*)?>([\s\S]*?)<\/w:t>/gi, () => {
              if (!replacedFirst) {
                replacedFirst = true;
                return `<w:t xml:space="preserve">${escapeXml(newHeader)}</w:t>`;
              }
              return `<w:t></w:t>`;
            });
            zip.file(hf, xml);
            modified = true;
          }
        }
      } else {
        // Create header1.xml
        zip.file('word/header1.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:p>
    <w:pPr><w:jc w:val="both"/><w:pBdr><w:bottom w:val="single" w:sz="6" w:space="4" w:color="CBD5E1"/></w:pBdr></w:pPr>
    <w:r><w:rPr><w:sz w:val="18"/><w:color w:val="64748B"/></w:rPr><w:t xml:space="preserve">${escapeXml(newHeader)}</w:t></w:r>
  </w:p>
</w:hdr>`);
        modified = true;
      }
    }

    // 2. Update footers
    if (newFooter !== undefined) {
      const footerFiles = Object.keys(zip.files).filter(k => /^word\/footer\d*\.xml$/i.test(k));
      if (footerFiles.length > 0) {
        for (const ff of footerFiles) {
          let xml = await zip.file(ff)!.async('text');
          if (/<w:t(?:\s+[^>]*)?>[\s\S]*?<\/w:t>/i.test(xml)) {
            let replacedFirst = false;
            xml = xml.replace(/<w:t(?:\s+[^>]*)?>([\s\S]*?)<\/w:t>/gi, () => {
              if (!replacedFirst) {
                replacedFirst = true;
                return `<w:t xml:space="preserve">${escapeXml(newFooter)}</w:t>`;
              }
              return `<w:t></w:t>`;
            });
            zip.file(ff, xml);
            modified = true;
          }
        }
      } else {
        // Create footer1.xml
        zip.file('word/footer1.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:p>
    <w:pPr><w:jc w:val="both"/><w:pBdr><w:top w:val="single" w:sz="6" w:space="4" w:color="CBD5E1"/></w:pBdr></w:pPr>
    <w:r><w:rPr><w:sz w:val="18"/><w:color w:val="64748B"/></w:rPr><w:t xml:space="preserve">${escapeXml(newFooter)}</w:t></w:r>
  </w:p>
</w:ftr>`);
        modified = true;
      }
    }

    if (!modified) return buffer;

    return await zip.generateAsync({
      type: 'arraybuffer',
      compression: 'DEFLATE',
      compressionOptions: { level: 5 }
    });
  } catch (err) {
    console.warn('Docx header/footer update encountered issue:', err);
    return buffer;
  }
}

/**
 * Renders DOCX arrayBuffer into a DOM container with authentic Microsoft Word pages,
 * complete with original fonts, page widths/orientations, headers, footers, tables, images, and page breaks.
 */
export async function renderDocxInContainer(
  buffer: ArrayBuffer,
  bodyContainer: HTMLElement,
  styleContainer?: HTMLElement
): Promise<any> {
  return await docxPreview.renderAsync(buffer, bodyContainer, styleContainer, {
    className: 'docx',
    inWrapper: true,
    hideWrapperOnPrint: false,
    ignoreWidth: false,
    ignoreHeight: false,
    ignoreFonts: false,
    breakPages: true,
    experimental: true,
    trimXmlDeclaration: true,
    renderHeaders: true,
    renderFooters: true,
    renderFootnotes: true,
    renderEndnotes: true,
    renderChanges: false,
    renderComments: false,
    useBase64URL: true,
  });
}

const MIME_BY_EXT_MAP: Record<string, string> = {
  jpg: 'image/jpeg',
  jpeg: 'image/jpeg',
  png: 'image/png',
  gif: 'image/gif',
  webp: 'image/webp',
  bmp: 'image/bmp',
  svg: 'image/svg+xml',
  tif: 'image/tiff',
  tiff: 'image/tiff',
  avif: 'image/avif',
};

function getMimeFromExt(mediaPath: string): string {
  const ext = mediaPath.split('.').pop()?.toLowerCase() || 'png';
  return MIME_BY_EXT_MAP[ext] || 'image/png';
}

/**
 * Inspects rendered <img> and SVG <image> elements inside section.docx and repairs any missing,
 * broken, relative-path, or VML <v:imagedata> image references directly from the DOCX ZIP archive.
 */
export async function repairDocxRenderedImages(
  root: HTMLElement,
  buffer: ArrayBuffer
): Promise<number> {
  try {
    const zip = await JSZip.loadAsync(buffer);
    const mediaPaths = Object.keys(zip.files)
      .filter((k) => /^word\/media\//i.test(k) && !zip.files[k].dir)
      .sort();

    if (mediaPaths.length === 0) return 0;

    // Map relationship IDs from document.xml.rels + headers/footers
    const relTargetByRid = new Map<string, string>();
    const relFiles = Object.keys(zip.files).filter((k) =>
      /^word\/_rels\/(document|header\d*|footer\d*)\.xml\.rels$/i.test(k)
    );
    for (const rf of relFiles) {
      const relsXml = await zip.file(rf)!.async('text');
      const relRegex = /<Relationship\b[^>]*>/gi;
      let rm: RegExpExecArray | null;
      while ((rm = relRegex.exec(relsXml)) !== null) {
        const tag = rm[0];
        const idM = tag.match(/\bId="([^"]+)"/i);
        const targetM = tag.match(/\bTarget="([^"]+)"/i);
        if (idM && targetM) {
          let target = targetM[1].replace(/\\/g, '/').replace(/^\.\.\//, '').replace(/^\.?\//, '');
          if (!target.toLowerCase().startsWith('word/')) {
            target = `word/${target}`;
          }
          relTargetByRid.set(idM[1], target);
        }
      }
    }

    // Collect ordered image paths referenced in document.xml (<a:blip> and VML <v:imagedata>)
    const orderedMediaPaths: string[] = [];
    const docXml = await zip.file('word/document.xml')?.async('text');
    if (docXml) {
      const imgRefRegex = /(?:<a:blip\b[^>]*r:embed="([^"]+)"|<v:imagedata\b[^>]*(?:r:id|o:relid)="([^"]+)")/gi;
      let m: RegExpExecArray | null;
      while ((m = imgRefRegex.exec(docXml)) !== null) {
        const rid = m[1] || m[2];
        const target = relTargetByRid.get(rid);
        if (target && zip.file(target)) {
          orderedMediaPaths.push(target);
        }
      }
    }

    // Lazy cache of base64 data URLs by ZIP path
    const dataUrlCache = new Map<string, string>();
    const loadDataUrl = async (mediaPath: string): Promise<string | null> => {
      if (dataUrlCache.has(mediaPath)) return dataUrlCache.get(mediaPath)!;
      const entry = zip.file(mediaPath);
      if (!entry) return null;
      const ext = mediaPath.split('.').pop()?.toLowerCase() || '';
      if (ext === 'emf' || ext === 'wmf') {
        // Native vector EMF/WMF are not decodable by browser <img> tags directly
        return null;
      }
      const b64 = await entry.async('base64');
      const url = `data:${getMimeFromExt(mediaPath)};base64,${b64}`;
      dataUrlCache.set(mediaPath, url);
      return url;
    };

    const imgs = Array.from(root.querySelectorAll<HTMLImageElement>('section.docx img'));
    let repairedCount = 0;

    for (let idx = 0; idx < imgs.length; idx++) {
      const img = imgs[idx];
      const currentSrc = img.getAttribute('src') || '';

      // Ensure crisp inline display without unintended block snapping or distortion
      if (!img.style.objectFit) {
        img.style.objectFit = 'contain';
      }

      const candidatePath =
        mediaPaths.find((mp) => currentSrc && currentSrc.includes(mp.split('/').pop() || '')) ||
        orderedMediaPaths[idx] ||
        mediaPaths[idx];

      // Attach resilient error handler so any transient load error immediately heals from DOCX media
      if (!img.dataset.docxErrorBound && candidatePath) {
        img.dataset.docxErrorBound = 'true';
        img.addEventListener('error', () => {
          void (async () => {
            if (img.dataset.docxRetried) return;
            img.dataset.docxRetried = 'true';
            const recoveredUrl = await loadDataUrl(candidatePath);
            if (recoveredUrl) {
              img.src = recoveredUrl;
              img.classList.remove('docx-image-broken-fallback');
            } else {
              img.classList.add('docx-image-broken-fallback');
            }
          })();
        });
      }

      const needsRepair =
        !currentSrc ||
        currentSrc.startsWith('word/') ||
        currentSrc.startsWith('../') ||
        (img.complete && img.naturalWidth === 0);

      if (needsRepair && candidatePath) {
        const recoveredUrl = await loadDataUrl(candidatePath);
        if (recoveredUrl) {
          img.src = recoveredUrl;
          repairedCount++;
        }
      }
    }

    return repairedCount;
  } catch (err) {
    console.warn('Image repair notice:', err);
    return 0;
  }
}

/**
 * Initiates native browser download of a genuine .docx file.
 */
export function downloadDocxFile(buffer: ArrayBuffer, filename: string) {
  const cleanName = filename.endsWith('.docx') ? filename : `${filename.replace(/\.[^/.]+$/, '')}.docx`;
  const blob = new Blob([buffer], {
    type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = cleanName;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
}

/**
 * Decodes a data: URL or blob: URL into raw bytes and MIME type.
 */
async function imageSrcToBytes(src: string): Promise<{ bytes: Uint8Array; mime: string } | null> {
  try {
    if (src.startsWith('data:')) {
      const commaIdx = src.indexOf(',');
      if (commaIdx === -1) return null;
      const meta = src.slice(5, commaIdx);
      const mime = meta.split(';')[0] || 'image/png';
      const b64 = src.slice(commaIdx + 1);
      const binary = atob(b64);
      const bytes = new Uint8Array(binary.length);
      for (let i = 0; i < binary.length; i++) {
        bytes[i] = binary.charCodeAt(i);
      }
      return { bytes, mime };
    }
    const res = await fetch(src);
    if (!res.ok) return null;
    const blob = await res.blob();
    const buf = await blob.arrayBuffer();
    return { bytes: new Uint8Array(buf), mime: blob.type || 'image/png' };
  } catch {
    return null;
  }
}

function bytesEqualExact(a: Uint8Array, b: Uint8Array): boolean {
  if (a.length !== b.length) return false;
  if (a.length === 0) return true;
  // Fast edge + stride check before full scan
  const step = Math.max(1, Math.floor(a.length / 64));
  for (let i = 0; i < a.length; i += step) {
    if (a[i] !== b[i]) return false;
  }
  for (let i = 0; i < a.length; i++) {
    if (a[i] !== b[i]) return false;
  }
  return true;
}

export function getMimeFromMediaPath(mediaPath: string): 'image/jpeg' | 'image/png' {
  const lower = mediaPath.toLowerCase();
  if (lower.endsWith('.jpg') || lower.endsWith('.jpeg')) return 'image/jpeg';
  return 'image/png';
}

/**
 * Matches a rendered <img> src (blob: or data:) back to the exact `word/media/*` entry
 * inside a DOCX ZIP archive.
 */
export async function findDocxMediaByImageSrc(
  buffer: ArrayBuffer,
  imgSrc: string,
  fallbackIndex?: number
): Promise<{ mediaPath: string; mimeType: 'image/jpeg' | 'image/png' } | null> {
  try {
    const zip = await JSZip.loadAsync(buffer);
    const mediaPaths = Object.keys(zip.files)
      .filter((k) => /^word\/media\//i.test(k) && !zip.files[k].dir)
      .sort();

    if (mediaPaths.length === 0) return null;

    const decoded = await imageSrcToBytes(imgSrc);
    if (decoded) {
      for (const mp of mediaPaths) {
        const entryBytes = await zip.file(mp)!.async('uint8array');
        if (bytesEqualExact(decoded.bytes, entryBytes)) {
          return { mediaPath: mp, mimeType: getMimeFromMediaPath(mp) };
        }
      }
    }

    // Ordered relationship fallback via document.xml <a:blip r:embed="...">
    if (fallbackIndex !== undefined && fallbackIndex >= 0) {
      const docXmlFile = zip.file('word/document.xml');
      const relsFile = zip.file('word/_rels/document.xml.rels');
      if (docXmlFile && relsFile) {
        const docXml = await docXmlFile.async('text');
        const relsXml = await relsFile.async('text');
        const relMap = new Map<string, string>();
        const relRegex = /<Relationship\b[^>]*>/gi;
        let rm: RegExpExecArray | null;
        while ((rm = relRegex.exec(relsXml)) !== null) {
          const tag = rm[0];
          const idM = tag.match(/\bId="([^"]+)"/i);
          const targetM = tag.match(/\bTarget="([^"]+)"/i);
          if (idM && targetM) {
            const normalizedTarget = targetM[1].startsWith('word/')
              ? targetM[1]
              : `word/${targetM[1].replace(/^\.?\//, '')}`;
            relMap.set(idM[1], normalizedTarget);
          }
        }
        const blipIds: string[] = [];
        const blipRegex = /(?:<a:blip\b[^>]*r:embed="([^"]+)"|<v:imagedata\b[^>]*(?:r:id|o:relid)="([^"]+)")/gi;
        let bm: RegExpExecArray | null;
        while ((bm = blipRegex.exec(docXml)) !== null) {
          blipIds.push(bm[1] || bm[2]);
        }
        if (fallbackIndex < blipIds.length) {
          const targetPath = relMap.get(blipIds[fallbackIndex]);
          if (targetPath && zip.file(targetPath)) {
            return { mediaPath: targetPath, mimeType: getMimeFromMediaPath(targetPath) };
          }
        }
      }

      if (fallbackIndex < mediaPaths.length) {
        const mp = mediaPaths[fallbackIndex];
        return { mediaPath: mp, mimeType: getMimeFromMediaPath(mp) };
      }
    }

    return null;
  } catch (err) {
    console.warn('Could not match DOCX media entry:', err);
    return null;
  }
}

/**
 * Updates OpenXML DrawingML (<wp:extent>, <a:ext>) and VML (<v:shape style=...>) dimensions + alt text
 * for a given mediaPath inside a DOCX ZIP.
 */
async function updateOpenXmlImageMetadataInZip(
  zip: JSZip,
  mediaPath: string,
  options: {
    targetWidthPx?: number;
    targetHeightPx?: number;
    preserveExistingWidth?: boolean;
    newAltText?: string;
  }
): Promise<void> {
  const relTargetShort = mediaPath.replace(/^word\//i, '');
  const relFiles = Object.keys(zip.files).filter((k) =>
    /^word\/_rels\/(document|header\d*|footer\d*)\.xml\.rels$/i.test(k)
  );

  const hasValidDims =
    options.targetWidthPx !== undefined &&
    options.targetHeightPx !== undefined &&
    options.targetWidthPx > 0 &&
    options.targetHeightPx > 0;

  for (const rf of relFiles) {
    const relsXml = await zip.file(rf)!.async('text');
    const matchedRids: string[] = [];
    const relRegex = /<Relationship\b[^>]*>/gi;
    let rm: RegExpExecArray | null;
    while ((rm = relRegex.exec(relsXml)) !== null) {
      const tag = rm[0];
      const idM = tag.match(/\bId="([^"]+)"/i);
      const targetM = tag.match(/\bTarget="([^"]+)"/i);
      if (idM && targetM) {
        const cleanTarget = targetM[1].replace(/^\.\.\//, '').replace(/^\.?\//, '').replace(/^word\//i, '');
        if (cleanTarget.toLowerCase() === relTargetShort.toLowerCase()) {
          matchedRids.push(idM[1]);
        }
      }
    }

    if (matchedRids.length === 0) continue;

    const xmlPath = rf.replace('word/_rels/', 'word/').replace(/\.rels$/i, '');
    const xmlFile = zip.file(xmlPath);
    if (!xmlFile) continue;

    let xmlContent = await xmlFile.async('text');
    let xmlChanged = false;

    const ridMatchCheck = (snippet: string) =>
      matchedRids.some((rid) =>
        new RegExp(`(?:r:embed|r:id|o:relid)="${rid.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}"`, 'i').test(snippet)
      );

    // 1. Update DrawingML <w:drawing>...</w:drawing>
    xmlContent = xmlContent.replace(/<w:drawing>[\s\S]*?<\/w:drawing>/gi, (drawingXml) => {
      if (!ridMatchCheck(drawingXml)) return drawingXml;
      let updatedDrawing = drawingXml;

      if (hasValidDims) {
        const targetW = options.targetWidthPx!;
        const targetH = options.targetHeightPx!;
        const ratio = targetH / targetW;
        const extMatch = updatedDrawing.match(/<wp:extent\b[^>]*cx="(\d+)"[^>]*cy="(\d+)"[^>]*\/?>/i);

        let nextCx = Math.max(9525 * 16, Math.round(targetW * 9525));
        let nextCy = Math.max(9525 * 16, Math.round(targetH * 9525));

        if (options.preserveExistingWidth && extMatch) {
          const origCx = parseInt(extMatch[1], 10);
          if (origCx > 0) {
            nextCx = origCx;
            nextCy = Math.max(9525 * 16, Math.round(origCx * ratio));
          }
        }

        updatedDrawing = updatedDrawing.replace(
          /<wp:extent\b([^>]*?)cx="\d+"([^>]*?)cy="\d+"([^>]*?)(\/?>)/i,
          `<wp:extent$1cx="${nextCx}"$2cy="${nextCy}"$3$4`
        );
        updatedDrawing = updatedDrawing.replace(
          /<a:ext\b([^>]*?)cx="\d+"([^>]*?)cy="\d+"([^>]*?)(\/?>)/gi,
          `<a:ext$1cx="${nextCx}"$2cy="${nextCy}"$3$4`
        );
        xmlChanged = true;
      }

      if (options.newAltText !== undefined) {
        const safeAlt = escapeXml(options.newAltText);
        if (/\bdescr="[^"]*"/i.test(updatedDrawing)) {
          updatedDrawing = updatedDrawing.replace(
            /(<wp:docPr\b[^>]*\bdescr=")[^"]*(")/i,
            `$1${safeAlt}$2`
          );
        } else {
          updatedDrawing = updatedDrawing.replace(
            /(<wp:docPr\b[^>]*?)(\/?>)/i,
            `$1 descr="${safeAlt}"$2`
          );
        }
        xmlChanged = true;
      }

      return updatedDrawing;
    });

    // 2. Update legacy VML <v:shape>...</v:shape> if present
    if (hasValidDims) {
      const widthPt = Math.round((options.targetWidthPx! * 0.75) * 10) / 10;
      const heightPt = Math.round((options.targetHeightPx! * 0.75) * 10) / 10;
      xmlContent = xmlContent.replace(/<v:shape\b[\s\S]*?<\/v:shape>/gi, (shapeXml) => {
        if (!ridMatchCheck(shapeXml)) return shapeXml;
        xmlChanged = true;
        return shapeXml.replace(
          /(<v:shape\b[^>]*\bstyle=")([^"]*)(")/i,
          (_m, p1, styleStr, p3) => {
            const cleaned = styleStr
              .replace(/width\s*:\s*[^;]+;?/gi, '')
              .replace(/height\s*:\s*[^;]+;?/gi, '')
              .trim();
            const prefix = cleaned ? `${cleaned}${cleaned.endsWith(';') ? '' : ';'}` : '';
            return `${p1}${prefix}width:${widthPt}pt;height:${heightPt}pt${p3}`;
          }
        );
      });
    }

    if (xmlChanged) {
      zip.file(xmlPath, xmlContent);
    }
  }
}

/**
 * Resizes an existing embedded DOCX photograph's OpenXML extents (<wp:extent>, <a:ext>, VML shape)
 * without re-encoding or degrading image pixels.
 */
export async function resizeDocxMediaImage(
  buffer: ArrayBuffer,
  options: {
    mediaPath?: string;
    imgSrc?: string;
    imageIndex?: number;
    targetWidthPx: number;
    targetHeightPx: number;
    newAltText?: string;
  }
): Promise<{ buffer: ArrayBuffer; mediaPath: string | null }> {
  try {
    let mediaPath = options.mediaPath || null;
    if (!mediaPath && (options.imgSrc || options.imageIndex !== undefined)) {
      const found = await findDocxMediaByImageSrc(buffer, options.imgSrc || '', options.imageIndex);
      mediaPath = found?.mediaPath || null;
    }
    if (!mediaPath) return { buffer, mediaPath: null };

    const zip = await JSZip.loadAsync(buffer);
    if (!zip.file(mediaPath)) return { buffer, mediaPath: null };

    await updateOpenXmlImageMetadataInZip(zip, mediaPath, {
      targetWidthPx: options.targetWidthPx,
      targetHeightPx: options.targetHeightPx,
      preserveExistingWidth: false,
      newAltText: options.newAltText,
    });

    const outBuffer = await zip.generateAsync({
      type: 'arraybuffer',
      compression: 'DEFLATE',
      compressionOptions: { level: 5 },
    });

    return { buffer: outBuffer, mediaPath };
  } catch (err) {
    console.warn('Error resizing DOCX media image:', err);
    return { buffer, mediaPath: null };
  }
}

/**
 * Replaces an embedded photograph inside an existing DOCX package in-place while preserving
 * 100% of document formatting, styles, tables, margins, headers, and footers.
 * Updates <wp:extent> / <a:ext> dimensions and <wp:docPr descr="..."> cleanly.
 */
export async function replaceDocxMediaImage(
  buffer: ArrayBuffer,
  options: {
    mediaPath?: string;
    imgSrc?: string;
    imageIndex?: number;
    newImageDataUrl: string;
    newWidthPx?: number;
    newHeightPx?: number;
    preserveExistingWidth?: boolean;
    newAltText?: string;
  }
): Promise<{ buffer: ArrayBuffer; mediaPath: string | null }> {
  try {
    let mediaPath = options.mediaPath || null;
    if (!mediaPath && (options.imgSrc || options.imageIndex !== undefined)) {
      const found = await findDocxMediaByImageSrc(buffer, options.imgSrc || '', options.imageIndex);
      mediaPath = found?.mediaPath || null;
    }

    if (!mediaPath) {
      return { buffer, mediaPath: null };
    }

    const encoded = await imageSrcToBytes(options.newImageDataUrl);
    if (!encoded) {
      return { buffer, mediaPath: null };
    }

    const zip = await JSZip.loadAsync(buffer);
    if (!zip.file(mediaPath)) {
      return { buffer, mediaPath: null };
    }

    // Write new binary data directly to the existing word/media/* slot
    zip.file(mediaPath, encoded.bytes);

    // Ensure [Content_Types].xml includes matching image MIME extension
    const ext = mediaPath.split('.').pop()?.toLowerCase() || 'png';
    const contentTypesFile = zip.file('[Content_Types].xml');
    if (contentTypesFile) {
      let ctXml = await contentTypesFile.async('text');
      if (!new RegExp(`Extension="${ext}"`, 'i').test(ctXml)) {
        const ctMime = ext === 'jpg' || ext === 'jpeg' ? 'image/jpeg' : 'image/png';
        ctXml = ctXml.replace(
          '</Types>',
          `  <Default Extension="${ext}" ContentType="${ctMime}"/>\n</Types>`
        );
        zip.file('[Content_Types].xml', ctXml);
      }
    }

    await updateOpenXmlImageMetadataInZip(zip, mediaPath, {
      targetWidthPx: options.newWidthPx,
      targetHeightPx: options.newHeightPx,
      preserveExistingWidth: options.preserveExistingWidth ?? false,
      newAltText: options.newAltText,
    });

    const outBuffer = await zip.generateAsync({
      type: 'arraybuffer',
      compression: 'DEFLATE',
      compressionOptions: { level: 5 },
    });

    return { buffer: outBuffer, mediaPath };
  } catch (err) {
    console.warn('Error replacing DOCX media image:', err);
    return { buffer, mediaPath: null };
  }
}

/**
 * Inserts a new photograph into an existing DOCX package right before the document end section
 * while preserving all existing formatting, styles, tables, and margins.
 */
export async function insertImageIntoDocx(
  buffer: ArrayBuffer,
  options: {
    imageDataUrl: string;
    altText?: string;
    widthPx: number;
    heightPx: number;
  }
): Promise<ArrayBuffer> {
  try {
    const encoded = await imageSrcToBytes(options.imageDataUrl);
    if (!encoded) return buffer;

    const zip = await JSZip.loadAsync(buffer);
    const docXmlFile = zip.file('word/document.xml');
    if (!docXmlFile) return buffer;

    const isJpeg = encoded.mime.includes('jpeg') || encoded.mime.includes('jpg');
    const ext = isJpeg ? 'jpeg' : 'png';
    const mediaFilename = `image_inserted_${Date.now()}.${ext}`;
    const mediaFullPath = `word/media/${mediaFilename}`;

    zip.file(mediaFullPath, encoded.bytes);

    // Ensure [Content_Types].xml knows about png/jpeg
    const ctFile = zip.file('[Content_Types].xml');
    if (ctFile) {
      let ctXml = await ctFile.async('text');
      if (!new RegExp(`Extension="${ext}"`, 'i').test(ctXml)) {
        ctXml = ctXml.replace(
          '</Types>',
          `  <Default Extension="${ext}" ContentType="${isJpeg ? 'image/jpeg' : 'image/png'}"/>\n</Types>`
        );
        zip.file('[Content_Types].xml', ctXml);
      }
    }

    // Add relationship in word/_rels/document.xml.rels
    const relsPath = 'word/_rels/document.xml.rels';
    let relsXml =
      (await zip.file(relsPath)?.async('text')) ||
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">\n</Relationships>`;

    const newRid = `rIdImg${Date.now()}`;
    relsXml = relsXml.replace(
      '</Relationships>',
      `  <Relationship Id="${newRid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/${mediaFilename}"/>\n</Relationships>`
    );
    zip.file(relsPath, relsXml);

    // Compute clean EMUs (max ~5.5 inches wide)
    const maxCx = 5029200; // ~5.5in
    const rawCx = Math.max(100, options.widthPx) * 9525;
    const cx = Math.min(maxCx, rawCx);
    const cy = Math.max(9525, Math.round(cx * (Math.max(1, options.heightPx) / Math.max(1, options.widthPx))));
    const docPrId = Math.floor(Math.random() * 90000) + 10000;
    const alt = escapeXml(options.altText || 'Inserted Photo');

    const imgParagraph = `
    <w:p>
      <w:pPr><w:jc w:val="center"/><w:spacing w:before="160" w:after="160"/></w:pPr>
      <w:r>
        <w:drawing>
          <wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" distT="0" distB="0" distL="0" distR="0">
            <wp:extent cx="${cx}" cy="${cy}"/>
            <wp:docPr id="${docPrId}" name="${alt}" descr="${alt}"/>
            <a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
              <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
                <pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
                  <pic:nvPicPr>
                    <pic:cNvPr id="${docPrId}" name="${alt}"/>
                    <pic:cNvPicPr/>
                  </pic:nvPicPr>
                  <pic:blipFill>
                    <a:blip xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:embed="${newRid}"/>
                    <a:stretch><a:fillRect/></a:stretch>
                  </pic:blipFill>
                  <pic:spPr>
                    <a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm>
                    <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
                  </pic:spPr>
                </pic:pic>
              </a:graphicData>
            </a:graphic>
          </wp:inline>
        </w:drawing>
      </w:r>
    </w:p>`;

    let docXml = await docXmlFile.async('text');
    if (/<w:sectPr\b/i.test(docXml)) {
      const lastSectIdx = docXml.lastIndexOf('<w:sectPr');
      docXml = docXml.slice(0, lastSectIdx) + imgParagraph + docXml.slice(lastSectIdx);
    } else {
      docXml = docXml.replace('</w:body>', `${imgParagraph}</w:body>`);
    }
    zip.file('word/document.xml', docXml);

    return await zip.generateAsync({
      type: 'arraybuffer',
      compression: 'DEFLATE',
      compressionOptions: { level: 5 },
    });
  } catch (err) {
    console.warn('Error inserting image into DOCX:', err);
    return buffer;
  }
}

