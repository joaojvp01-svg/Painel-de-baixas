/* ------------------------------------------------------------------ */
/*  Gerador enxuto de .xlsx (uma aba)                                   */
/*  Mais rápido e menor que o SheetJS para ~100 mil linhas, e permite   */
/*  cabeçalho formatado, linha congelada e filtro.                      */
/* ------------------------------------------------------------------ */
import { zipSync, strToU8 } from "fflate";

// Estilos (índices de cellXfs em styles.xml)
export const XF = { header: 1, date: 2, datetime: 3, decimal: 4, money: 5, integer: 6 };

function colLetter(i) {
  let s = "";
  for (i += 1; i > 0; i = Math.floor((i - 1) / 26)) s = String.fromCharCode(65 + ((i - 1) % 26)) + s;
  return s;
}

const XML_ESC = { "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" };
function esc(str) {
  // remove caracteres de controle inválidos em XML e escapa o resto
  return String(str).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, "").replace(/[&<>"]/g, (c) => XML_ESC[c]);
}

const STYLES = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<numFmts count="4"><numFmt numFmtId="164" formatCode="dd/mm/yyyy"/><numFmt numFmtId="165" formatCode="dd/mm/yyyy hh:mm"/><numFmt numFmtId="166" formatCode="#,##0.00"/><numFmt numFmtId="167" formatCode="&quot;R$&quot; #,##0.00"/></numFmts>
<fonts count="2"><font><sz val="10"/><name val="Calibri"/><family val="2"/></font><font><b/><sz val="10"/><color rgb="FFFFFFFF"/><name val="Calibri"/><family val="2"/></font></fonts>
<fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFEC6F01"/><bgColor indexed="64"/></patternFill></fill></fills>
<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
<cellXfs count="7">
<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
<xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf>
<xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>
<xf numFmtId="165" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>
<xf numFmtId="166" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>
<xf numFmtId="167" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>
<xf numFmtId="1" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>
</cellXfs>
<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
</styleSheet>`;

/**
 * columns: [{ header, width, style? }]  (style = chave de XF aplicada a números)
 * rows: array de arrays de valores (string | number | null)
 * Retorna Uint8Array do arquivo .xlsx.
 */
export function buildXlsx({ sheetName, columns, rows }) {
  const sst = [];
  const sstIndex = new Map();
  let sstCount = 0;
  const strIdx = (v) => {
    sstCount++;
    let i = sstIndex.get(v);
    if (i === undefined) { i = sst.length; sst.push(v); sstIndex.set(v, i); }
    return i;
  };
  const letters = columns.map((_, j) => colLetter(j));
  const colStyle = columns.map((c) => (c.style ? XF[c.style] : 0));

  const out = [];
  out.push(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">`);
  const lastCol = letters[letters.length - 1];
  const ref = `A1:${lastCol}${rows.length + 1}`;
  out.push(`<dimension ref="${ref}"/>`);
  out.push(`<sheetViews><sheetView workbookViewId="0" zoomScale="90"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft" activeCell="A2" sqref="A2"/></sheetView></sheetViews>`);
  out.push(`<sheetFormatPr defaultRowHeight="13.5"/>`);
  out.push(`<cols>${columns.map((c, j) => `<col min="${j + 1}" max="${j + 1}" width="${c.width || 12}" customWidth="1"/>`).join("")}</cols>`);
  out.push("<sheetData>");
  out.push(`<row r="1" ht="30" customHeight="1">${columns.map((c, j) => `<c r="${letters[j]}1" t="s" s="${XF.header}"><v>${strIdx(c.header)}</v></c>`).join("")}</row>`);

  // monta em blocos para não criar uma string gigante de uma vez
  let chunk = [];
  for (let i = 0; i < rows.length; i++) {
    const r = rows[i];
    const rn = i + 2;
    let line = `<row r="${rn}">`;
    for (let j = 0; j < columns.length; j++) {
      const v = r[j];
      if (v === null || v === undefined || v === "") continue;
      if (typeof v === "number") {
        if (!isFinite(v)) continue;
        line += colStyle[j] ? `<c r="${letters[j]}${rn}" s="${colStyle[j]}"><v>${v}</v></c>` : `<c r="${letters[j]}${rn}"><v>${v}</v></c>`;
      } else {
        line += `<c r="${letters[j]}${rn}" t="s"><v>${strIdx(String(v))}</v></c>`;
      }
    }
    chunk.push(line + "</row>");
    if (chunk.length === 5000) { out.push(chunk.join("")); chunk = []; }
  }
  if (chunk.length) out.push(chunk.join(""));
  out.push("</sheetData>");
  out.push(`<autoFilter ref="${ref}"/>`);
  out.push(`<pageMargins left="0.5" right="0.5" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>`);
  out.push("</worksheet>");

  const sstXml = [`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="${sstCount}" uniqueCount="${sst.length}">`];
  for (let i = 0; i < sst.length; i += 5000) {
    sstXml.push(sst.slice(i, i + 5000).map((s) => `<si><t xml:space="preserve">${esc(s)}</t></si>`).join(""));
  }
  sstXml.push("</sst>");

  const name = esc(sheetName.slice(0, 31));
  const files = {
    "[Content_Types].xml": strToU8(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/><Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/></Types>`),
    "_rels/.rels": strToU8(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>`),
    "xl/workbook.xml": strToU8(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="${name}" sheetId="1" r:id="rId1"/></sheets><definedNames><definedName name="_xlnm._FilterDatabase" localSheetId="0" hidden="1">'${name.replace(/'/g, "''")}'!$A$1:$${lastCol}$${rows.length + 1}</definedName></definedNames></workbook>`),
    "xl/_rels/workbook.xml.rels": strToU8(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/></Relationships>`),
    "xl/styles.xml": strToU8(STYLES),
    "xl/sharedStrings.xml": strToU8(sstXml.join("")),
    "xl/worksheets/sheet1.xml": strToU8(out.join("")),
  };
  return zipSync(files, { level: 6 });
}
