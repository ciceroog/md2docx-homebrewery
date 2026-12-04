/**
 * ooxml-docx.js
 * Gerador OOXML (.docx) puro para navegador e Node.js usando JSZip.
 * Suporta layout multi-coluna (1, 2 e 4 colunas), idioma pt-BR, texto justificado
 * com compensação de Shift+Enter, tabelas alinhadas à margem sem recuo negativo,
 * tabelas aninhadas, imagens embutidas, hyperlinks e Sumário (TOC) automático.
 */
(function (root) {
  "use strict";

  const CM_TO_DXA = 567; // 1 cm ≈ 567 twips
  const CM_TO_EMU = 360000; // 1 cm = 360000 EMUs

  function xmlEscape(str) {
    return String(str ?? "")
      // Remove caracteres de controle inválidos em XML 1.0
      .replace(/[\x00-\x08\x0B\x0C\x0E-\x1F\x7F]/g, "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;")
      .replace(/'/g, "&apos;");
  }

  function cmToDxa(cm) {
    return Math.max(0, Math.round(cm * CM_TO_DXA));
  }

  function ptToHalfPt(pt) {
    return Math.max(2, Math.round(pt * 2));
  }

  function ptToTwips(pt) {
    return Math.max(0, Math.round(pt * 20));
  }

  function buildSectionPrXml({ pageWidthCm, pageHeightCm, landscape, margins, numCols, colSpaceCm, continuous }) {
    const w = cmToDxa(landscape ? pageHeightCm : pageWidthCm);
    const h = cmToDxa(landscape ? pageWidthCm : pageHeightCm);
    const orientAttr = landscape ? ' w:orient="landscape"' : "";
    const typeXml = continuous ? '<w:type w:val="continuous"/>' : "";
    const top = cmToDxa(Math.max(0.5, margins.top));
    const bottom = cmToDxa(Math.max(0.5, margins.bottom));
    const left = cmToDxa(Math.max(0.5, margins.left));
    const right = cmToDxa(Math.max(0.5, margins.right));
    const space = cmToDxa(colSpaceCm);
    return (
      `<w:sectPr>` +
      typeXml +
      `<w:pgSz w:w="${w}" w:h="${h}"${orientAttr}/>` +
      `<w:pgMar w:top="${top}" w:right="${right}" w:bottom="${bottom}" w:left="${left}" w:header="708" w:footer="708" w:gutter="0"/>` +
      `<w:cols w:num="${numCols}" w:space="${space}" w:equalWidth="1"/>` +
      `</w:sectPr>`
    );
  }

  function buildParagraphBordersXml(borders) {
    if (!borders) return "";
    const sides = [];
    if (borders.all) {
      const [color, sz] = borders.all;
      for (const s of ["top", "left", "bottom", "right"]) {
        sides.push(`<w:${s} w:val="single" w:sz="${sz}" w:space="6" w:color="${color}"/>`);
      }
    } else {
      if (borders.top) sides.push(`<w:top w:val="single" w:sz="${borders.top[1]}" w:space="6" w:color="${borders.top[0]}"/>`);
      if (borders.left) sides.push(`<w:left w:val="single" w:sz="${borders.left[1]}" w:space="8" w:color="${borders.left[0]}"/>`);
      if (borders.bottom) sides.push(`<w:bottom w:val="single" w:sz="${borders.bottom[1]}" w:space="4" w:color="${borders.bottom[0]}"/>`);
      if (borders.right) sides.push(`<w:right w:val="single" w:sz="${borders.right[1]}" w:space="8" w:color="${borders.right[0]}"/>`);
    }
    return sides.length ? `<w:pBdr>${sides.join("")}</w:pBdr>` : "";
  }

  function buildRunRPrXml(opts) {
    if (!opts) return "";
    const parts = [];
    if (opts.fontName) {
      const fn = xmlEscape(opts.fontName);
      parts.push(`<w:rFonts w:ascii="${fn}" w:hAnsi="${fn}" w:cs="${fn}"/>`);
    }
    if (opts.bold) parts.push("<w:b/><w:bCs/>");
    if (opts.italic) parts.push("<w:i/><w:iCs/>");
    if (opts.smallCaps) parts.push("<w:smallCaps/>");
    if (opts.strike) parts.push("<w:strike/>");
    if (opts.color) parts.push(`<w:color w:val="${opts.color}"/>`);
    if (opts.fontSize) {
      const hp = ptToHalfPt(opts.fontSize);
      parts.push(`<w:sz w:val="${hp}"/><w:szCs w:val="${hp}"/>`);
    }
    if (opts.underline) parts.push('<w:u w:val="single"/>');
    if (opts.shading) parts.push(`<w:shd w:val="clear" w:color="auto" w:fill="${opts.shading}"/>`);
    return parts.length ? `<w:rPr>${parts.join("")}</w:rPr>` : "";
  }

  class DocxParagraph {
    constructor(doc, opts = {}) {
      this._doc = doc;
      this.style = opts.style || null;
      this.alignment = opts.alignment || null; // "left" | "center" | "right" | "both"
      this.spaceBeforePt = opts.spaceBeforePt ?? null;
      this.spaceAfterPt = opts.spaceAfterPt ?? null;
      this.lineSpacing = opts.lineSpacing ?? null; // multiplier (e.g. 1.27)
      this.lineSpacingExactPt = opts.lineSpacingExactPt ?? null;
      this.leftIndentCm = opts.leftIndentCm ?? null;
      this.rightIndentCm = opts.rightIndentCm ?? null;
      this.firstLineIndentCm = opts.firstLineIndentCm ?? null;
      this.keepNext = Boolean(opts.keepNext);
      this.keepLines = Boolean(opts.keepLines);
      this.shading = opts.shading || null;
      this.borders = opts.borders || null;
      this.numPr = opts.numPr || null; // { numId, ilvl }
      this.sectPrXml = opts.sectPrXml || null;
      this._items = [];
    }

    addRun(text, opts = {}) {
      const rPr = buildRunRPrXml(opts);
      const t = xmlEscape(text);
      this._items.push(`<w:r>${rPr}<w:t xml:space="preserve">${t}</w:t></w:r>`);
      return this;
    }

    addBreak(type = null) {
      const attr = type ? ` w:type="${type}"` : "";
      this._items.push(`<w:r><w:br${attr}/></w:r>`);
      return this;
    }

    addHyperlink(text, url, opts = {}) {
      const rId = this._doc.addHyperlinkRel(url);
      const rPr = buildRunRPrXml({
        fontName: opts.fontName || null,
        fontSize: opts.fontSize || null,
        color: "0563C1",
        underline: true,
        bold: opts.bold,
        italic: opts.italic,
      });
      this._items.push(
        `<w:hyperlink r:id="${rId}"><w:r>${rPr}<w:t xml:space="preserve">${xmlEscape(text)}</w:t></w:r></w:hyperlink>`
      );
      return this;
    }

    addImage(imgInfo, widthCm, heightCm) {
      const { rId, id, name } = this._doc.addImageRel(imgInfo);
      const cx = Math.max(100000, Math.round(widthCm * CM_TO_EMU));
      const cy = Math.max(100000, Math.round(heightCm * CM_TO_EMU));
      const safeName = xmlEscape(name);
      this._items.push(
        `<w:r><w:drawing>` +
        `<wp:inline distT="0" distB="0" distL="0" distR="0">` +
        `<wp:extent cx="${cx}" cy="${cy}"/>` +
        `<wp:effectExtent l="0" t="0" r="0" b="0"/>` +
        `<wp:docPr id="${id}" name="${safeName}"/>` +
        `<wp:cNvGraphicFramePr><a:graphicFrameLocks xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" noChangeAspect="1"/></wp:cNvGraphicFramePr>` +
        `<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">` +
        `<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">` +
        `<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">` +
        `<pic:nvPicPr><pic:cNvPr id="${id}" name="${safeName}"/><pic:cNvPicPr/></pic:nvPicPr>` +
        `<pic:blipFill><a:blip r:embed="${rId}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>` +
        `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>` +
        `</pic:pic></a:graphicData></a:graphic>` +
        `</wp:inline></w:drawing></w:r>`
      );
      return this;
    }

    addRawXml(xml) {
      this._items.push(xml);
      return this;
    }

    toXml() {
      const pPr = [];
      if (this.style) pPr.push(`<w:pStyle w:val="${this.style}"/>`);
      if (this.keepNext) pPr.push("<w:keepNext/>");
      if (this.keepLines) pPr.push("<w:keepLines/>");
      if (this.numPr) {
        pPr.push(`<w:numPr><w:ilvl w:val="${this.numPr.ilvl}"/><w:numId w:val="${this.numPr.numId}"/></w:numPr>`);
      }
      if (this.borders) pPr.push(buildParagraphBordersXml(this.borders));
      if (this.shading) pPr.push(`<w:shd w:val="clear" w:color="auto" w:fill="${this.shading}"/>`);

      const spAttrs = [];
      if (this.spaceBeforePt !== null) spAttrs.push(`w:before="${ptToTwips(this.spaceBeforePt)}"`);
      if (this.spaceAfterPt !== null) spAttrs.push(`w:after="${ptToTwips(this.spaceAfterPt)}"`);
      if (this.lineSpacingExactPt !== null) {
        spAttrs.push(`w:line="${ptToTwips(this.lineSpacingExactPt)}" w:lineRule="exact"`);
      } else if (this.lineSpacing !== null) {
        spAttrs.push(`w:line="${Math.round(this.lineSpacing * 240)}" w:lineRule="auto"`);
      }
      if (spAttrs.length) pPr.push(`<w:spacing ${spAttrs.join(" ")}/>`);

      const indAttrs = [];
      if (this.leftIndentCm !== null) indAttrs.push(`w:left="${cmToDxa(this.leftIndentCm)}"`);
      if (this.rightIndentCm !== null) indAttrs.push(`w:right="${cmToDxa(this.rightIndentCm)}"`);
      if (this.firstLineIndentCm !== null) {
        if (this.firstLineIndentCm < 0) {
          indAttrs.push(`w:hanging="${cmToDxa(-this.firstLineIndentCm)}"`);
        } else {
          indAttrs.push(`w:firstLine="${cmToDxa(this.firstLineIndentCm)}"`);
        }
      }
      if (indAttrs.length) pPr.push(`<w:ind ${indAttrs.join(" ")}/>`);

      if (this.alignment) pPr.push(`<w:jc w:val="${this.alignment}"/>`);
      if (this.sectPrXml) pPr.push(this.sectPrXml);

      const pPrXml = pPr.length ? `<w:pPr>${pPr.join("")}</w:pPr>` : "";
      return `<w:p>${pPrXml}${this._items.join("")}</w:p>`;
    }
  }

  class DocxCell {
    constructor(doc, widthDxa, opts = {}) {
      this._doc = doc;
      this.widthDxa = widthDxa;
      this.shading = opts.shading || null;
      this.margins = opts.margins || { top: 80, bottom: 80, left: 120, right: 120 };
      this.blocks = [];
    }

    addParagraph(opts = {}) {
      const p = new DocxParagraph(this._doc, opts);
      this.blocks.push(p);
      return p;
    }

    addTable(opts) {
      const t = new DocxTable(this._doc, opts);
      this.blocks.push(t);
      return t;
    }

    toXml() {
      const tcPr = [`<w:tcW w:w="${this.widthDxa}" w:type="dxa"/>`];
      if (this.shading) tcPr.push(`<w:shd w:val="clear" w:color="auto" w:fill="${this.shading}"/>`);
      if (this.margins) {
        tcPr.push(
          `<w:tcMar>` +
          `<w:top w:w="${this.margins.top}" w:type="dxa"/>` +
          `<w:left w:w="${this.margins.left}" w:type="dxa"/>` +
          `<w:bottom w:w="${this.margins.bottom}" w:type="dxa"/>` +
          `<w:right w:w="${this.margins.right}" w:type="dxa"/>` +
          `</w:tcMar>`
        );
      }
      // OOXML exige ao menos um <w:p> no final de cada célula (especialmente após tabela aninhada)
      const needsTrailingP =
        this.blocks.length === 0 || !(this.blocks[this.blocks.length - 1] instanceof DocxParagraph);
      let inner = this.blocks.map((b) => b.toXml()).join("");
      if (needsTrailingP) {
        inner += '<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="40" w:lineRule="exact"/></w:pPr></w:p>';
      }
      return `<w:tc><w:tcPr>${tcPr.join("")}</w:tcPr>${inner}</w:tc>`;
    }
  }

  class DocxTable {
    constructor(doc, opts = {}) {
      this._doc = doc;
      this.numCols = Math.max(1, opts.numCols || 1);
      this.totalDxa = Math.max(1200, cmToDxa(opts.widthCm || 16));
      this.fixed = Boolean(opts.fixed);
      this.indentDxa = Math.max(0, Math.round(opts.indentDxa || 0));
      this.bordersXml = opts.bordersXml || "";
      this.rows = [];

      const baseCol = Math.max(400, Math.floor(this.totalDxa / this.numCols));
      this.colWidths = [];
      for (let c = 0; c < this.numCols; c++) {
        this.colWidths.push(
          c === this.numCols - 1 ? this.totalDxa - baseCol * (this.numCols - 1) : baseCol
        );
      }
    }

    addRow(opts = {}) {
      const cells = this.colWidths.map(
        (w) =>
          new DocxCell(this._doc, w, {
            shading: opts.shading || null,
            margins: opts.margins || { top: 80, bottom: 80, left: this.indentDxa || 80, right: this.indentDxa || 80 },
          })
      );
      const row = {
        cells,
        isHeader: Boolean(opts.isHeader),
        cantSplit: opts.cantSplit !== false,
      };
      this.rows.push(row);
      return row;
    }

    toXml() {
      const tblPr = [
        `<w:tblW w:w="${this.totalDxa}" w:type="dxa"/>`,
        `<w:jc w:val="left"/>`,
        `<w:tblInd w:w="${this.indentDxa}" w:type="dxa"/>`,
      ];
      if (this.bordersXml) tblPr.push(this.bordersXml);
      tblPr.push(`<w:tblLayout w:type="${this.fixed ? "fixed" : "autofit"}"/>`);
      if (this.indentDxa > 0) {
        tblPr.push(
          `<w:tblCellMar>` +
          `<w:left w:w="${this.indentDxa}" w:type="dxa"/>` +
          `<w:right w:w="${this.indentDxa}" w:type="dxa"/>` +
          `</w:tblCellMar>`
        );
      }

      const gridCols = this.colWidths.map((w) => `<w:gridCol w:w="${w}"/>`).join("");
      const rowsXml = this.rows
        .map((r) => {
          const trPr = [];
          if (r.cantSplit) trPr.push("<w:cantSplit/>");
          if (r.isHeader) trPr.push("<w:tblHeader/>");
          const trPrXml = trPr.length ? `<w:trPr>${trPr.join("")}</w:trPr>` : "";
          return `<w:tr>${trPrXml}${r.cells.map((c) => c.toXml()).join("")}</w:tr>`;
        })
        .join("");

      return `<w:tbl><w:tblPr>${tblPr.join("")}</w:tblPr><w:tblGrid>${gridCols}</w:tblGrid>${rowsXml}</w:tbl>`;
    }
  }

  class DocxDocument {
    constructor(styleCfg) {
      this.styleCfg = styleCfg;
      this.blocks = [];
      this.rels = []; // { id, type, target, external }
      this.media = []; // { path, data, ext }
      this._relSeq = 4; // rId1=styles, rId2=settings, rId3=numbering
      this._imgSeq = 1;
      this.hasToc = false;
      this.finalSection = null;
    }

    addParagraph(opts = {}) {
      const p = new DocxParagraph(this, opts);
      this.blocks.push(p);
      return p;
    }

    addTable(opts = {}) {
      const t = new DocxTable(this, opts);
      this.blocks.push(t);
      return t;
    }

    addSectionBreak(prevSectionCfg) {
      const sectPrXml = buildSectionPrXml(prevSectionCfg);
      const p = new DocxParagraph(this, {
        spaceBeforePt: 0,
        spaceAfterPt: 0,
        lineSpacingExactPt: 2,
        sectPrXml,
      });
      this.blocks.push(p);
      return p;
    }

    addPageBreak() {
      const p = this.addParagraph({ spaceBeforePt: 0, spaceAfterPt: 0 });
      p.addBreak("page");
      return p;
    }

    addToc(titulo = "Sumário", tocSectionCfg = null) {
      this.hasToc = true;
      const pTit = this.addParagraph({
        style: "Heading2",
        spaceBeforePt: 4,
        spaceAfterPt: 8,
      });
      pTit.addRun(titulo);

      const pToc = this.addParagraph({
        alignment: "left",
        spaceBeforePt: 0,
        spaceAfterPt: 8,
      });
      pToc.addRawXml(
        `<w:r><w:fldChar w:fldCharType="begin"/></w:r>` +
        `<w:r><w:instrText xml:space="preserve"> TOC \\o "1-3" \\h \\z \\u </w:instrText></w:r>` +
        `<w:r><w:fldChar w:fldCharType="separate"/></w:r>` +
        `<w:r><w:rPr><w:i/><w:color w:val="6B7280"/></w:rPr><w:t>Clique com o botão direito aqui no Word e selecione "Atualizar campo" para gerar o sumário.</w:t></w:r>` +
        `<w:r><w:fldChar w:fldCharType="end"/></w:r>`
      );
      if (tocSectionCfg) {
        // Fecha o Sumário em 1 coluna com quebra de página limpa para a próxima seção
        this.addSectionBreak(Object.assign({}, tocSectionCfg, { numCols: 1, continuous: false }));
      } else {
        this.addPageBreak();
      }
    }

    addHyperlinkRel(url) {
      const id = `rId${this._relSeq++}`;
      this.rels.push({
        id,
        type: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink",
        target: url,
        external: true,
      });
      return id;
    }

    addImageRel(imgInfo) {
      const num = this._imgSeq++;
      const ext = imgInfo.ext || "png";
      const target = `media/image${num}.${ext}`;
      const rId = `rId${this._relSeq++}`;
      this.rels.push({
        id: rId,
        type: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image",
        target,
        external: false,
      });
      this.media.push({ path: `word/${target}`, data: imgInfo.data, ext });
      return { rId, id: num, name: imgInfo.name || `image${num}.${ext}` };
    }

    _buildStylesXml() {
      const s = this.styleCfg;
      const lang = xmlEscape(s.lang || "pt-BR");
      const halfNormal = ptToHalfPt(s.normalSizePt);
      // Quando "Manter fonte nativa" estiver ativo, usa explicitamente os temas nativos do Word
      // (minorHAnsi / majorHAnsi) para evitar mistura de Times New Roman com Calibri/Aptos
      const minorFontXml = s.fontName
        ? `<w:rFonts w:ascii="${xmlEscape(s.fontName)}" w:hAnsi="${xmlEscape(s.fontName)}" w:cs="${xmlEscape(s.fontName)}"/>`
        : `<w:rFonts w:asciiTheme="minorHAnsi" w:eastAsiaTheme="minorEastAsia" w:hAnsiTheme="minorHAnsi" w:cstheme="minorBidi"/>`;
      const majorFontXml = s.fontName
        ? minorFontXml
        : `<w:rFonts w:asciiTheme="majorHAnsi" w:eastAsiaTheme="majorEastAsia" w:hAnsiTheme="majorHAnsi" w:cstheme="majorBidi"/>`;
      const alignVal = s.justify ? "both" : "left";
      const normalLine = Math.round(s.normalLineSpacing * 240);
      const normalAfter = ptToTwips(s.normalSpaceAfterPt);

      const headingsXml = [1, 2, 3, 4, 5, 6]
        .map((lvl) => {
          const h = s.headings[lvl];
          const hFont = h.fontName
            ? `<w:rFonts w:ascii="${xmlEscape(h.fontName)}" w:hAnsi="${xmlEscape(h.fontName)}" w:cs="${xmlEscape(h.fontName)}"/>`
            : lvl <= 4
              ? majorFontXml
              : minorFontXml;
          const hp = ptToHalfPt(h.sizePt);
          const smallCaps = h.smallCaps ? "<w:smallCaps/>" : "";
          return (
            `<w:style w:type="paragraph" w:styleId="Heading${lvl}">` +
            `<w:name w:val="heading ${lvl}"/>` +
            `<w:basedOn w:val="Normal"/>` +
            `<w:next w:val="Normal"/>` +
            `<w:qFormat/>` +
            `<w:pPr>` +
            `<w:keepNext/><w:keepLines/>` +
            `<w:spacing w:before="${ptToTwips(h.spaceBeforePt)}" w:after="${ptToTwips(h.spaceAfterPt)}"/>` +
            `<w:jc w:val="left"/>` +
            `<w:outlineLvl w:val="${lvl - 1}"/>` +
            `</w:pPr>` +
            `<w:rPr>${hFont}<w:b/><w:bCs/>${smallCaps}<w:color w:val="${h.color}"/><w:sz w:val="${hp}"/><w:szCs w:val="${hp}"/><w:lang w:val="${lang}"/></w:rPr>` +
            `</w:style>`
          );
        })
        .join("");

      return (
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
        `<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">` +
        `<w:docDefaults>` +
        `<w:rPrDefault><w:rPr>${minorFontXml}<w:sz w:val="${halfNormal}"/><w:szCs w:val="${halfNormal}"/><w:lang w:val="${lang}" w:eastAsia="${lang}"/></w:rPr></w:rPrDefault>` +
        `<w:pPrDefault/>` +
        `</w:docDefaults>` +
        `<w:style w:type="paragraph" w:default="1" w:styleId="Normal">` +
        `<w:name w:val="Normal"/><w:qFormat/>` +
        `<w:pPr><w:widowControl/><w:spacing w:after="${normalAfter}" w:line="${normalLine}" w:lineRule="auto"/><w:jc w:val="${alignVal}"/></w:pPr>` +
        `<w:rPr>${minorFontXml}<w:color w:val="${s.normalColor}"/><w:sz w:val="${halfNormal}"/><w:szCs w:val="${halfNormal}"/><w:lang w:val="${lang}"/></w:rPr>` +
        `</w:style>` +
        headingsXml +
        `<w:style w:type="table" w:default="1" w:styleId="TableNormal">` +
        `<w:name w:val="Normal Table"/>` +
        `<w:tblPr><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr>` +
        `</w:style>` +
        `</w:styles>`
      );
    }

    _buildSettingsXml() {
      const lang = xmlEscape(this.styleCfg.lang || "pt-BR");
      const compat = this.styleCfg.justify
        ? "<w:compat><w:doNotExpandShiftReturn/></w:compat>"
        : "";
      const updateFields = this.hasToc ? '<w:updateFields w:val="true"/>' : "";
      return (
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
        `<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">` +
        `<w:zoom w:percent="100"/>` +
        updateFields +
        compat +
        `<w:themeFontLang w:val="${lang}"/>` +
        `</w:settings>`
      );
    }

    _buildNumberingXml() {
      const s = this.styleCfg;
      const halfNormal = ptToHalfPt(s.normalSizePt);
      const lvlFontXml = s.fontName
        ? `<w:rFonts w:ascii="${xmlEscape(s.fontName)}" w:hAnsi="${xmlEscape(s.fontName)}" w:cs="${xmlEscape(s.fontName)}"/>`
        : `<w:rFonts w:asciiTheme="minorHAnsi" w:eastAsiaTheme="minorEastAsia" w:hAnsiTheme="minorHAnsi" w:cstheme="minorBidi"/>`;
      const lvlRPr = `<w:rPr>${lvlFontXml}<w:sz w:val="${halfNormal}"/><w:szCs w:val="${halfNormal}"/></w:rPr>`;

      const bullets = ["•", "◦", "▪", "•", "◦"];
      const bulletLvls = bullets
        .map((ch, idx) => {
          const left = 420 + idx * 360;
          return (
            `<w:lvl w:ilvl="${idx}">` +
            `<w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="${ch}"/><w:lvlJc w:val="left"/>` +
            `<w:pPr><w:ind w:left="${left}" w:hanging="240"/></w:pPr>` +
            lvlRPr +
            `</w:lvl>`
          );
        })
        .join("");

      const numLvls = [0, 1, 2, 3, 4]
        .map((idx) => {
          const left = 420 + idx * 360;
          return (
            `<w:lvl w:ilvl="${idx}">` +
            `<w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%${idx + 1}."/><w:lvlJc w:val="left"/>` +
            `<w:pPr><w:ind w:left="${left}" w:hanging="260"/></w:pPr>` +
            lvlRPr +
            `</w:lvl>`
          );
        })
        .join("");

      return (
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
        `<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">` +
        `<w:abstractNum w:abstractNumId="0"><w:multiLevelType w:val="hybridMultilevel"/>${bulletLvls}</w:abstractNum>` +
        `<w:abstractNum w:abstractNumId="1"><w:multiLevelType w:val="hybridMultilevel"/>${numLvls}</w:abstractNum>` +
        `<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>` +
        `<w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num>` +
        `</w:numbering>`
      );
    }

    _buildDocumentXml() {
      const bodyXml = this.blocks.map((b) => b.toXml()).join("");
      const sectXml = buildSectionPrXml(this.finalSection);
      return (
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
        `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ` +
        `xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ` +
        `xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">` +
        `<w:body>${bodyXml}${sectXml}</w:body>` +
        `</w:document>`
      );
    }

    _buildDocumentRelsXml() {
      const base = [
        `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>`,
        `<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>`,
        `<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>`,
      ];
      for (const r of this.rels) {
        const mode = r.external ? ' TargetMode="External"' : "";
        base.push(`<Relationship Id="${r.id}" Type="${r.type}" Target="${xmlEscape(r.target)}"${mode}/>`);
      }
      return (
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
        `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
        base.join("") +
        `</Relationships>`
      );
    }

    _buildContentTypesXml() {
      const exts = new Set(this.media.map((m) => m.ext.toLowerCase()));
      const mimeMap = {
        png: "image/png",
        jpg: "image/jpeg",
        jpeg: "image/jpeg",
        gif: "image/gif",
        bmp: "image/bmp",
      };
      const imgDefaults = Array.from(exts)
        .filter((e) => mimeMap[e])
        .map((e) => `<Default Extension="${e}" ContentType="${mimeMap[e]}"/>`)
        .join("");

      return (
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
        `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
        `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
        `<Default Extension="xml" ContentType="application/xml"/>` +
        imgDefaults +
        `<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>` +
        `<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>` +
        `<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>` +
        `<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>` +
        `<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>` +
        `<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>` +
        `</Types>`
      );
    }

    _buildCorePropsXml() {
      const now = new Date().toISOString();
      const lang = xmlEscape(this.styleCfg.lang || "pt-BR");
      return (
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
        `<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" ` +
        `xmlns:dc="http://purl.org/dc/elements/1.1/" ` +
        `xmlns:dcterms="http://purl.org/dc/terms/" ` +
        `xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">` +
        `<dc:creator>Conversor Markdown para DOCX</dc:creator>` +
        `<dc:language>${lang}</dc:language>` +
        `<dcterms:created xsi:type="dcterms:W3CDTF">${now}</dcterms:created>` +
        `<dcterms:modified xsi:type="dcterms:W3CDTF">${now}</dcterms:modified>` +
        `</cp:coreProperties>`
      );
    }

    _buildAppPropsXml() {
      return (
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
        `<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">` +
        `<Application>Conversor Markdown para DOCX</Application>` +
        `</Properties>`
      );
    }

    _buildRootRelsXml() {
      return (
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
        `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
        `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>` +
        `<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>` +
        `<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>` +
        `</Relationships>`
      );
    }

    async generate(JSZipCtor, outputType = "blob") {
      const zip = new JSZipCtor();
      zip.file("[Content_Types].xml", this._buildContentTypesXml());
      zip.file("_rels/.rels", this._buildRootRelsXml());
      zip.file("docProps/core.xml", this._buildCorePropsXml());
      zip.file("docProps/app.xml", this._buildAppPropsXml());
      zip.file("word/document.xml", this._buildDocumentXml());
      zip.file("word/styles.xml", this._buildStylesXml());
      zip.file("word/settings.xml", this._buildSettingsXml());
      zip.file("word/numbering.xml", this._buildNumberingXml());
      zip.file("word/_rels/document.xml.rels", this._buildDocumentRelsXml());
      for (const m of this.media) {
        zip.file(m.path, m.data);
      }
      return zip.generateAsync({
        type: outputType,
        compression: "DEFLATE",
        mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
      });
    }
  }

  const exported = {
    DocxDocument,
    DocxParagraph,
    DocxTable,
    xmlEscape,
    cmToDxa,
    buildSectionPrXml,
  };

  if (typeof module !== "undefined" && module.exports) {
    module.exports = exported;
  } else {
    root.OOXMLDocx = exported;
  }
})(typeof window !== "undefined" ? window : globalThis);
