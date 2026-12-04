/**
 * md-parser.js
 * Parser Markdown + Homebrewery (PHB 5e Legacy & V3) -> OOXMLDocx.
 * Suporta conversão de arquivo único ou mesclagem de múltiplos arquivos em um único .docx,
 * com suporte a imagens locais (incluindo nomes com espaços/parênteses e .webp).
 */
(function (root) {
  "use strict";

  const OOXML =
    typeof module !== "undefined" && module.exports
      ? require("./ooxml-docx.js")
      : root.OOXMLDocx;

  const FONTE_NATIVA = "Manter fonte nativa";
  const FONTES_SANS = new Set(["Calibri", "Arial", "Segoe UI"]);

  const TAMANHOS_PAGINA = {
    A4: { label: "A4 (21,0 × 29,7 cm)", w: 21.0, h: 29.7 },
    Letter: { label: "Carta / Letter (21,6 × 27,9 cm)", w: 21.59, h: 27.94 },
    A5: { label: "A5 (14,8 × 21,0 cm)", w: 14.8, h: 21.0 },
    Legal: { label: "Ofício / Legal (21,6 × 35,6 cm)", w: 21.59, h: 35.56 },
  };

  const PRESET_PADRAO = {
    fonte: FONTE_NATIVA,
    tamanhoPagina: "A4",
    orientacao: "Retrato",
    margemSup: 2.3,
    margemInf: 2.3,
    margemEsq: 2.5,
    margemDir: 2.5,
    colunas: 1,
    estiloHomebrewery: false,
    incluirImagens: true,
    ignorarFrontmatter: true,
    justificarTexto: true,
    idioma: "pt-BR",
  };

  const PRESET_HOMEBREWERY = {
    fonte: FONTE_NATIVA,
    tamanhoPagina: "Letter",
    orientacao: "Retrato",
    margemSup: 1.0,
    margemInf: 1.5,
    margemEsq: 1.7,
    margemDir: 1.7,
    colunas: 2,
    estiloHomebrewery: true,
    incluirImagens: true,
    ignorarFrontmatter: true,
    justificarTexto: true,
    idioma: "pt-BR",
  };

  // Regexes de bloco
  const RE_HEADING = /^(#{1,6})\s+(.*?)\s*#*\s*$/;
  const RE_HR = /^\s*([-*_])(?:\s*\1){2,}\s*$/;
  const RE_FENCE = /^(\s*)(`{3,}|~{3,})\s*(.*)$/;
  const RE_UL = /^(\s*)([-*+])\s+(.*)$/;
  const RE_OL = /^(\s*)(\d+)[.)]\s+(.*)$/;
  const RE_TASK = /^\[([ xX])\]\s+(.*)$/;
  const RE_BQ = /^\s*>\s?(.*)$/;
  const RE_TABLE_SEP = /^\s*\|?\s*:?-{1,}:?\s*(\|\s*:?-{1,}:?\s*)+\|?\s*$/;
  const RE_PAGEBREAK = /^\s*(?:\\pagebreak|\\page|<!--\s*pagebreak\s*-->)\s*$/i;
  const RE_COLUMNBREAK = /^\s*(?:\\columnbreak|\\column)\s*$/i;
  const RE_ALERT = /^\[!(NOTE|TIP|IMPORTANT|WARNING|CAUTION)\]\s*$/i;
  const RE_HB_OPEN = /^\s*\{\{([^{}\n]*?)\s*$/;
  const RE_HB_INLINE = /^\s*\{\{([^{}\n]+)\}\}\s*$/;
  const RE_HB_CLOSE = /^\s*\}\}\s*$/;
  const RE_HB_VSPACE = /^\s*:{1,}\s*$/;
  const RE_HTML_IMG = /<img\b[^>]*?\bsrc\s*=\s*["']([^"']+)["'][^>]*?>/gi;
  const RE_HTML_STYLE = /<style\b[^>]*>[\s\S]*?<\/style>/gi;
  const RE_HTML_HB_META = /<div\b[^>]*class\s*=\s*["'][^"']*(?:pageNumber|footnote)[^"']*["'][^>]*>[\s\S]*?<\/div>/gi;

  // Regex inline — inclui suporte a caminhos de imagem com espaços e parênteses balanceados (ex.: "Cragmaw Hideout (Player).webp")
  const INLINE_RE =
    /\\([\\`*_{}\[\]()#+\-.!~|])|(`+)(.+?)\2|!\[([^\]]*)\]\(((?:[^()\\\n]|\([^()]*\))+?)(?:\s+"[^"]*")?\)|\[((?:[^\[\]]|\[[^\]]*\])+)\]\(([^)\s]+)(?:\s+"[^"]*")?\)|(\*\*\*|___)(?=\S)(.+?)(?<=\S)\8|(\*\*|__)(?=\S)(.+?)(?<=\S)\10|(~~)(?=\S)(.+?)(?<=\S)\12|(\*|_)(?=\S)(.+?)(?<=\S)\14|(<br\s*\/?>)/gi;

  const ALERT_STYLES = {
    NOTE: ["Nota", "1D6FA5", "EAF4FB"],
    TIP: ["Dica", "1D9E75", "E6F7F1"],
    IMPORTANT: ["Importante", "7C3AED", "F3EEFF"],
    WARNING: ["Aviso", "B45309", "FEF6E7"],
    CAUTION: ["Atenção", "DC2626", "FDECEC"],
  };

  function stripFrontmatter(texto) {
    const linhas = texto.split("\n");
    if (linhas.length >= 3 && linhas[0].trim() === "---") {
      for (let i = 1; i < linhas.length; i++) {
        const s = linhas[i].trim();
        if (s === "---" || s === "...") {
          return linhas.slice(i + 1).join("\n");
        }
      }
    }
    return texto;
  }

  function preprocHomebrewery(texto) {
    return texto
      .replace(RE_HTML_STYLE, "")
      .replace(RE_HTML_HB_META, "")
      .replace(RE_HTML_IMG, (_, src) => `![](${src})`);
  }

  function splitTableRow(linha) {
    let s = linha.trim();
    if (s.startsWith("|")) s = s.slice(1);
    if (s.endsWith("|")) s = s.slice(0, -1);
    return s.split(/(?<!\\)\|/).map((c) => c.replace(/\\\|/g, "|").trim());
  }

  function parseTableAlignments(sepLine) {
    return splitTableRow(sepLine).map((cel) => {
      const c = cel.trim();
      if (c.startsWith(":") && c.endsWith(":")) return "center";
      if (c.endsWith(":")) return "right";
      return "left";
    });
  }

  function makeTableBordersXml(mode, color = "CBD5E1", sz = 4) {
    if (mode === "none") {
      return (
        `<w:tblBorders>` +
        `<w:top w:val="none" w:sz="0" w:space="0" w:color="auto"/>` +
        `<w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/>` +
        `<w:bottom w:val="none" w:sz="0" w:space="0" w:color="auto"/>` +
        `<w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/>` +
        `<w:insideH w:val="none" w:sz="0" w:space="0" w:color="auto"/>` +
        `<w:insideV w:val="none" w:sz="0" w:space="0" w:color="auto"/>` +
        `</w:tblBorders>`
      );
    }
    if (mode === "hb") {
      return (
        `<w:tblBorders>` +
        `<w:top w:val="none" w:sz="0" w:space="0" w:color="auto"/>` +
        `<w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/>` +
        `<w:bottom w:val="single" w:sz="6" w:space="0" w:color="C9AD6A"/>` +
        `<w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/>` +
        `<w:insideH w:val="none" w:sz="0" w:space="0" w:color="auto"/>` +
        `<w:insideV w:val="none" w:sz="0" w:space="0" w:color="auto"/>` +
        `</w:tblBorders>`
      );
    }
    return (
      `<w:tblBorders>` +
      `<w:top w:val="single" w:sz="${sz}" w:space="0" w:color="${color}"/>` +
      `<w:left w:val="single" w:sz="${sz}" w:space="0" w:color="${color}"/>` +
      `<w:bottom w:val="single" w:sz="${sz}" w:space="0" w:color="${color}"/>` +
      `<w:right w:val="single" w:sz="${sz}" w:space="0" w:color="${color}"/>` +
      `<w:insideH w:val="single" w:sz="${sz}" w:space="0" w:color="${color}"/>` +
      `<w:insideV w:val="single" w:sz="${sz}" w:space="0" w:color="${color}"/>` +
      `</w:tblBorders>`
    );
  }

  function makeBoxBordersXml(bdrSpec) {
    const sides = ["top", "left", "bottom", "right"].map((lado) => {
      if (bdrSpec[lado]) {
        const [cor, sz] = bdrSpec[lado];
        return `<w:${lado} w:val="single" w:sz="${sz}" w:space="0" w:color="${cor}"/>`;
      }
      return `<w:${lado} w:val="none" w:sz="0" w:space="0" w:color="auto"/>`;
    });
    return `<w:tblBorders>${sides.join("")}</w:tblBorders>`;
  }

  class MarkdownDocxConverter {
    constructor(config = {}, opts = {}) {
      this.cfg = Object.assign({}, PRESET_PADRAO, config);
      this.hb = Boolean(this.cfg.estiloHomebrewery);
      this.fonte =
        !this.cfg.fonte || this.cfg.fonte === FONTE_NATIVA ? null : this.cfg.fonte;
      this.fonteSans =
        this.fonte && this.hb && !FONTES_SANS.has(this.fonte)
          ? "Calibri"
          : this.fonte;

      this.resolveImage = opts.resolveImage || null; // async (src, basePath) => { data, ext, widthPx, heightPx, name } | null
      this.onLog = opts.onLog || null;

      this.colunasAtivas = Number(this.cfg.colunas) === 2 ? 2 : 1;
      this.imagensInseridas = 0;
      this.avisos = 0;
      this._prevBlockType = null;
      this._ultimoParagrafo = null;
      this._emSpellList = false;
      this._currentBasePath = "";

      this.doc = new OOXML.DocxDocument(this._buildStyleConfig());
      this.doc.finalSection = this._sectionConfig(this.colunasAtivas, false);
    }

    _log(msg, tag = "normal") {
      if (this.onLog) this.onLog(msg, tag);
    }

    _espacoColunasCm(numCols = null) {
      const cols = numCols === null ? this.colunasAtivas : numCols;
      if (cols >= 4) return 0.5;
      if (this.hb && cols === 2) return 1.0;
      return 0.8;
    }

    _sectionConfig(numCols, continuous = false) {
      const pag = TAMANHOS_PAGINA[this.cfg.tamanhoPagina] || TAMANHOS_PAGINA.A4;
      return {
        pageWidthCm: pag.w,
        pageHeightCm: pag.h,
        landscape: this.cfg.orientacao === "Paisagem",
        margins: {
          top: Number(this.cfg.margemSup) || 2.0,
          bottom: Number(this.cfg.margemInf) || 2.0,
          left: Number(this.cfg.margemEsq) || 2.0,
          right: Number(this.cfg.margemDir) || 2.0,
        },
        numCols,
        colSpaceCm: this._espacoColunasCm(numCols),
        continuous,
      };
    }

    _larguraColunaCm() {
      const pag = TAMANHOS_PAGINA[this.cfg.tamanhoPagina] || TAMANHOS_PAGINA.A4;
      const largPag = this.cfg.orientacao === "Paisagem" ? pag.h : pag.w;
      let util = largPag - Number(this.cfg.margemEsq) - Number(this.cfg.margemDir);
      if (this.colunasAtivas >= 2) {
        const gap = this._espacoColunasCm(this.colunasAtivas);
        util = (util - gap * (this.colunasAtivas - 1)) / this.colunasAtivas;
      }
      return Math.max(3.0, util);
    }

    _buildStyleConfig() {
      const cols = Number(this.cfg.colunas) === 2 ? 2 : 1;
      const normalSizePt = this.hb ? (cols === 2 ? 9.0 : 10.0) : (cols === 1 ? 11.0 : 10.0);
      const headings = {};
      if (this.hb) {
        const sizes = { 1: 28, 2: 20, 3: 15, 4: 13, 5: 12, 6: 10 };
        const colors = { 1: "58180D", 2: "58180D", 3: "58180D", 4: "58180D", 5: "1C1917", 6: "58180D" };
        for (let lvl = 1; lvl <= 6; lvl++) {
          headings[lvl] = {
            sizePt: sizes[lvl],
            color: colors[lvl],
            fontName: lvl === 5 ? this.fonteSans : this.fonte,
            smallCaps: lvl === 5,
            spaceBeforePt: 8,
            spaceAfterPt: lvl === 4 ? 0 : 3,
          };
        }
      } else {
        const sizes = { 1: 20, 2: 16, 3: 13.5, 4: 12, 5: 11, 6: 10.5 };
        const colors = { 1: "111827", 2: "1F2937", 3: "374151", 4: "374151", 5: "4B5563", 6: "6B7280" };
        for (let lvl = 1; lvl <= 6; lvl++) {
          headings[lvl] = {
            sizePt: sizes[lvl],
            color: colors[lvl],
            fontName: this.fonte,
            smallCaps: false,
            spaceBeforePt: lvl <= 2 ? 14 : 10,
            spaceAfterPt: 4,
          };
        }
      }

      return {
        lang: this.cfg.idioma || "pt-BR",
        fontName: this.fonte,
        justify: Boolean(this.cfg.justificarTexto),
        normalSizePt,
        normalColor: this.hb ? "1C1917" : "1F2328",
        normalSpaceAfterPt: this.hb ? 5 : 6,
        normalLineSpacing: this.hb ? 1.27 : 1.15,
        headings,
      };
    }

    async _executarEmColunas(numCols, asyncFn) {
      const colsAnt = this.colunasAtivas;
      if (colsAnt === numCols) {
        await asyncFn();
        return;
      }
      // Fecha a seção anterior (se já houver conteúdo e ainda não terminou com sectPr)
      const ultimoBloco = this.doc.blocks.length > 0 ? this.doc.blocks[this.doc.blocks.length - 1] : null;
      if (ultimoBloco && !ultimoBloco.sectPrXml) {
        this.doc.addSectionBreak(this._sectionConfig(colsAnt, true));
      }
      this.colunasAtivas = numCols;
      this.doc.finalSection = this._sectionConfig(numCols, true);
      try {
        await asyncFn();
      } finally {
        this.doc.addSectionBreak(this._sectionConfig(numCols, true));
        this.colunasAtivas = colsAnt;
        this.doc.finalSection = this._sectionConfig(colsAnt, true);
      }
    }

    _addStyledRun(p, texto, opts = {}) {
      if (opts.code) {
        const basePt = opts.fontSize || (this.hb ? 9.0 : 11.0);
        p.addRun(texto, {
          fontName: "Consolas",
          fontSize: Math.max(8.0, basePt - 1),
          color: "B91C1C",
          shading: "F3F4F6",
          bold: opts.bold,
          italic: opts.italic,
          strike: opts.strike,
        });
      } else {
        p.addRun(texto, {
          fontName: opts.fontName !== undefined ? opts.fontName : this.fonte,
          fontSize: opts.fontSize || null,
          color: opts.color || null,
          bold: opts.bold,
          italic: opts.italic,
          strike: opts.strike,
          underline: opts.underline,
        });
      }
    }

    async _renderImage(p, alt, src) {
      const srcClean = src.trim().replace(/^<|>$/g, "").replace(/%20/g, " ");
      if (!this.cfg.incluirImagens || /^(https?:|data:)/i.test(srcClean)) {
        this._addStyledRun(p, `[Imagem: ${alt || srcClean}]`, { italic: true, color: "6B7280" });
        return;
      }

      if (this.resolveImage) {
        try {
          const img = await this.resolveImage(srcClean, this._currentBasePath);
          if (img && img.data) {
            const maxCm = Math.max(2.8, this._larguraColunaCm() - 0.2);
            const wPx = img.widthPx || 600;
            const hPx = img.heightPx || 400;
            const natWidthCm = (wPx / 96) * 2.54;
            const finalW = Math.min(natWidthCm, maxCm);
            const finalH = finalW * (hPx / Math.max(1, wPx));
            p.addImage(img, finalW, finalH);
            this.imagensInseridas += 1;
            return;
          }
        } catch (err) {
          this.avisos += 1;
          this._log(`    ↷ Erro ao processar imagem (${srcClean}): ${err.message || err}`, "aviso");
        }
      }

      this.avisos += 1;
      this._log(`    ↷ Imagem local não encontrada: ${srcClean}`, "aviso");
      this._addStyledRun(p, `[Imagem: ${alt || srcClean}]`, { italic: true, color: "6B7280" });
    }

    async _renderInline(p, texto, opts = {}) {
      const re = new RegExp(INLINE_RE.source, "gi");
      let pos = 0;
      let m;
      while ((m = re.exec(texto)) !== null) {
        if (m.index > pos) {
          this._addStyledRun(p, texto.slice(pos, m.index), opts);
        }

        if (m[1] !== undefined) {
          // escape
          this._addStyledRun(p, m[1], opts);
        } else if (m[3] !== undefined) {
          // code
          this._addStyledRun(p, m[3], Object.assign({}, opts, { code: true }));
        } else if (m[5] !== undefined) {
          // image
          await this._renderImage(p, m[4] || "", m[5]);
        } else if (m[7] !== undefined) {
          // link
          const linkTxt = m[6];
          const url = m[7].trim();
          if (/^(https?:\/\/|mailto:)/i.test(url)) {
            p.addHyperlink(linkTxt, url, {
              fontName: opts.fontName !== undefined ? opts.fontName : this.fonte,
              fontSize: opts.fontSize || (this.hb ? 9.0 : 11.0),
              bold: opts.bold,
              italic: opts.italic,
            });
          } else {
            this._addStyledRun(p, linkTxt, Object.assign({}, opts, { color: "0563C1", underline: true }));
          }
        } else if (m[9] !== undefined) {
          // bold + italic
          await this._renderInline(p, m[9], Object.assign({}, opts, { bold: true, italic: true }));
        } else if (m[11] !== undefined) {
          // bold
          await this._renderInline(p, m[11], Object.assign({}, opts, { bold: true }));
        } else if (m[13] !== undefined) {
          // strike
          await this._renderInline(p, m[13], Object.assign({}, opts, { strike: true }));
        } else if (m[15] !== undefined) {
          // italic
          await this._renderInline(p, m[15], Object.assign({}, opts, { italic: true }));
        } else if (m[16] !== undefined) {
          // <br>
          p.addBreak();
        }

        pos = re.lastIndex;
      }

      if (pos < texto.length) {
        this._addStyledRun(p, texto.slice(pos), opts);
      }
    }

    _addSpacerAfterTable() {
      this.doc.addParagraph({
        spaceBeforePt: 0,
        spaceAfterPt: 2,
        lineSpacingExactPt: 4,
      });
    }

    _addCodeBlock(linhasCodigo, linguagem = "") {
      if (linguagem) {
        const pLang = this.doc.addParagraph({
          alignment: "left",
          spaceBeforePt: 5,
          spaceAfterPt: 0,
          leftIndentCm: 0.25,
        });
        pLang.addRun(linguagem.trim(), {
          fontName: "Consolas",
          fontSize: 8.5,
          bold: true,
          color: "6B7280",
        });
      }

      const p = this.doc.addParagraph({
        alignment: "left",
        spaceBeforePt: linguagem ? 2 : 5,
        spaceAfterPt: 6,
        leftIndentCm: 0.25,
        rightIndentCm: 0.25,
        lineSpacing: 1.05,
        shading: "F4F5F7",
        borders: { all: ["D1D5DB", 4] },
      });

      const sz = this.colunasAtivas >= 2 ? 8.5 : 9.5;
      linhasCodigo.forEach((ln, idx) => {
        if (idx > 0) p.addBreak();
        p.addRun(ln, { fontName: "Consolas", fontSize: sz, color: "1F2937" });
      });
    }

    async _addBlockquote(linhasBq) {
      if (this.hb) {
        await this._addCaixaHomebrewery(linhasBq, "note");
        return;
      }

      let bordaCor = "1D9E75";
      let fundoCor = "F4F7F6";
      let tituloAlerta = null;
      let resto = linhasBq.slice();

      if (resto.length) {
        const mAlert = RE_ALERT.exec(resto[0].trim());
        if (mAlert) {
          const chave = mAlert[1].toUpperCase();
          [tituloAlerta, bordaCor, fundoCor] = ALERT_STYLES[chave];
          resto = resto.slice(1);
        }
      }

      const p = this.doc.addParagraph({
        leftIndentCm: 0.75,
        rightIndentCm: 0.35,
        spaceBeforePt: 4,
        spaceAfterPt: 8,
        shading: fundoCor,
        borders: { left: [bordaCor, 18] },
      });

      if (tituloAlerta) {
        p.addRun(tituloAlerta, {
          fontName: this.fonte,
          fontSize: 10.5,
          bold: true,
          color: bordaCor,
        });
        if (resto.length) p.addBreak();
      }

      const conteudo = resto.join("\n").trim();
      if (conteudo) {
        const partes = conteudo.split("\n");
        for (let idx = 0; idx < partes.length; idx++) {
          if (idx > 0) p.addBreak();
          await this._renderInline(p, partes[idx], {
            italic: tituloAlerta === null,
            color: "374151",
          });
        }
      }
    }

    async _addCaixaHomebrewery(linhasBloco, tipo = "note") {
      const estilos = {
        note: {
          bg: "E0E5C1",
          bdr: { top: ["222222", 10], bottom: ["222222", 10] },
          txt: "1C1917",
        },
        descriptive: {
          bg: "FAF7EA",
          bdr: { left: ["C9AD6A", 12], right: ["C9AD6A", 12] },
          txt: "1C1917",
        },
        monster: {
          bg: "FDF1DC",
          bdr: { top: ["58180D", 16], bottom: ["58180D", 16] },
          txt: "1C1917",
        },
        classTable: {
          bg: "FFFFFF",
          bdr: {
            top: ["C9AD6A", 12],
            bottom: ["C9AD6A", 12],
            left: ["C9AD6A", 12],
            right: ["C9AD6A", 12],
          },
          txt: "1C1917",
        },
      };
      const st = estilos[tipo] || estilos.note;
      const largCaixaCm = this._larguraColunaCm();

      const tbl = this.doc.addTable({
        numCols: 1,
        widthCm: largCaixaCm,
        fixed: true,
        indentDxa: 140,
        bordersXml: makeBoxBordersXml(st.bdr),
      });
      const row = tbl.addRow({
        shading: st.bg,
        margins: { top: 110, bottom: 110, left: 140, right: 140 },
        cantSplit: false,
      });
      const cell = row.cells[0];

      const linhasNorm = linhasBloco.map((ln) => {
        const s = ln.trim();
        const mBq = RE_BQ.exec(s);
        return mBq ? mBq[1].trim() : s;
      });

      let ultimoP = null;
      let aposHr = false;
      const corPhb = "58180D";
      const tamTxt = this.colunasAtivas === 2 ? 9.0 : 10.0;
      const fonteBox = this.fonteSans;

      let idx = 0;
      while (idx < linhasNorm.length) {
        const lnS = linhasNorm[idx];
        if (!lnS) {
          idx += 1;
          continue;
        }

        // Tabela Markdown interna (atributos de monstro ou classTable)
        if (lnS.includes("|") && idx + 1 < linhasNorm.length && RE_TABLE_SEP.test(linhasNorm[idx + 1])) {
          const headerLine = lnS;
          const sepLine = linhasNorm[idx + 1];
          idx += 2;
          const bodyLines = [];
          while (idx < linhasNorm.length && linhasNorm[idx] && linhasNorm[idx].includes("|")) {
            bodyLines.push(linhasNorm[idx]);
            idx += 1;
          }
          const largInterna = Math.max(2.5, largCaixaCm - 0.55);
          await this._addTable(headerLine, sepLine, bodyLines, {
            container: cell,
            widthCm: largInterna,
            transparente: tipo === "monster",
            corTexto: tipo === "monster" ? corPhb : null,
          });
          aposHr = false;
          ultimoP = null;
          continue;
        }

        if (RE_HR.test(lnS)) {
          const pHr = cell.addParagraph({
            spaceBeforePt: 2,
            spaceAfterPt: 3,
            lineSpacingExactPt: 4,
            borders: { bottom: [tipo === "monster" ? "9C2B1B" : "C9AD6A", tipo === "monster" ? 12 : 8] },
          });
          ultimoP = pHr;
          aposHr = true;
          idx += 1;
          continue;
        }

        const mH = RE_HEADING.exec(lnS);
        if (mH) {
          const nivel = mH[1].length;
          const titTam =
            tipo === "monster"
              ? { 1: 18.0, 2: 16.0, 3: 12.0, 4: 11.0, 5: 10.0 }[nivel] || 10.0
              : { 1: 16.0, 2: 14.0, 3: 12.0, 4: 11.0, 5: 11.0 }[nivel] || 10.0;
          const pH = cell.addParagraph({
            alignment: "left",
            spaceBeforePt: 0,
            spaceAfterPt: 3,
            lineSpacing: 1.1,
            keepNext: true,
            borders: tipo === "monster" && nivel === 3 ? { bottom: ["58180D", 6] } : null,
          });
          await this._renderInline(pH, mH[2].trim(), {
            bold: !(tipo === "monster" && nivel === 3),
            fontSize: titTam,
            color: tipo === "classTable" && nivel === 5 ? st.txt : corPhb,
            fontName: tipo === "monster" && nivel >= 3 ? fonteBox : this.fonte,
          });
          ultimoP = pH;
          aposHr = false;
          idx += 1;
          continue;
        }

        const mUl = RE_UL.exec(lnS);
        if (mUl) {
          if (tipo === "monster" && aposHr) {
            const pUl = cell.addParagraph({
              spaceBeforePt: 0,
              spaceAfterPt: 1.5,
              lineSpacing: 1.1,
              leftIndentCm: 0.32,
              firstLineIndentCm: -0.32,
            });
            await this._renderInline(pUl, mUl[3], {
              fontSize: tamTxt,
              color: corPhb,
              fontName: fonteBox,
            });
            ultimoP = pUl;
          } else {
            const pUl = cell.addParagraph({
              spaceBeforePt: 0,
              spaceAfterPt: 3,
              lineSpacing: 1.1,
            });
            this._addStyledRun(pUl, "• ", { bold: true, fontSize: tamTxt, color: st.txt, fontName: fonteBox });
            await this._renderInline(pUl, mUl[3], { fontSize: tamTxt, color: st.txt, fontName: fonteBox });
            ultimoP = pUl;
          }
          idx += 1;
          continue;
        }

        const pTxt = cell.addParagraph({
          spaceBeforePt: 0,
          spaceAfterPt: 3,
          lineSpacing: tipo === "descriptive" ? 1.15 : 1.1,
        });
        await this._renderInline(pTxt, lnS, { fontSize: tamTxt, color: st.txt, fontName: fonteBox });
        ultimoP = pTxt;
        aposHr = false;
        idx += 1;
      }

      if (ultimoP) ultimoP.spaceAfterPt = 0;
      this._addSpacerAfterTable();
    }

    async _addTable(headerLine, sepLine, bodyLines, opts = {}) {
      const headers = splitTableRow(headerLine);
      const alinhamentos = parseTableAlignments(sepLine);
      const linhasDados = bodyLines.map(splitTableRow);
      const numCols = Math.max(
        headers.length,
        alinhamentos.length,
        linhasDados.reduce((acc, r) => Math.max(acc, r.length), 0)
      );
      if (numCols === 0) return;

      const container = opts.container || null;
      const transparente = Boolean(opts.transparente);
      const corTexto = opts.corTexto || null;
      const largura = opts.widthCm || this._larguraColunaCm();
      const padLr = transparente ? 40 : 80;
      const alvo = container || this.doc;

      const bordersXml = transparente
        ? makeTableBordersXml("none")
        : makeTableBordersXml(this.hb ? "hb" : "grid", "CBD5E1", 4);

      const tabela = alvo.addTable({
        numCols,
        widthCm: largura,
        fixed: transparente,
        indentDxa: padLr,
        bordersXml,
      });

      const tamCel = this.hb ? (this.colunasAtivas >= 2 ? 9.0 : 10.0) : 10.0;
      const corHdrBg = this.hb || transparente ? null : "E1F5EE";
      const corHdrTxt = corTexto || (this.hb ? "58180D" : "0F6E56");
      const corZebra = this.hb ? "E0E5C1" : "F9FAFB";
      const fonteTab = this.hb ? this.fonteSans : this.fonte;

      // Cabeçalho
      const hdrRow = tabela.addRow({
        shading: corHdrBg,
        margins: { top: this.hb ? 55 : 90, bottom: this.hb ? 55 : 90, left: padLr, right: padLr },
        isHeader: container === null,
        cantSplit: true,
      });
      for (let c = 0; c < numCols; c++) {
        const p = hdrRow.cells[c].addParagraph({
          alignment: c < alinhamentos.length ? alinhamentos[c] : "left",
          spaceBeforePt: 0,
          spaceAfterPt: 0,
        });
        await this._renderInline(p, headers[c] || "", {
          bold: true,
          fontSize: tamCel,
          color: corHdrTxt,
          fontName: fonteTab,
        });
      }

      // Corpo
      for (let rIdx = 0; rIdx < linhasDados.length; rIdx++) {
        const rowVals = linhasDados[rIdx];
        const aplicarZebra = !transparente && (this.hb ? (rIdx + 1) % 2 === 1 : (rIdx + 1) % 2 === 0);
        const bodyRow = tabela.addRow({
          shading: aplicarZebra ? corZebra : null,
          margins: { top: this.hb ? 45 : 70, bottom: this.hb ? 45 : 70, left: padLr, right: padLr },
          cantSplit: true,
        });
        for (let c = 0; c < numCols; c++) {
          const p = bodyRow.cells[c].addParagraph({
            alignment: c < alinhamentos.length ? alinhamentos[c] : "left",
            spaceBeforePt: 0,
            spaceAfterPt: 0,
          });
          await this._renderInline(p, rowVals[c] || "", {
            fontSize: tamCel,
            color: corTexto,
            fontName: fonteTab,
          });
        }
      }

      if (!container) this._addSpacerAfterTable();
    }

    _addHorizontalRule() {
      this.doc.addParagraph({
        spaceBeforePt: 4,
        spaceAfterPt: 6,
        borders: { bottom: [this.hb ? "C9AD6A" : "CCCCCC", this.hb ? 8 : 6] },
      });
    }

    async _addListItem(texto, { ordered = false, indentSpaces = 0, semMarcador = false } = {}) {
      const nivel = Math.min(Math.floor(indentSpaces / 2), 4);

      if (semMarcador) {
        const p = this.doc.addParagraph({
          leftIndentCm: 0.35 + nivel * 0.35,
          firstLineIndentCm: -0.35,
          spaceBeforePt: 0,
          spaceAfterPt: this.hb ? 1.5 : 2,
          keepLines: true,
        });
        await this._renderInline(p, texto, {
          fontSize: this._emSpellList ? 8.5 : null,
          fontName: this._emSpellList ? this.fonteSans : undefined,
        });
        return;
      }

      const mTask = !ordered ? RE_TASK.exec(texto) : null;
      if (mTask) {
        const marcado = mTask[1].toLowerCase() === "x";
        const p = this.doc.addParagraph({
          leftIndentCm: 0.55 + nivel * 0.55,
          spaceAfterPt: this.hb ? 2 : 3,
          keepLines: true,
        });
        p.addRun(marcado ? "☑  " : "☐  ", {
          fontName: "Segoe UI Symbol",
          fontSize: this.hb ? 10 : 11,
          color: marcado ? "1D9E75" : "6B7280",
        });
        await this._renderInline(p, mTask[2]);
        return;
      }

      const p = this.doc.addParagraph({
        numPr: { numId: ordered ? 2 : 1, ilvl: nivel },
        spaceAfterPt: this.hb ? 2 : 3,
        keepLines: true,
      });
      await this._renderInline(p, texto);
    }

    _proxNaoVazio(linhas, idx) {
      while (idx < linhas.length && !linhas[idx].trim()) idx += 1;
      return idx < linhas.length ? idx : null;
    }

    _coletarBlockquote(linhas, idx) {
      const bq = [];
      while (idx < linhas.length) {
        const m = RE_BQ.exec(linhas[idx]);
        if (!m) break;
        bq.push(m[1]);
        idx += 1;
      }
      return [bq, idx];
    }

    async _processarBlocoLinhas(linhas) {
      const n = linhas.length;
      let i = 0;

      while (i < n) {
        const linha = linhas[i];
        if (!linha.trim()) {
          i += 1;
          continue;
        }

        if (RE_PAGEBREAK.test(linha)) {
          this.doc.addPageBreak();
          this._prevBlockType = "break";
          this._ultimoParagrafo = null;
          i += 1;
          continue;
        }

        if (RE_COLUMNBREAK.test(linha)) {
          const pCol = this.doc.addParagraph({ spaceBeforePt: 0, spaceAfterPt: 0 });
          pCol.addBreak("column");
          this._prevBlockType = "break";
          this._ultimoParagrafo = null;
          i += 1;
          continue;
        }

        if (this.hb && RE_HB_VSPACE.test(linha)) {
          this.doc.addParagraph({
            spaceBeforePt: 0,
            spaceAfterPt: 4 * linha.trim().length,
            lineSpacingExactPt: 4,
          });
          this._prevBlockType = "space";
          this._ultimoParagrafo = null;
          i += 1;
          continue;
        }

        if (this.hb && RE_HB_INLINE.test(linha)) {
          const dir = RE_HB_INLINE.exec(linha)[1].trim().toLowerCase();
          if (["pagenumber", "footnote", "watercolor", "artist"].some((k) => dir.includes(k))) {
            i += 1;
            continue;
          }
        }

        // Blocos V3 {{...}}
        if (this.hb && RE_HB_OPEN.test(linha)) {
          const classes = RE_HB_OPEN.exec(linha)[1].trim().toLowerCase();
          i += 1;
          let prof = 1;
          const blocoHb = [];
          while (i < n && prof > 0) {
            if (RE_HB_OPEN.test(linhas[i])) {
              prof += 1;
              blocoHb.push(linhas[i]);
            } else if (RE_HB_CLOSE.test(linhas[i])) {
              prof -= 1;
              if (prof > 0) blocoHb.push(linhas[i]);
            } else {
              blocoHb.push(linhas[i]);
            }
            i += 1;
          }

          const ehWide = classes.includes("wide");
          if (classes.includes("pagenumber") || classes.includes("footnote")) {
            // ignorar
          } else if (classes.includes("spelllist")) {
            await this._executarEmColunas(4, async () => {
              const ant = this._emSpellList;
              this._emSpellList = true;
              try {
                await this._processarBlocoLinhas(blocoHb);
              } finally {
                this._emSpellList = ant;
              }
            });
            this._prevBlockType = "box";
            this._ultimoParagrafo = null;
          } else if (classes.includes("classtable")) {
            if (ehWide) {
              await this._executarEmColunas(1, () => this._addCaixaHomebrewery(blocoHb, "classTable"));
            } else {
              await this._addCaixaHomebrewery(blocoHb, "classTable");
            }
            this._prevBlockType = "table";
            this._ultimoParagrafo = null;
          } else if (classes.includes("monster")) {
            if (ehWide) {
              await this._executarEmColunas(1, () => this._addCaixaHomebrewery(blocoHb, "monster"));
            } else {
              await this._addCaixaHomebrewery(blocoHb, "monster");
            }
            this._prevBlockType = "box";
            this._ultimoParagrafo = null;
          } else if (classes.includes("descriptive")) {
            await this._addCaixaHomebrewery(blocoHb, "descriptive");
            this._prevBlockType = "box";
            this._ultimoParagrafo = null;
          } else if (classes.includes("note")) {
            await this._addCaixaHomebrewery(blocoHb, "note");
            this._prevBlockType = "box";
            this._ultimoParagrafo = null;
          } else if (ehWide) {
            await this._executarEmColunas(1, () => this._processarBlocoLinhas(blocoHb));
            this._prevBlockType = "box";
            this._ultimoParagrafo = null;
          } else {
            await this._processarBlocoLinhas(blocoHb);
          }
          continue;
        }

        // Bloco de código cercado
        const mFence = RE_FENCE.exec(linha);
        if (mFence) {
          const marcador = mFence[2];
          const ch = marcador[0];
          const tam = marcador.length;
          const lang = mFence[3].trim();
          const closeRe = new RegExp(`^\\s*${ch === "~" ? "~" : "`"}{${tam},}\\s*$`);
          i += 1;
          const bloco = [];
          while (i < n) {
            if (closeRe.test(linhas[i])) {
              i += 1;
              break;
            }
            bloco.push(linhas[i]);
            i += 1;
          }
          this._addCodeBlock(bloco, lang);
          this._prevBlockType = "code";
          this._ultimoParagrafo = null;
          continue;
        }

        // Títulos
        const mH = RE_HEADING.exec(linha);
        if (mH) {
          const nivel = mH[1].length;
          const textoH = mH[2].trim();
          const renderH = async () => {
            const pH = this.doc.addParagraph({
              style: `Heading${nivel}`,
              borders: this.hb && nivel === 3 ? { bottom: ["C9AD6A", 8] } : null,
            });
            await this._renderInline(pH, textoH, {
              fontName: this.hb && nivel === 5 ? this.fonteSans : undefined,
            });
          };
          if (this.hb && nivel === 1 && this.colunasAtivas >= 2) {
            await this._executarEmColunas(1, renderH);
          } else {
            await renderH();
          }
          this._prevBlockType = `h${nivel}`;
          this._ultimoParagrafo = null;
          i += 1;
          continue;
        }

        // HR + padrões Legacy do Homebrewery
        if (RE_HR.test(linha)) {
          if (this.hb) {
            const p1 = this._proxNaoVazio(linhas, i + 1);
            if (p1 !== null) {
              if (RE_HR.test(linhas[p1])) {
                const p2 = this._proxNaoVazio(linhas, p1 + 1);
                if (p2 !== null && RE_BQ.test(linhas[p2])) {
                  const [bqLines, nextI] = this._coletarBlockquote(linhas, p2);
                  i = nextI;
                  await this._executarEmColunas(1, () => this._addCaixaHomebrewery(bqLines, "monster"));
                  this._prevBlockType = "box";
                  this._ultimoParagrafo = null;
                  continue;
                }
              }
              if (RE_BQ.test(linhas[p1])) {
                const [bqLines, nextI] = this._coletarBlockquote(linhas, p1);
                i = nextI;
                await this._addCaixaHomebrewery(bqLines, "monster");
                this._prevBlockType = "box";
                this._ultimoParagrafo = null;
                continue;
              }
              if (RE_UL.test(linhas[p1])) {
                i = p1;
                while (i < n) {
                  const mU = RE_UL.exec(linhas[i]);
                  if (!mU) break;
                  const indent = mU[1].replace(/\t/g, "    ").length;
                  await this._addListItem(mU[3], { ordered: false, indentSpaces: indent, semMarcador: true });
                  i += 1;
                }
                this._prevBlockType = "ul";
                this._ultimoParagrafo = null;
                continue;
              }
              if (linhas[p1].includes("|") && p1 + 1 < n && RE_TABLE_SEP.test(linhas[p1 + 1])) {
                const tabLinhas = [linhas[p1], linhas[p1 + 1]];
                i = p1 + 2;
                while (i < n && linhas[i].trim() && linhas[i].includes("|")) {
                  tabLinhas.push(linhas[i]);
                  i += 1;
                }
                if (this._prevBlockType === "h5") {
                  await this._executarEmColunas(1, () => this._addCaixaHomebrewery(tabLinhas, "classTable"));
                } else {
                  await this._addCaixaHomebrewery(tabLinhas, "classTable");
                }
                this._prevBlockType = "table";
                this._ultimoParagrafo = null;
                continue;
              }
            }
          }
          this._addHorizontalRule();
          this._prevBlockType = "hr";
          this._ultimoParagrafo = null;
          i += 1;
          continue;
        }

        // Tabela GFM
        if (linha.includes("|") && i + 1 < n && RE_TABLE_SEP.test(linhas[i + 1])) {
          const headerLine = linha;
          const sepLine = linhas[i + 1];
          i += 2;
          const bodyLines = [];
          while (i < n && linhas[i].trim() && linhas[i].includes("|")) {
            bodyLines.push(linhas[i]);
            i += 1;
          }
          await this._addTable(headerLine, sepLine, bodyLines);
          this._prevBlockType = "table";
          this._ultimoParagrafo = null;
          continue;
        }

        // Blockquote / Nota
        if (RE_BQ.test(linha)) {
          const [bqLines, nextI] = this._coletarBlockquote(linhas, i);
          i = nextI;
          await this._addBlockquote(bqLines);
          this._prevBlockType = "box";
          this._ultimoParagrafo = null;
          continue;
        }

        // Lista não ordenada
        const mUl = RE_UL.exec(linha);
        if (mUl) {
          const indent = mUl[1].replace(/\t/g, "    ").length;
          await this._addListItem(mUl[3], {
            ordered: false,
            indentSpaces: indent,
            semMarcador: this._emSpellList,
          });
          this._prevBlockType = "ul";
          this._ultimoParagrafo = null;
          i += 1;
          continue;
        }

        // Lista ordenada
        const mOl = RE_OL.exec(linha);
        if (mOl) {
          const indent = mOl[1].replace(/\t/g, "    ").length;
          await this._addListItem(mOl[3], { ordered: true, indentSpaces: indent });
          this._prevBlockType = "ol";
          this._ultimoParagrafo = null;
          i += 1;
          continue;
        }

        // Parágrafo normal
        const parLinhas = [linha];
        i += 1;
        while (i < n) {
          const prox = linhas[i];
          if (
            !prox.trim() ||
            RE_HEADING.test(prox) ||
            RE_FENCE.test(prox) ||
            RE_HR.test(prox) ||
            RE_BQ.test(prox) ||
            RE_UL.test(prox) ||
            RE_OL.test(prox) ||
            RE_PAGEBREAK.test(prox) ||
            RE_COLUMNBREAK.test(prox) ||
            (this.hb &&
              (RE_HB_OPEN.test(prox) ||
                RE_HB_CLOSE.test(prox) ||
                RE_HB_INLINE.test(prox) ||
                RE_HB_VSPACE.test(prox))) ||
            (prox.includes("|") && i + 1 < n && RE_TABLE_SEP.test(linhas[i + 1]))
          ) {
            break;
          }
          parLinhas.push(prox);
          i += 1;
        }

        const p = this.doc.addParagraph();
        const linhaUnica = parLinhas.length === 1 ? parLinhas[0].trim() : "";
        const ehSubtituloNegrito =
          linhaUnica.length > 0 &&
          linhaUnica.length <= 70 &&
          /^\*\*[^*]+\*\*$/.test(linhaUnica);

        if (ehSubtituloNegrito) {
          p.keepNext = true;
          p.spaceBeforePt = this.hb ? 4 : 6;
          p.spaceAfterPt = this.hb ? 2 : 3;
        } else if (this.hb && ["p", "ul", "ol", "table"].includes(this._prevBlockType)) {
          p.firstLineIndentCm = 0.32;
          if (this._prevBlockType === "p" && this._ultimoParagrafo) {
            this._ultimoParagrafo.spaceAfterPt = 0;
          }
        }

        for (let idxL = 0; idxL < parLinhas.length; idxL++) {
          const pl = parLinhas[idxL];
          const limpo = pl.endsWith("\\") ? pl.slice(0, -1) : pl.trimEnd();
          if (idxL > 0) {
            const prev = parLinhas[idxL - 1];
            if (prev.endsWith("  ") || prev.endsWith("\\")) {
              p.addBreak();
            } else {
              p.addRun(" ");
            }
          }
          await this._renderInline(p, idxL > 0 ? limpo.trimStart() : limpo);
        }

        this._prevBlockType = ehSubtituloNegrito ? "h4" : "p";
        this._ultimoParagrafo = ehSubtituloNegrito ? null : p;
      }
    }

    addToc(titulo = "Sumário") {
      this.doc.addToc(titulo, this._sectionConfig(1, false));
      this._prevBlockType = "break";
      this._ultimoParagrafo = null;
    }

    async appendMarkdown(textoMd, { basePath = "", pageBreakBefore = false } = {}) {
      this._currentBasePath = basePath || "";
      let texto = String(textoMd || "")
        .replace(/^\uFEFF/, "")
        .replace(/\r\n/g, "\n")
        .replace(/\r/g, "\n");

      if (this.cfg.ignorarFrontmatter) {
        texto = stripFrontmatter(texto);
      }
      if (this.hb) {
        texto = preprocHomebrewery(texto);
      }

      const linhas = texto.split("\n");
      if (pageBreakBefore && this.doc.blocks.length > 0) {
        // Se já houver um sectPr de quebra de página (ex.: logo após Sumário), não duplica
        const ultimoBloco = this.doc.blocks[this.doc.blocks.length - 1];
        const jaTemQuebraSecao = Boolean(ultimoBloco && ultimoBloco.sectPrXml);
        if (!jaTemQuebraSecao) {
          const p0 = this._proxNaoVazio(linhas, 0);
          const comecaComH1Full =
            this.hb && this.colunasAtivas >= 2 && p0 !== null && /^#\s+/.test(linhas[p0]);
          if (comecaComH1Full) {
            // Fecha a seção atual com quebra de página (nextPage) em vez de <w:br/> + continuous
            this.doc.addSectionBreak(this._sectionConfig(this.colunasAtivas, false));
          } else {
            this.doc.addPageBreak();
          }
        }
        this._prevBlockType = "break";
        this._ultimoParagrafo = null;
      }

      await this._processarBlocoLinhas(linhas);
    }

    async generate(JSZipCtor, outputType = "blob") {
      return this.doc.generate(JSZipCtor, outputType);
    }
  }

  const exported = {
    FONTE_NATIVA,
    TAMANHOS_PAGINA,
    PRESET_PADRAO,
    PRESET_HOMEBREWERY,
    MarkdownDocxConverter,
  };

  if (typeof module !== "undefined" && module.exports) {
    module.exports = exported;
  } else {
    root.MDParser = exported;
  }
})(typeof window !== "undefined" ? window : globalThis);
