/**
 * app.js
 * Controlador da interface web (GitHub Pages) para o Conversor Markdown → DOCX.
 */
(function () {
  "use strict";

  const STORAGE_KEY = "conversor_md_docx_cfg_v1";
  const IMG_EXTS = new Set(["png", "jpg", "jpeg", "gif", "bmp", "webp"]);
  const MD_EXTS = new Set(["md", "markdown"]);

  const { PRESET_PADRAO, PRESET_HOMEBREWERY, MarkdownDocxConverter } = window.MDParser;

  // Estado da aplicação
  const state = {
    mdFiles: [], // [{ id, file, name, relPath, dirPath, size }]
    imageMap: new Map(), // normalizedPath -> File
    imageByName: new Map(), // lowercase filename -> File
    imageCache: new Map(), // File -> { data: Uint8Array, ext, widthPx, heightPx, name }
    dragSrcIndex: null,
    converting: false,
  };

  // Referências DOM
  const $ = (id) => document.getElementById(id);
  const els = {
    btnPresetPadrao: $("btnPresetPadrao"),
    btnPresetPhb: $("btnPresetPhb"),
    dropzone: $("dropzone"),
    inputFiles: $("inputFiles"),
    inputFolder: $("inputFolder"),
    btnPickFiles: $("btnPickFiles"),
    btnPickFolder: $("btnPickFolder"),
    queueMeta: $("queueMeta"),
    badgeMdCount: $("badgeMdCount"),
    badgeImgCount: $("badgeImgCount"),
    btnSortNatural: $("btnSortNatural"),
    btnClearFiles: $("btnClearFiles"),
    fileList: $("fileList"),
    emptyHint: $("emptyHint"),

    modeMergeCard: $("modeMergeCard"),
    modeSeparateCard: $("modeSeparateCard"),
    radioMerge: $("radioMerge"),
    radioSeparate: $("radioSeparate"),
    mergeOptions: $("mergeOptions"),
    mergedFilename: $("mergedFilename"),
    optPageBreakBetween: $("optPageBreakBetween"),
    optIncludeToc: $("optIncludeToc"),

    selPageSize: $("selPageSize"),
    selOrientation: $("selOrientation"),
    selColumns: $("selColumns"),
    inpMarginTop: $("inpMarginTop"),
    inpMarginBottom: $("inpMarginBottom"),
    inpMarginLeft: $("inpMarginLeft"),
    inpMarginRight: $("inpMarginRight"),

    optHomebrewery: $("optHomebrewery"),
    optJustify: $("optJustify"),
    optImages: $("optImages"),
    optFrontmatter: $("optFrontmatter"),
    selFont: $("selFont"),
    selLang: $("selLang"),

    btnConvert: $("btnConvert"),
    btnClearLog: $("btnClearLog"),
    progressFill: $("progressFill"),
    consoleLog: $("consoleLog"),
    summaryGrid: $("summaryGrid"),
    statFiles: $("statFiles"),
    statOut: $("statOut"),
    statImgs: $("statImgs"),
    statSize: $("statSize"),
  };

  // ── Utilitários ──────────────────────────────────────────────────────────

  function getExt(name) {
    const idx = name.lastIndexOf(".");
    return idx >= 0 ? name.slice(idx + 1).toLowerCase() : "";
  }

  function stripExt(name) {
    const idx = name.lastIndexOf(".");
    return idx >= 0 ? name.slice(0, idx) : name;
  }

  function normalizePath(p) {
    return String(p || "")
      .replace(/\\/g, "/")
      .replace(/^\.?\//, "")
      .replace(/\/+/g, "/")
      .toLowerCase();
  }

  function dirName(relPath) {
    const norm = String(relPath || "").replace(/\\/g, "/");
    const idx = norm.lastIndexOf("/");
    return idx >= 0 ? norm.slice(0, idx) : "";
  }

  function joinPaths(base, rel) {
    const parts = (base ? base.split("/") : []).concat(String(rel || "").replace(/\\/g, "/").split("/"));
    const out = [];
    for (const part of parts) {
      if (!part || part === ".") continue;
      if (part === "..") {
        out.pop();
      } else {
        out.push(part);
      }
    }
    return out.join("/");
  }

  function formatKB(bytes) {
    if (bytes < 1024) return `${bytes} B`;
    if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
    return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
  }

  function triggerDownload(blob, filename) {
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    setTimeout(() => {
      document.body.removeChild(a);
      URL.revokeObjectURL(url);
    }, 1000);
  }

  // ── Log & Progresso ──────────────────────────────────────────────────────

  function clearLog() {
    els.consoleLog.innerHTML = "";
    els.progressFill.style.width = "0%";
    els.summaryGrid.classList.add("is-hidden");
  }

  function appendLog(msg, tag = "normal") {
    const span = document.createElement("div");
    span.className = `log-${tag}`;
    span.textContent = msg;
    els.consoleLog.appendChild(span);
    els.consoleLog.scrollTop = els.consoleLog.scrollHeight;
  }

  function setProgress(pct) {
    els.progressFill.style.width = `${Math.max(0, Math.min(100, pct))}%`;
  }

  // ── Configurações & LocalStorage ─────────────────────────────────────────

  function readConfigFromUI() {
    const clampMargin = (val, fallback) => {
      const n = parseFloat(String(val).replace(",", "."));
      return Number.isFinite(n) ? Math.max(0.5, Math.min(6.0, n)) : fallback;
    };
    return {
      fonte: els.selFont.value,
      tamanhoPagina: els.selPageSize.value,
      orientacao: els.selOrientation.value,
      margemSup: clampMargin(els.inpMarginTop.value, 1.0),
      margemInf: clampMargin(els.inpMarginBottom.value, 1.5),
      margemEsq: clampMargin(els.inpMarginLeft.value, 1.7),
      margemDir: clampMargin(els.inpMarginRight.value, 1.7),
      colunas: Number(els.selColumns.value) === 2 ? 2 : 1,
      estiloHomebrewery: els.optHomebrewery.checked,
      justificarTexto: els.optJustify.checked,
      incluirImagens: els.optImages.checked,
      ignorarFrontmatter: els.optFrontmatter.checked,
      idioma: els.selLang.value || "pt-BR",
      outputMode: els.radioMerge.checked ? "merge" : "separate",
      pageBreakBetween: els.optPageBreakBetween.checked,
      includeToc: els.optIncludeToc.checked,
    };
  }

  function applyConfigToUI(cfg) {
    els.selFont.value = cfg.fonte || PRESET_HOMEBREWERY.fonte;
    els.selPageSize.value = cfg.tamanhoPagina || "Letter";
    els.selOrientation.value = cfg.orientacao || "Retrato";
    els.selColumns.value = String(Number(cfg.colunas) === 2 ? 2 : 1);
    els.inpMarginTop.value = Number(cfg.margemSup ?? 1.0).toFixed(1);
    els.inpMarginBottom.value = Number(cfg.margemInf ?? 1.5).toFixed(1);
    els.inpMarginLeft.value = Number(cfg.margemEsq ?? 1.7).toFixed(1);
    els.inpMarginRight.value = Number(cfg.margemDir ?? 1.7).toFixed(1);
    els.optHomebrewery.checked = Boolean(cfg.estiloHomebrewery);
    els.optJustify.checked = cfg.justificarTexto !== false;
    els.optImages.checked = cfg.incluirImagens !== false;
    els.optFrontmatter.checked = cfg.ignorarFrontmatter !== false;
    els.selLang.value = cfg.idioma || "pt-BR";

    if (cfg.outputMode === "separate") {
      els.radioSeparate.checked = true;
    } else {
      els.radioMerge.checked = true;
    }
    if (cfg.pageBreakBetween !== undefined) {
      els.optPageBreakBetween.checked = Boolean(cfg.pageBreakBetween);
    }
    if (cfg.includeToc !== undefined) {
      els.optIncludeToc.checked = Boolean(cfg.includeToc);
    }
    syncModeUI();
    syncPresetHighlight();
  }

  function saveConfig() {
    try {
      localStorage.setItem(STORAGE_KEY, JSON.stringify(readConfigFromUI()));
    } catch (_) {
      // ignora restrições de armazenamento privado
    }
  }

  function loadSavedConfig() {
    try {
      const raw = localStorage.getItem(STORAGE_KEY);
      if (raw) {
        return Object.assign({}, PRESET_HOMEBREWERY, JSON.parse(raw));
      }
    } catch (_) {
      // fallback
    }
    return Object.assign({}, PRESET_HOMEBREWERY, {
      outputMode: "merge",
      pageBreakBetween: true,
      includeToc: false,
    });
  }

  function syncPresetHighlight() {
    const isPhb = els.optHomebrewery.checked;
    els.btnPresetPhb.classList.toggle("is-active", isPhb);
    els.btnPresetPadrao.classList.toggle("is-active", !isPhb);
  }

  function syncModeUI() {
    const isMerge = els.radioMerge.checked;
    els.modeMergeCard.classList.toggle("is-selected", isMerge);
    els.modeSeparateCard.classList.toggle("is-selected", !isMerge);
    els.mergeOptions.classList.toggle("is-hidden", !isMerge);
    updateConvertButtonLabel();
  }

  function updateConvertButtonLabel() {
    const count = state.mdFiles.length;
    els.btnConvert.disabled = state.converting || count === 0;
    if (state.converting) {
      els.btnConvert.textContent = "Convertendo…";
      return;
    }
    if (count === 0) {
      els.btnConvert.textContent = "▶ Converter para DOCX";
    } else if (count === 1) {
      els.btnConvert.textContent = "▶ Converter e baixar DOCX";
    } else if (els.radioMerge.checked) {
      els.btnConvert.textContent = `▶ Unir ${count} arquivos em 1 DOCX`;
    } else {
      els.btnConvert.textContent = `▶ Converter ${count} arquivos (ZIP)`;
    }
  }

  // ── Ingestão de Arquivos e Pastas ────────────────────────────────────────

  function addRawFiles(fileEntries) {
    let addedMd = 0;
    let addedImg = 0;

    for (const { file, relPath } of fileEntries) {
      const ext = getExt(file.name);
      const cleanRel = (relPath || file.webkitRelativePath || file.name).replace(/\\/g, "/");

      if (MD_EXTS.has(ext)) {
        // Evita duplicata exata pelo caminho relativo
        const normKey = normalizePath(cleanRel);
        const existingIdx = state.mdFiles.findIndex((f) => normalizePath(f.relPath) === normKey);
        const entry = {
          id: `${Date.now()}_${Math.random().toString(36).slice(2, 8)}`,
          file,
          name: file.name,
          relPath: cleanRel,
          dirPath: dirName(cleanRel),
          size: file.size,
        };
        if (existingIdx >= 0) {
          state.mdFiles[existingIdx] = entry;
        } else {
          state.mdFiles.push(entry);
        }
        addedMd += 1;
      } else if (IMG_EXTS.has(ext)) {
        const normFull = normalizePath(cleanRel);
        state.imageMap.set(normFull, file);
        // Também indexa sem o primeiro segmento de pasta (comum quando usuário seleciona a pasta raiz do projeto)
        const slashIdx = normFull.indexOf("/");
        if (slashIdx >= 0) {
          state.imageMap.set(normFull.slice(slashIdx + 1), file);
        }
        state.imageByName.set(file.name.toLowerCase(), file);
        addedImg += 1;
      }
    }

    if (addedMd > 0 && state.mdFiles.length > 0 && !els.mergedFilename.dataset.edited) {
      const firstDir = state.mdFiles[0].dirPath.split("/")[0];
      const base = firstDir || stripExt(state.mdFiles[0].name);
      els.mergedFilename.value = `${base}_completo.docx`;
    }

    if (addedMd > 0) {
      // Ordenação natural automática quando vários arquivos são adicionados de uma vez
      if (addedMd > 1 && state.mdFiles.length === addedMd) {
        sortMdFilesNatural();
      } else {
        renderFileList();
      }
      appendLog(
        `+ Carregado(s): ${addedMd} arquivo(s) Markdown${addedImg ? ` e ${addedImg} imagem(ns) local(is)` : ""}.`,
        "titulo"
      );
    } else if (addedImg > 0) {
      renderFileList();
      appendLog(`+ Carregada(s) ${addedImg} imagem(ns) local(is) para embutir nos documentos.`, "normal");
    } else {
      appendLog("↷ Nenhum arquivo .md ou imagem suportada encontrado na seleção.", "aviso");
    }
  }

  async function readDroppedEntries(dataTransfer) {
    const items = Array.from(dataTransfer.items || []);
    const collected = [];

    async function walkEntry(entry, prefix = "") {
      if (entry.isFile) {
        await new Promise((resolve) => {
          entry.file(
            (file) => {
              collected.push({ file, relPath: prefix ? `${prefix}/${file.name}` : file.name });
              resolve();
            },
            () => resolve()
          );
        });
      } else if (entry.isDirectory) {
        const reader = entry.createReader();
        const dirPrefix = prefix ? `${prefix}/${entry.name}` : entry.name;
        const readBatch = () =>
          new Promise((resolve) => {
            reader.readEntries(async (entries) => {
              if (!entries.length) {
                resolve();
                return;
              }
              for (const child of entries) {
                await walkEntry(child, dirPrefix);
              }
              await readBatch();
              resolve();
            }, () => resolve());
          });
        await readBatch();
      }
    }

    const entries = items
      .map((it) => (typeof it.webkitGetAsEntry === "function" ? it.webkitGetAsEntry() : null))
      .filter(Boolean);

    if (entries.length > 0) {
      for (const e of entries) {
        await walkEntry(e, "");
      }
    } else {
      for (const file of Array.from(dataTransfer.files || [])) {
        collected.push({ file, relPath: file.webkitRelativePath || file.name });
      }
    }
    return collected;
  }

  // ── Fila de Arquivos & Drag-and-Drop ─────────────────────────────────────

  function sortMdFilesNatural() {
    state.mdFiles.sort((a, b) =>
      a.relPath.localeCompare(b.relPath, "pt-BR", { numeric: true, sensitivity: "base" })
    );
    renderFileList();
  }

  function moveFile(fromIdx, toIdx) {
    if (toIdx < 0 || toIdx >= state.mdFiles.length || fromIdx === toIdx) return;
    const [item] = state.mdFiles.splice(fromIdx, 1);
    state.mdFiles.splice(toIdx, 0, item);
    renderFileList();
  }

  function removeFile(idx) {
    state.mdFiles.splice(idx, 1);
    renderFileList();
  }

  function renderFileList() {
    const count = state.mdFiles.length;
    const imgCount = state.imageByName.size;

    els.badgeMdCount.textContent = `${count} ${count === 1 ? "arquivo .md" : "arquivos .md"}`;
    els.badgeImgCount.textContent = `${imgCount} ${imgCount === 1 ? "imagem local" : "imagens locais"}`;
    els.emptyHint.style.display = count === 0 ? "block" : "none";
    els.btnSortNatural.disabled = count < 2;
    els.btnClearFiles.disabled = count === 0 && imgCount === 0;

    els.fileList.innerHTML = "";
    state.mdFiles.forEach((item, idx) => {
      const li = document.createElement("li");
      li.className = "file-item";
      li.draggable = true;
      li.dataset.index = String(idx);

      li.innerHTML = `
        <span class="drag-handle" title="Arraste para reordenar">⋮⋮</span>
        <span class="file-index">${idx + 1}</span>
        <div class="file-info">
          <div class="file-name"></div>
          <div class="file-sub"></div>
        </div>
        <div class="file-actions">
          <button type="button" class="icon-btn btn-up" title="Mover para cima" ${idx === 0 ? "disabled" : ""}>↑</button>
          <button type="button" class="icon-btn btn-down" title="Mover para baixo" ${idx === count - 1 ? "disabled" : ""}>↓</button>
          <button type="button" class="icon-btn danger btn-del" title="Remover">✕</button>
        </div>
      `;

      li.querySelector(".file-name").textContent = item.name;
      li.querySelector(".file-sub").textContent = `${item.dirPath ? item.dirPath + " · " : ""}${formatKB(item.size)}`;

      li.querySelector(".btn-up").addEventListener("click", () => moveFile(idx, idx - 1));
      li.querySelector(".btn-down").addEventListener("click", () => moveFile(idx, idx + 1));
      li.querySelector(".btn-del").addEventListener("click", () => removeFile(idx));

      // Drag-and-drop para reordenar
      li.addEventListener("dragstart", (e) => {
        state.dragSrcIndex = idx;
        li.classList.add("is-dragging");
        e.dataTransfer.effectAllowed = "move";
      });
      li.addEventListener("dragend", () => {
        state.dragSrcIndex = null;
        li.classList.remove("is-dragging");
        els.fileList.querySelectorAll(".is-drop-target").forEach((n) => n.classList.remove("is-drop-target"));
      });
      li.addEventListener("dragover", (e) => {
        if (state.dragSrcIndex === null) return;
        e.preventDefault();
        li.classList.add("is-drop-target");
      });
      li.addEventListener("dragleave", () => li.classList.remove("is-drop-target"));
      li.addEventListener("drop", (e) => {
        if (state.dragSrcIndex === null) return;
        e.preventDefault();
        li.classList.remove("is-drop-target");
        moveFile(state.dragSrcIndex, idx);
      });

      els.fileList.appendChild(li);
    });

    updateConvertButtonLabel();
  }

  // ── Resolução e Conversão de Imagens Locais (incluindo .webp via Canvas) ─

  function findImageFile(srcClean, basePath) {
    const joined = normalizePath(joinPaths(basePath, srcClean));
    if (state.imageMap.has(joined)) return state.imageMap.get(joined);

    const direct = normalizePath(srcClean);
    if (state.imageMap.has(direct)) return state.imageMap.get(direct);

    // Procura por sufixo de caminho (ex.: quando a pasta selecionada tem um prefixo extra)
    for (const [k, file] of state.imageMap.entries()) {
      if (k.endsWith("/" + direct) || k === direct) return file;
    }

    const baseName = direct.split("/").pop();
    if (baseName && state.imageByName.has(baseName)) {
      return state.imageByName.get(baseName);
    }
    return null;
  }

  async function loadImageAsDocxAsset(file) {
    if (state.imageCache.has(file)) return state.imageCache.get(file);

    const ext = getExt(file.name);
    const nativeExts = new Set(["png", "jpg", "jpeg", "gif", "bmp"]);
    const url = URL.createObjectURL(file);

    try {
      const imgEl = await new Promise((resolve, reject) => {
        const im = new Image();
        im.onload = () => resolve(im);
        im.onerror = () => reject(new Error("Falha ao decodificar imagem"));
        im.src = url;
      });

      const widthPx = imgEl.naturalWidth || 600;
      const heightPx = imgEl.naturalHeight || 400;

      let data;
      let outExt = ext === "jpg" ? "jpeg" : ext;

      if (nativeExts.has(ext)) {
        const buf = await file.arrayBuffer();
        data = new Uint8Array(buf);
      } else {
        // Converte .webp / outros formatos para PNG via Canvas nativo do navegador
        const canvas = document.createElement("canvas");
        canvas.width = widthPx;
        canvas.height = heightPx;
        const ctx = canvas.getContext("2d");
        ctx.drawImage(imgEl, 0, 0);
        const pngBlob = await new Promise((res) => canvas.toBlob(res, "image/png"));
        data = new Uint8Array(await pngBlob.arrayBuffer());
        outExt = "png";
      }

      const asset = { data, ext: outExt, widthPx, heightPx, name: file.name };
      state.imageCache.set(file, asset);
      return asset;
    } finally {
      URL.revokeObjectURL(url);
    }
  }

  async function resolveLocalImage(srcClean, basePath) {
    const file = findImageFile(srcClean, basePath);
    if (!file) return null;
    return loadImageAsDocxAsset(file);
  }

  // ── Leitura de Texto com Fallback UTF-8 / Windows-1252 ───────────────────

  async function readTextWithFallback(file) {
    const buf = await file.arrayBuffer();
    try {
      return new TextDecoder("utf-8", { fatal: true }).decode(buf);
    } catch (_) {
      return new TextDecoder("windows-1252").decode(buf);
    }
  }

  // ── Conversão Principal ──────────────────────────────────────────────────

  async function runConversion() {
    if (state.converting || state.mdFiles.length === 0) return;
    if (typeof window.JSZip === "undefined") {
      appendLog("✗ Biblioteca JSZip não carregou. Verifique sua conexão com a internet e recarregue a página.", "erro");
      return;
    }

    const cfg = readConfigFromUI();
    saveConfig();

    state.converting = true;
    updateConvertButtonLabel();
    clearLog();

    const total = state.mdFiles.length;
    const isMerge = total > 1 && cfg.outputMode === "merge";
    const modoEstilo = cfg.estiloHomebrewery ? "Livro de RPG (Homebrewery PHB 5e)" : "Documento Padrão";
    const alinhTxt = cfg.justificarTexto ? "Justificado" : "Esquerda";

    appendLog(`▶ Iniciando conversão de ${total} arquivo(s).`, "titulo");
    appendLog(`  Estilo: ${modoEstilo} | Colunas: ${cfg.colunas} | Alinhamento: ${alinhTxt} | Idioma: ${cfg.idioma}`, "normal");
    appendLog(`  Saída: ${isMerge ? "Documento único unificado (.docx)" : total === 1 ? "Arquivo único (.docx)" : "Arquivos separados (.zip)"}`, "normal");

    let totalImagens = 0;
    let totalBytes = 0;
    let outCount = 0;

    try {
      if (isMerge || total === 1) {
        const conv = new MarkdownDocxConverter(cfg, {
          resolveImage: resolveLocalImage,
          onLog: appendLog,
        });

        if (isMerge && cfg.includeToc) {
          conv.addToc("Sumário");
          appendLog("  • Sumário automático inserido no início do documento.", "normal");
        }

        for (let i = 0; i < total; i++) {
          const item = state.mdFiles[i];
          appendLog(`[${i + 1}/${total}] Processando ${item.name}…`, "titulo");
          const texto = await readTextWithFallback(item.file);
          await conv.appendMarkdown(texto, {
            basePath: item.dirPath,
            pageBreakBefore: isMerge && cfg.pageBreakBetween && i > 0,
          });
          setProgress(Math.round(((i + 1) / total) * 85));
        }

        appendLog("  Empacotando arquivo .docx…", "normal");
        const blob = await conv.generate(window.JSZip, "blob");
        totalImagens = conv.imagensInseridas;
        totalBytes = blob.size;
        outCount = 1;

        let outName;
        if (isMerge) {
          outName = (els.mergedFilename.value || "documento_unificado.docx").trim();
          if (!outName.toLowerCase().endsWith(".docx")) outName += ".docx";
        } else {
          outName = `${stripExt(state.mdFiles[0].name)}.docx`;
        }

        setProgress(100);
        triggerDownload(blob, outName);
        appendLog(`✓ Gerado com sucesso: ${outName} (${formatKB(blob.size)})`, "ok");
      } else {
        // Vários arquivos separados → empacota tudo em um .zip mantendo estrutura
        const zip = new window.JSZip();
        const usedPaths = new Set();

        for (let i = 0; i < total; i++) {
          const item = state.mdFiles[i];
          appendLog(`[${i + 1}/${total}] Convertendo ${item.name}…`, "titulo");
          const conv = new MarkdownDocxConverter(cfg, {
            resolveImage: resolveLocalImage,
            onLog: appendLog,
          });
          const texto = await readTextWithFallback(item.file);
          await conv.appendMarkdown(texto, { basePath: item.dirPath });
          const u8 = await conv.generate(window.JSZip, "uint8array");

          let destPath = item.dirPath
            ? `${item.dirPath}/${stripExt(item.name)}.docx`
            : `${stripExt(item.name)}.docx`;
          if (usedPaths.has(destPath.toLowerCase())) {
            destPath = `${stripExt(destPath)}_${i + 1}.docx`;
          }
          usedPaths.add(destPath.toLowerCase());

          zip.file(destPath, u8);
          totalImagens += conv.imagensInseridas;
          outCount += 1;
          appendLog(`  ✓ ${item.name} → ${destPath} (${formatKB(u8.byteLength)})`, "ok");
          setProgress(Math.round(((i + 1) / total) * 85));
        }

        appendLog("  Compactando arquivos em .zip…", "normal");
        const zipBlob = await zip.generateAsync({ type: "blob", compression: "DEFLATE" });
        totalBytes = zipBlob.size;
        setProgress(100);
        triggerDownload(zipBlob, "docx_convertidos.zip");
        appendLog(`✓ Download iniciado: docx_convertidos.zip (${formatKB(zipBlob.size)})`, "ok");
      }

      els.statFiles.textContent = String(total);
      els.statOut.textContent = String(outCount);
      els.statImgs.textContent = String(totalImagens);
      els.statSize.textContent = formatKB(totalBytes);
      els.summaryGrid.classList.remove("is-hidden");
    } catch (err) {
      appendLog(`✗ Erro na conversão: ${err.message || err}`, "erro");
      console.error(err);
    } finally {
      state.converting = false;
      updateConvertButtonLabel();
    }
  }

  // ── Eventos ──────────────────────────────────────────────────────────────

  function bindEvents() {
    els.btnPresetPadrao.addEventListener("click", () => {
      applyConfigToUI(Object.assign({}, readConfigFromUI(), PRESET_PADRAO));
      saveConfig();
      appendLog("• Predefinição aplicada: Documento Padrão (A4, 1 coluna).", "normal");
    });

    els.btnPresetPhb.addEventListener("click", () => {
      applyConfigToUI(Object.assign({}, readConfigFromUI(), PRESET_HOMEBREWERY));
      saveConfig();
      appendLog("• Predefinição aplicada: Livro de RPG — Homebrewery PHB 5e (Letter, 2 colunas).", "normal");
    });

    els.btnPickFiles.addEventListener("click", () => els.inputFiles.click());
    els.btnPickFolder.addEventListener("click", () => els.inputFolder.click());

    els.inputFiles.addEventListener("change", (e) => {
      const list = Array.from(e.target.files || []).map((f) => ({ file: f, relPath: f.name }));
      if (list.length) addRawFiles(list);
      e.target.value = "";
    });

    els.inputFolder.addEventListener("change", (e) => {
      const list = Array.from(e.target.files || []).map((f) => ({
        file: f,
        relPath: f.webkitRelativePath || f.name,
      }));
      if (list.length) addRawFiles(list);
      e.target.value = "";
    });

    // Dropzone para arquivos e pastas
    ["dragenter", "dragover"].forEach((ev) => {
      els.dropzone.addEventListener(ev, (e) => {
        e.preventDefault();
        els.dropzone.classList.add("is-dragover");
      });
    });
    ["dragleave", "drop"].forEach((ev) => {
      els.dropzone.addEventListener(ev, (e) => {
        e.preventDefault();
        els.dropzone.classList.remove("is-dragover");
      });
    });
    els.dropzone.addEventListener("drop", async (e) => {
      if (state.dragSrcIndex !== null) return;
      const entries = await readDroppedEntries(e.dataTransfer);
      if (entries.length) addRawFiles(entries);
    });

    els.btnSortNatural.addEventListener("click", () => {
      sortMdFilesNatural();
      appendLog("• Fila ordenada naturalmente (A–Z / 1–9).", "normal");
    });

    els.btnClearFiles.addEventListener("click", () => {
      state.mdFiles = [];
      state.imageMap.clear();
      state.imageByName.clear();
      state.imageCache.clear();
      delete els.mergedFilename.dataset.edited;
      renderFileList();
      appendLog("• Fila de arquivos limpa.", "normal");
    });

    els.mergedFilename.addEventListener("input", () => {
      els.mergedFilename.dataset.edited = "1";
    });

    [els.radioMerge, els.radioSeparate].forEach((r) => {
      r.addEventListener("change", () => {
        syncModeUI();
        saveConfig();
      });
    });

    const autoSaveControls = [
      els.selPageSize,
      els.selOrientation,
      els.selColumns,
      els.inpMarginTop,
      els.inpMarginBottom,
      els.inpMarginLeft,
      els.inpMarginRight,
      els.optHomebrewery,
      els.optJustify,
      els.optImages,
      els.optFrontmatter,
      els.selFont,
      els.selLang,
      els.optPageBreakBetween,
      els.optIncludeToc,
    ];
    autoSaveControls.forEach((ctrl) => {
      ctrl.addEventListener("change", () => {
        syncPresetHighlight();
        saveConfig();
      });
    });

    els.btnConvert.addEventListener("click", runConversion);
    els.btnClearLog.addEventListener("click", clearLog);
  }

  // ── Inicialização ────────────────────────────────────────────────────────

  applyConfigToUI(loadSavedConfig());
  renderFileList();
  bindEvents();
  appendLog("Pronto. Arraste arquivos .md ou uma pasta inteira (com imagens) para começar.", "normal");
})();
