/* global JSZip, PDFLib */
(function () {
  "use strict";

  const DB_NAME = "hc4-emissor-os";
  const STORE = "configuracao";
  const STORAGE_KEY = "dados";
  const state = { employees: [], osBase: [], ready: [], missing: [], files: [] };

  const $ = (id) => document.getElementById(id);
  const els = {
    dropzone: $("dropzone"), fileInput: $("fileInput"), baseCount: $("baseCount"), baseStatus: $("baseStatus"),
    employeeCount: $("employeeCount"), employeeStatus: $("employeeStatus"), missingCount: $("missingCount"),
    missingStatus: $("missingStatus"), fileSummary: $("fileSummary"), emptyState: $("emptyState"),
    reviewContent: $("reviewContent"), readyCount: $("readyCount"), readyPanel: $("readyPanel"), missingPanel: $("missingPanel"),
    toggleMissing: $("toggleMissing"), generateButton: $("generateButton"), clearButton: $("clearButton"),
    progress: $("progress"), progressBar: $("progressBar"), progressText: $("progressText"), message: $("message")
  };

  function normalize(value) {
    return String(value ?? "").normalize("NFD").replace(/[\u0300-\u036f]/g, "")
      .toUpperCase().replace(/[^A-Z0-9]+/g, " ").replace(/\s+/g, " ").trim();
  }
  function simplifiedRole(value) {
    return normalize(value).replace(/\b(DE|DA|DO|DAS|DOS|E)\b/g, " ").replace(/\s+/g, " ").trim();
  }
  function safeName(value) {
    return normalize(value).replace(/\s+/g, "_").replace(/[^A-Z0-9_]/g, "").slice(0, 90) || "SEM_NOME";
  }
  function excelDate(value) {
    if (value instanceof Date) return value;
    if (typeof value === "number" && value > 20000) return new Date(Date.UTC(1899, 11, 30) + value * 86400000);
    const text = String(value || "").trim();
    const br = text.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
    if (br) return new Date(Date.UTC(+br[3], +br[2] - 1, +br[1]));
    const parsed = new Date(text);
    return Number.isNaN(parsed.getTime()) ? null : parsed;
  }
  function formatDate(value) {
    const date = excelDate(value);
    if (!date) return String(value || "");
    return `${String(date.getUTCDate()).padStart(2, "0")}/${String(date.getUTCMonth() + 1).padStart(2, "0")}/${date.getUTCFullYear()}`;
  }
  function headerKey(value) { return normalize(value).replace(/\s/g, ""); }
  function pick(row, aliases) {
    const keys = Object.keys(row);
    for (const alias of aliases) {
      const target = headerKey(alias);
      const exact = keys.find((key) => headerKey(key) === target);
      if (exact) return row[exact];
    }
    return "";
  }

  function openDb() {
    return new Promise((resolve, reject) => {
      const request = indexedDB.open(DB_NAME, 1);
      request.onupgradeneeded = () => request.result.createObjectStore(STORE);
      request.onsuccess = () => resolve(request.result);
      request.onerror = () => reject(request.error);
    });
  }
  async function saveLocal() {
    const db = await openDb();
    await new Promise((resolve, reject) => {
      const tx = db.transaction(STORE, "readwrite");
      tx.objectStore(STORE).put({ employees: state.employees, osBase: state.osBase, files: state.files, savedAt: new Date().toISOString() }, STORAGE_KEY);
      tx.oncomplete = resolve; tx.onerror = () => reject(tx.error);
    });
    db.close();
  }
  async function loadLocal() {
    const db = await openDb();
    const value = await new Promise((resolve, reject) => {
      const request = db.transaction(STORE).objectStore(STORE).get(STORAGE_KEY);
      request.onsuccess = () => resolve(request.result); request.onerror = () => reject(request.error);
    });
    db.close();
    if (value) { state.employees = value.employees || []; state.osBase = value.osBase || []; state.files = value.files || []; compare(); render(); }
  }
  async function clearLocal() {
    const db = await openDb();
    await new Promise((resolve, reject) => {
      const tx = db.transaction(STORE, "readwrite"); tx.objectStore(STORE).delete(STORAGE_KEY);
      tx.oncomplete = resolve; tx.onerror = () => reject(tx.error);
    });
    db.close();
  }

  function columnNumber(reference) {
    const letters = (reference.match(/[A-Z]+/i) || ["A"])[0].toUpperCase();
    let number = 0; for (const char of letters) number = number * 26 + char.charCodeAt(0) - 64;
    return number - 1;
  }
  function xml(text) { return new DOMParser().parseFromString(text, "application/xml"); }
  function nodeText(node) { return Array.from(node?.getElementsByTagName("t") || []).map((item) => item.textContent || "").join(""); }
  async function parseWorkbook(file) {
    const zip = await JSZip.loadAsync(await file.arrayBuffer());
    const workbookDoc = xml(await zip.file("xl/workbook.xml").async("text"));
    const relsDoc = xml(await zip.file("xl/_rels/workbook.xml.rels").async("text"));
    const rels = {};
    for (const rel of relsDoc.getElementsByTagName("Relationship")) rels[rel.getAttribute("Id")] = rel.getAttribute("Target");
    let shared = [];
    if (zip.file("xl/sharedStrings.xml")) {
      const sharedDoc = xml(await zip.file("xl/sharedStrings.xml").async("text"));
      shared = Array.from(sharedDoc.getElementsByTagName("si")).map(nodeText);
    }
    const sheets = [];
    for (const sheet of workbookDoc.getElementsByTagName("sheet")) {
      const name = sheet.getAttribute("name");
      const relId = sheet.getAttribute("r:id") || sheet.getAttributeNS("http://schemas.openxmlformats.org/officeDocument/2006/relationships", "id");
      let target = (rels[relId] || "").replace(/^\//, "");
      if (!target.startsWith("xl/")) target = `xl/${target.replace(/^\.\//, "")}`;
      const entry = zip.file(target);
      if (!entry) continue;
      const sheetDoc = xml(await entry.async("text"));
      const matrix = [];
      for (const row of sheetDoc.getElementsByTagName("row")) {
        const values = [];
        for (const cell of row.getElementsByTagName("c")) {
          const col = columnNumber(cell.getAttribute("r") || "A1");
          const type = cell.getAttribute("t");
          const v = cell.getElementsByTagName("v")[0]?.textContent ?? "";
          let value = v;
          if (type === "s") value = shared[Number(v)] ?? "";
          else if (type === "inlineStr") value = nodeText(cell);
          else if (type === "b") value = v === "1";
          else if (type !== "str" && v !== "" && !Number.isNaN(Number(v))) value = Number(v);
          values[col] = value;
        }
        matrix.push(values);
      }
      const headers = (matrix[0] || []).map((item) => String(item || "").trim());
      const records = matrix.slice(1).filter((row) => row.some((value) => value !== "" && value != null)).map((row) => {
        const record = {}; headers.forEach((header, index) => { if (header) record[header] = row[index] ?? ""; }); return record;
      });
      sheets.push({ name, headers, records });
    }
    return sheets;
  }

  function isOsSheet(sheet) {
    const keys = new Set(sheet.headers.map(headerKey));
    return keys.has("IDFUNCAO") && keys.has("FUNCAO") && keys.has("DESCRICAODAATIVIDADE");
  }
  function isEmployeeSheet(sheet) {
    const keys = new Set(sheet.headers.map(headerKey));
    return keys.has("NOME") && (keys.has("MATRICULA") || keys.has("MATRÍCULA")) && keys.has("FUNCAO");
  }

  async function handleFiles(files) {
    const selected = Array.from(files).filter((file) => file.name.toLowerCase().endsWith(".xlsx"));
    if (!selected.length) return showMessage("Selecione pelo menos um arquivo .xlsx.", true);
    showMessage("Lendo as planilhas…");
    try {
      let foundEmployees = null, foundBase = null;
      const names = [];
      for (const file of selected) {
        const sheets = await parseWorkbook(file); names.push(file.name);
        const osSheet = sheets.find(isOsSheet);
        const employeeSheet = isEmployeeSheet(sheets[0]) ? sheets[0] : sheets.find(isEmployeeSheet);
        if (osSheet) foundBase = osSheet.records;
        if (employeeSheet && !isOsSheet(employeeSheet)) foundEmployees = employeeSheet.records;
      }
      if (foundBase) state.osBase = foundBase;
      if (foundEmployees) state.employees = foundEmployees;
      state.files = Array.from(new Set([...state.files, ...names]));
      compare(); await saveLocal(); render();
      const pieces = [];
      if (foundBase) pieces.push(`${foundBase.length} funções carregadas`);
      if (foundEmployees) pieces.push(`${foundEmployees.length} empregados carregados`);
      showMessage(pieces.length ? pieces.join(" • ") : "Não encontrei as colunas esperadas. Confira os cabeçalhos.", !pieces.length);
    } catch (error) {
      console.error(error); showMessage("Não foi possível ler o Excel. Confirme se o arquivo é .xlsx e não está corrompido.", true);
    }
  }

  function compare() {
    const exact = new Map(), simple = new Map();
    for (const row of state.osBase) {
      const role = pick(row, ["FUNCAO", "FUNÇÃO"]);
      if (!role) continue;
      if (!exact.has(normalize(role))) exact.set(normalize(role), row);
      if (!simple.has(simplifiedRole(role))) simple.set(simplifiedRole(role), row);
    }
    state.ready = []; state.missing = [];
    for (const employee of state.employees) {
      const role = pick(employee, ["FUNCAO", "FUNÇÃO", "CARGO"]);
      const matched = exact.get(normalize(role)) || simple.get(simplifiedRole(role));
      if (matched) state.ready.push({ employee, model: matched });
      else state.missing.push({ name: pick(employee, ["NOME", "COLABORADOR"]), role: role || "Função não informada" });
    }
  }

  function render() {
    els.baseCount.textContent = state.osBase.length || "—";
    els.baseStatus.textContent = state.osBase.length ? "Base armazenada no navegador" : "Aguardando arquivo";
    els.employeeCount.textContent = state.employees.length || "—";
    els.employeeStatus.textContent = state.employees.length ? "Lista armazenada no navegador" : "Aguardando arquivo";
    els.missingCount.textContent = state.employees.length ? state.missing.length : "—";
    els.missingStatus.textContent = state.employees.length ? (state.missing.length ? "Requer atenção" : "Todas as funções localizadas") : "A conferência será automática";
    els.fileSummary.hidden = !state.files.length;
    els.fileSummary.textContent = state.files.length ? `Arquivos armazenados: ${state.files.join(" • ")}` : "";
    const hasReview = state.employees.length > 0;
    els.emptyState.hidden = hasReview; els.reviewContent.hidden = !hasReview;
    els.readyCount.textContent = state.ready.length;
    els.readyPanel.innerHTML = state.ready.map(({ employee, model }) => {
      const name = pick(employee, ["NOME", "COLABORADOR"]) || "Sem nome";
      const role = pick(employee, ["FUNCAO", "FUNÇÃO", "CARGO"]) || "Função não informada";
      const registration = pick(employee, ["MATRICULA", "MATRÍCULA"]) || "—";
      const cbo = pick(model, ["CBO"]) || "—";
      return `<div class="ready-item"><div><strong>${escapeHtml(name)}</strong><small>Matrícula: ${escapeHtml(registration)}</small></div><div><span>${escapeHtml(role)}</span><small>CBO: ${escapeHtml(cbo)}</small></div><span class="ready-badge">Pronta</span></div>`;
    }).join("");
    els.generateButton.disabled = !state.ready.length;
    els.missingPanel.innerHTML = state.missing.length
      ? `<h4>${state.missing.length} registro(s) não serão gerados</h4><ul>${state.missing.map((item) => `<li><b>${escapeHtml(item.name || "Sem nome")}</b><br>${escapeHtml(item.role)}</li>`).join("")}</ul>`
      : "<h4>Nenhuma inconsistência encontrada.</h4>";
    els.toggleMissing.textContent = state.missing.length ? `Ver ${state.missing.length} inconsistência(s)` : "Conferência concluída";
  }
  function escapeHtml(value) { const div = document.createElement("div"); div.textContent = String(value); return div.innerHTML; }
  function showMessage(text, error) { els.message.textContent = text; els.message.classList.toggle("error", !!error); }
  function setProgress(current, total, label) {
    els.progress.hidden = false; els.progressBar.style.width = `${Math.round((current / Math.max(total, 1)) * 100)}%`; els.progressText.textContent = label;
  }

  function download(bytes, filename, type) {
    const blob = bytes instanceof Blob ? bytes : new Blob([bytes], { type });
    const url = URL.createObjectURL(blob); const link = document.createElement("a");
    link.href = url; link.download = filename; document.body.appendChild(link); link.click(); link.remove(); setTimeout(() => URL.revokeObjectURL(url), 1200);
  }

  async function loadLogo() {
    // Browsers block fetch() for local file:// URLs. In that mode, reuse the
    // vector brand rendered by the PDF generator, avoiding any local request.
    if (location.protocol === "file:") {
      return null;
    }

    const response = await fetch("assets/logo-hc4.png");
    if (!response.ok) throw new Error("Não foi possível carregar a logo HC4.");
    return new Uint8Array(await response.arrayBuffer());
  }
  function splitParagraphs(text) { return String(text || "").split(/\r?\n/).map((item) => item.trim()).filter(Boolean); }
  function pdfSafe(value) {
    return String(value ?? "").replace(/\u00a0/g," ").replace(/[\u2010\u2011\u2012\u2013\u2212]/g,"-")
      .replace(/\u2713/g,"X").replace(/[\u25cf\u25aa]/g,"-").replace(/\u2192/g,"->")
      .replace(/[^\u0009\u000A\u000D\u0020-\u007E\u00A0-\u00FF\u0152\u0153\u0160\u0161\u0178\u017D\u017E\u0192\u02C6\u02DC\u2014\u2018\u2019\u201A\u201C\u201D\u201E\u2020\u2021\u2022\u2026\u2030\u2039\u203A\u20AC\u2122]/g,"");
  }
  function wrapText(text, font, size, maxWidth) {
    const lines = [];
    for (const paragraph of splitParagraphs(pdfSafe(text))) {
      const words = paragraph.split(/\s+/); let line = "";
      for (const word of words) {
        const test = line ? `${line} ${word}` : word;
        if (font.widthOfTextAtSize(test, size) <= maxWidth) line = test;
        else { if (line) lines.push(line); line = word; }
      }
      if (line) lines.push(line);
    }
    return lines;
  }
  function drawSection(page, title, text, x, yTop, width, height, fonts, options = {}) {
    const { regular, bold } = fonts; const pad = 6; const titleHeight = 16;
    page.drawRectangle({ x, y: yTop - height, width, height, borderColor: PDFLib.rgb(.22,.25,.28), borderWidth: .65, color: PDFLib.rgb(1,1,1) });
    page.drawRectangle({ x, y: yTop - titleHeight, width, height: titleHeight, color: PDFLib.rgb(.94,.95,.95) });
    page.drawText(pdfSafe(title), { x: x + pad, y: yTop - 11.5, size: 7.2, font: bold, color: PDFLib.rgb(.05,.07,.09) });
    const maxHeight = height - titleHeight - pad * 1.5; let size = options.size || 7;
    let lines = wrapText(text || "—", regular, size, width - pad * 2);
    while (size > 4.7 && lines.length * size * 1.18 > maxHeight) { size -= .25; lines = wrapText(text || "—", regular, size, width - pad * 2); }
    const maxLines = Math.max(1, Math.floor(maxHeight / (size * 1.18)));
    if (lines.length > maxLines) { lines = lines.slice(0, maxLines); lines[maxLines - 1] = `${lines[maxLines - 1].replace(/[.;,]*$/, "")}…`; }
    let y = yTop - titleHeight - pad - size;
    for (const line of lines) { page.drawText(line, { x: x + pad, y, size, font: regular, color: PDFLib.rgb(.08,.09,.1) }); y -= size * 1.18; }
  }
  function drawHeader(page, logo, fonts, pageNo) {
    const { bold } = fonts;
    if (logo) {
      page.drawImage(logo, { x: 24, y: 790, width: 46, height: 36 });
    } else {
      page.drawText("HC4", { x: 25, y: 800, size: 18, font: fonts.bold, color: PDFLib.rgb(0.93, 0.31, 0.09) });
      page.drawText("CONSÓRCIO", { x: 25, y: 791, size: 4.8, font: fonts.bold, color: PDFLib.rgb(0.1, 0.1, 0.1) });
    }
    page.drawText("ORDEM DE SERVIÇO DE SEGURANÇA E SAÚDE", { x: 142, y: 813, size: 9.4, font: bold, color: PDFLib.rgb(.04,.05,.06) });
    page.drawLine({ start: { x: 24, y: 785 }, end: { x: 571, y: 785 }, thickness: .8, color: PDFLib.rgb(.2,.22,.24) });
    page.drawText(`FL. ${pageNo} / 2`, { x: 535, y: 18, size: 6.5, font: fonts.regular, color: PDFLib.rgb(.3,.32,.34) });
    page.drawText("FR.OS.000", { x: 24, y: 18, size: 6.5, font: fonts.regular, color: PDFLib.rgb(.3,.32,.34) });
  }
  function drawMeta(page, employee, model, fonts) {
    const x = 24, top = 780, w = 547, row = 15; const bold = fonts.bold, regular = fonts.regular;
    const company = pick(model, ["EMPRESA"]) || pick(employee, ["EMPRESA"]), baseArea = pick(model, ["LOCAL / ÁREA", "LOCAL", "AREA"]);
    const employeeArea = pick(employee, ["LOCAL / ÁREA", "AREA", "ÁREA", "GERENCIA", "GERÊNCIA"]);
    const role = pick(employee, ["FUNCAO", "FUNÇÃO", "CARGO"]), cbo = pick(model, ["CBO"]);
    const name = pick(employee, ["NOME", "COLABORADOR"]), registration = pick(employee, ["MATRICULA", "MATRÍCULA"]);
    const rows = [
      [["EMPRESA:", company]], [["LOCAL:", employeeArea || baseArea]],
      [["FUNÇÃO:", role], ["CBO:", cbo], ["REV.:", "00"]],
      [["NOME:", name]], [["MATRÍCULA:", registration]],
    ];
    const heights = [row,row,row,row,row]; let y = top;
    rows.forEach((cells, index) => {
      const h = heights[index]; page.drawRectangle({ x, y: y-h, width:w, height:h, borderColor:PDFLib.rgb(.2,.22,.24), borderWidth:.65 });
      const widths = cells.length === 3 ? [310,130,107] : [w]; let cx=x;
      cells.forEach((cell, i) => { const label=pdfSafe(cell[0]), value=pdfSafe(cell[1]); if(i) page.drawLine({start:{x:cx,y},end:{x:cx,y:y-h},thickness:.65,color:PDFLib.rgb(.2,.22,.24)}); page.drawText(label,{x:cx+4,y:y-10.5,size:7,font:bold}); page.drawText(value,{x:cx+4+bold.widthOfTextAtSize(label,7)+3,y:y-10.5,size:7,font:regular,maxWidth:widths[i]-bold.widthOfTextAtSize(label,7)-11}); cx+=widths[i]; });
      y-=h;
    });
    return y - 6;
  }
  async function createPdf(record, logoBytes) {
    const { PDFDocument, StandardFonts, rgb } = PDFLib;
    const pdf = await PDFDocument.create();
    const fonts = { regular: await pdf.embedFont(StandardFonts.Helvetica), bold: await pdf.embedFont(StandardFonts.HelveticaBold) };
    const logo = logoBytes ? await pdf.embedPng(logoBytes) : null; const p1 = pdf.addPage([595.28,841.89]); const p2 = pdf.addPage([595.28,841.89]);
    drawHeader(p1,logo,fonts,1); drawHeader(p2,logo,fonts,2);
    const start = drawMeta(p1,record.employee,record.model,fonts);
    const req = pick(record.model,["REQUISITOS LEGAIS"]), desc=pick(record.model,["DESCRICAO DA ATIVIDADE","DESCRIÇÃO DA ATIVIDADE"]);
    const risks=pick(record.model,["RISCOS"]), measures=pick(record.model,["MEDIDAS PREVENTIVAS"]);
    const obligations=pick(record.model,["OBRIGACOES","OBRIGAÇÕES"]), epi=pick(record.model,["EPI"]), term=pick(record.model,["TERMO DE RESPONSABILIDADE"]);
    drawSection(p1,"REQUISITOS LEGAIS",req,24,start,547,75,fonts,{size:6.2});
    drawSection(p1,"DESCRIÇÃO DA ATIVIDADE",desc,24,start-80,547,215,fonts,{size:7});
    drawSection(p1,"RISCOS PROFISSIONAIS QUE PODEM TER ORIGEM NO LOCAL DE TRABALHO",risks,24,start-300,547,170,fonts,{size:6.6});
    drawSection(p1,"MEDIDAS PREVENTIVAS",measures,24,start-475,547,120,fonts,{size:6.8});
    drawSection(p2,"OBRIGAÇÕES DO PROFISSIONAL",obligations,24,780,547,330,fonts,{size:6.8});
    drawSection(p2,"EQUIPAMENTOS DE PROTEÇÃO INDIVIDUAL — EPI",epi,24,444,547,155,fonts,{size:6.6});
    drawSection(p2,"TERMO DE RESPONSABILIDADE",term,24,283,547,135,fonts,{size:6.2});
    const admission=formatDate(pick(record.employee,["ADMISSAO","ADMISSÃO","DATA DE ADMISSAO","DATA DE ADMISSÃO"]));
    drawSection(p2,"DECLARAÇÃO DO PROFISSIONAL",`Declaro que estou ciente das regras, diretrizes e penalidades previstas nesta Ordem de Serviço de Segurança e Saúde.\n\nLocal e Data: Itaboraí, RJ, ${admission || "____/____/________"}\n\nAssinatura:`,24,142,547,105,fonts,{size:7});
    pdf.setTitle(`OS - ${pick(record.employee,["NOME"])}`); pdf.setAuthor("Consórcio HC4"); pdf.setSubject("Ordem de Serviço de Segurança e Saúde");
    return new Uint8Array(await pdf.save());
  }

  async function generateAll() {
    if (!state.ready.length) return;
    els.generateButton.disabled = true; showMessage("");
    try {
      const logo = await loadLogo(); const generated = [];
      for (let i=0;i<state.ready.length;i++) {
        const item=state.ready[i], name=pick(item.employee,["NOME","COLABORADOR"]), registration=pick(item.employee,["MATRICULA","MATRÍCULA"]);
        setProgress(i,state.ready.length,`Gerando ${i+1} de ${state.ready.length}: ${name}`);
        const bytes=await createPdf(item,logo); generated.push({bytes,filename:`OS_${registration ? `${registration}_` : ""}${safeName(name)}.pdf`});
        await new Promise(requestAnimationFrame);
      }
      setProgress(state.ready.length,state.ready.length,"Montando o pacote final…");
      if (generated.length===1) download(generated[0].bytes,generated[0].filename,"application/pdf");
      else {
        const zip=new JSZip(); const folder=zip.folder("OS_INDIVIDUAIS"); generated.forEach((file)=>folder.file(file.filename,file.bytes));
        const merged=await PDFLib.PDFDocument.create();
        for(const file of generated){const source=await PDFLib.PDFDocument.load(file.bytes); const pages=await merged.copyPages(source,source.getPageIndices()); pages.forEach((page)=>merged.addPage(page));}
        zip.file("OS_LOTE_IMPRESSAO_FRENTE_E_VERSO.pdf",await merged.save());
        if(state.missing.length) zip.file("FUNCOES_NAO_LOCALIZADAS.txt",state.missing.map((item)=>`${item.name || "SEM NOME"} | ${item.role}`).join("\r\n"));
        download(await zip.generateAsync({type:"blob"}),`OS_HC4_LOTE_${new Date().toISOString().slice(0,10)}.zip`,"application/zip");
      }
      showMessage(`${generated.length} ordem(ns) de serviço gerada(s) com sucesso.${state.missing.length ? ` ${state.missing.length} registro(s) ficaram no relatório de inconsistências.` : ""}`);
    } catch(error){console.error(error); showMessage("Ocorreu um erro ao gerar os PDFs. Recarregue a página e tente novamente.",true);}
    finally{els.generateButton.disabled=!state.ready.length; setTimeout(()=>{els.progress.hidden=true;},1400);}
  }

  els.fileInput.addEventListener("change",(event)=>handleFiles(event.target.files));
  ["dragenter","dragover"].forEach((name)=>els.dropzone.addEventListener(name,(event)=>{event.preventDefault();els.dropzone.classList.add("dragging");}));
  ["dragleave","drop"].forEach((name)=>els.dropzone.addEventListener(name,(event)=>{event.preventDefault();els.dropzone.classList.remove("dragging");}));
  els.dropzone.addEventListener("drop",(event)=>handleFiles(event.dataTransfer.files));
  els.dropzone.addEventListener("keydown",(event)=>{if(event.key==="Enter"||event.key===" "){event.preventDefault();els.fileInput.click();}});
  els.toggleMissing.addEventListener("click",()=>{els.missingPanel.hidden=!els.missingPanel.hidden;});
  els.generateButton.addEventListener("click",generateAll);
  els.clearButton.addEventListener("click",async()=>{await clearLocal();Object.assign(state,{employees:[],osBase:[],ready:[],missing:[],files:[]});render();showMessage("Dados locais removidos.");});
  loadLocal().catch(()=>render()); render();
})();
