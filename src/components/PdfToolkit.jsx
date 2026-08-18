
"use client";

import { useEffect, useRef } from "react";
import * as PDFLib from "pdf-lib";
let pdfjsLib = null;
let pdfjsLoadPromise = null;

async function getPdfJs() {
  if (pdfjsLib) return pdfjsLib;
  if (!pdfjsLoadPromise) {
    pdfjsLoadPromise = import("pdfjs-dist/legacy/build/pdf")
      .then((mod) => {
        pdfjsLib = mod.default ?? mod;
        pdfjsLib.GlobalWorkerOptions.workerSrc =
          "https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js";
        return pdfjsLib;
      });
  }
  return pdfjsLoadPromise;
}
import JSZip from "jszip";
import Tesseract from "tesseract.js";
import * as XLSX from "xlsx";

export default function PdfToolkit() {
  const initialized = useRef(false);

  useEffect(() => {
    if (initialized.current) return;
    initialized.current = true;

/* ============================== DATA ============================== */
const TOOLS = [
  { cat: "Organize", items: [
    { id:"merge", name:"Merge PDF", icon:"⊕", desc:"Combine multiple PDF files into a single document, in the order you choose." },
    { id:"split", name:"Split PDF", icon:"⊟", desc:"Break a PDF into separate files using page ranges." },
    { id:"reorder", name:"Reorder Pages", icon:"⇅", desc:"Change the order of pages in a PDF." },
    { id:"delete", name:"Delete Pages", icon:"✕", desc:"Remove specific pages from a PDF and download the result." },
    { id:"extract", name:"Extract Pages", icon:"⤓", desc:"Pull out selected pages into a brand-new PDF." },
    { id:"rotate", name:"Rotate PDF", icon:"↻", desc:"Rotate all or selected pages 90°, 180°, or 270°." },
  ]},
  { cat: "Convert", items: [
    { id:"img2pdf", name:"JPG/PNG to PDF", icon:"🖼", desc:"Turn one or more images into a single PDF document." },
    { id:"pdf2img", name:"PDF to JPG", icon:"▤", desc:"Render each page of a PDF as a downloadable JPG image." },
    { id:"pdf2word", name:"PDF to Word", icon:"W", desc:"Extract a PDF's text into an editable Word document." },
    { id:"pdf2excel", name:"PDF to Excel", icon:"X", desc:"Extract tabular text from a PDF into a spreadsheet." },
  ]},
  { cat: "Optimize", items: [
    { id:"compress", name:"Compress PDF", icon:"⇩", desc:"Shrink a PDF's file size by re-encoding each page as an optimized image." },
  ]},
  { cat: "Advanced", items: [
    { id:"ocr", name:"OCR PDF", icon:"◎", desc:"Recognize text in a scanned PDF and produce a searchable copy." },
    { id:"compare", name:"Compare PDF", icon:"⇄", desc:"See what changed in the text between two versions of a PDF." },
    { id:"batch", name:"Batch Processing", icon:"▦", desc:"Apply one operation — rotate, watermark, or compress — to many PDFs at once." },
    { id:"editor", name:"Advanced PDF Editor", icon:"✏", desc:"A single freeform canvas for combining text, images, shapes, and signatures with undo/redo.", soon:true,
      soonReason:"Watermark, Add Text, Add Image, and Signature already cover single-object placement on a page. A true freeform editor — multiple objects on one canvas, drag-to-move, layering, and undo/redo history — is a meaningfully larger piece of state-management work, so it's held for a proper build rather than shipped as a thin wrapper around the existing tools." },
  ]},
  { cat: "Edit", items: [
    { id:"watermark", name:"Watermark", icon:"◈", desc:"Stamp a text watermark across every page, or just the ones you choose." },
    { id:"addtext", name:"Add Text", icon:"T", desc:"Place a short line of text anywhere on a page." },
    { id:"addimage", name:"Add Image", icon:"▣", desc:"Place an image — a logo or stamp — anywhere on a page." },
    { id:"signature", name:"Signature", icon:"✎", desc:"Draw, type, or upload a signature and place it on a page." },
    { id:"metadata", name:"Metadata", icon:"ⓘ", desc:"View and edit a PDF's title, author, subject, keywords, and creator." },
  ]},
  { cat: "Security", items: [
    { id:"protect", name:"Password Protect", icon:"🔒", desc:"Add a password to encrypt a PDF.", soon:true,
      soonReason:"The libraries powering this toolkit (pdf-lib, pdf.js) can read and rewrite PDF content but don't implement the PDF encryption standard. Adding genuine password protection means bringing in a dedicated encryption engine (for example a WebAssembly build of QPDF) rather than faking a \"protected\" file that isn't actually encrypted." },
  ]},
];
const ALL_TOOLS = TOOLS.flatMap(g => g.items);
const COLOR_SWATCHES = ["#0F172A","#DC2626","#2563EB","#16A34A","#F59E0B","#FFFFFF"];

/* ============================== STATE ============================== */
let currentTool = "merge";
let toolState = {};

/* ============================== HELPERS ============================== */
function formatBytes(bytes){
  if (bytes === 0) return "0 B";
  const k = 1024, sizes = ["B","KB","MB","GB"];
  const i = Math.floor(Math.log(bytes)/Math.log(k));
  return `${(bytes/Math.pow(k,i)).toFixed(i===0?0:1)} ${sizes[i]}`;
}
function downloadBlob(blob, filename){
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url; a.download = filename;
  document.body.appendChild(a); a.click(); a.remove();
  setTimeout(()=>URL.revokeObjectURL(url), 4000);
}
function esc(s){
  return String(s).replace(/[&<>"']/g, c => ({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]));
}
function parseRanges(str, maxPage){
  const cleaned = (str||"").trim();
  if (!cleaned) throw new Error("Enter at least one page or range.");
  const parts = cleaned.split(",").map(p=>p.trim()).filter(Boolean);
  const pages = new Set();
  for (const part of parts){
    const m = part.match(/^(\d+)\s*-\s*(\d+)$/);
    if (m){
      let a = parseInt(m[1],10), b = parseInt(m[2],10);
      if (a > b) [a,b] = [b,a];
      for (let i=a;i<=b;i++) pages.add(i);
    } else if (/^\d+$/.test(part)){
      pages.add(parseInt(part,10));
    } else {
      throw new Error(`"${part}" isn't a valid page or range (try "1-3" or "5").`);
    }
  }
  const arr = [...pages].sort((a,b)=>a-b);
  if (arr.some(p => p < 1 || p > maxPage)){
    throw new Error(`Pages must be between 1 and ${maxPage}.`);
  }
  if (arr.length === 0) throw new Error("Enter at least one page or range.");
  return arr;
}
function fileKey(f){ return f.name+"_"+f.size+"_"+f.lastModified; }
function hexToRgb01(hex){
  const n = parseInt(hex.replace("#",""),16);
  return { r:((n>>16)&255)/255, g:((n>>8)&255)/255, b:(n&255)/255 };
}
function fileToDataURL(f){
  return new Promise((res,rej)=>{
    const r = new FileReader();
    r.onload = ()=>res(r.result);
    r.onerror = ()=>rej(new Error("Couldn't read that image file."));
    r.readAsDataURL(f);
  });
}
function loadImageEl(src){
  return new Promise((res,rej)=>{
    const img = new Image();
    img.onload = ()=>res(img);
    img.onerror = ()=>rej(new Error("Couldn't load that image."));
    img.src = src;
  });
}

/* ============================== RENDER: SIDEBAR ============================== */
function renderSidebar(){
  const sb = document.getElementById("sidebar");
  let html = `<div class="brand"><div class="brand-mark">PT</div><div class="brand-name">PDF Toolkit</div><div class="brand-version">V3</div></div>`;
  for (const group of TOOLS){
    html += `<div class="cat-label">${esc(group.cat)}</div>`;
    for (const t of group.items){
      html += `<div class="nav-item ${t.id===currentTool?'active':''}" data-tool="${t.id}">
        <span class="nav-icon">${t.icon}</span><span>${esc(t.name)}</span>
        ${t.soon ? `<span class="nav-soon">SOON</span>` : ``}
      </div>`;
    }
  }
  sb.innerHTML = html;
  sb.querySelectorAll(".nav-item").forEach(el=>{
    el.addEventListener("click", ()=>{ currentTool = el.dataset.tool; renderMain(); renderSidebar(); });
  });
}

/* ============================== STATE INIT ============================== */
function getState(){
  if (!toolState[currentTool]){
    toolState[currentTool] = { files: [], status:null, statusMsg:"", options:{} };
  }
  return toolState[currentTool];
}

/* ============================== RENDER: MAIN ============================== */
function renderMain(){
  const tool = ALL_TOOLS.find(t=>t.id===currentTool);
  const main = document.getElementById("main");

  if (tool.soon){
    main.innerHTML = `
      <div class="tool-header">
        <h1 class="tool-title">${esc(tool.name)}</h1>
        <p class="tool-desc">${esc(tool.desc)}</p>
      </div>
      <div class="panel">
        <div class="soon-panel">
          <div class="soon-badge">COMING SOON</div>
          <div class="soon-title">${esc(tool.desc)}</div>
          <div class="soon-body">${esc(tool.soonReason || "This feature needs more groundwork than a quick pass allows, so it's marked coming soon rather than shipped half-working.")}</div>
        </div>
      </div>`;
    return;
  }

  main.innerHTML = `
    <div class="tool-header">
      <h1 class="tool-title">${esc(tool.name)}</h1>
      <p class="tool-desc">${esc(tool.desc)}</p>
    </div>
    <div class="panel">
      <div id="dropzone" class="dropzone">
        <div class="dropzone-icon">📄</div>
        <div class="dropzone-title">Drop ${multiFile(tool.id)?'files':'a file'} here, or click to browse</div>
        <div class="dropzone-sub">${acceptHint(tool.id)}</div>
        <input type="file" id="fileInput" style="display:none" ${multiFile(tool.id)?'multiple':''} accept="${acceptAttr(tool.id)}" />
      </div>
      <div id="fileList" class="file-list"></div>
      <div id="reorderList" class="file-list"></div>
      <div id="optionsArea"></div>
      <div id="actionArea"></div>
      <div id="statusArea"></div>
      <div id="resultArea"></div>
      <div class="privacy-note">🔒 Files are processed entirely in your browser and are never uploaded to a server.</div>
    </div>
  `;

  const dz = document.getElementById("dropzone");
  const input = document.getElementById("fileInput");
  dz.addEventListener("click", ()=>input.click());
  dz.addEventListener("dragover", e=>{ e.preventDefault(); dz.classList.add("drag"); });
  dz.addEventListener("dragleave", ()=> dz.classList.remove("drag"));
  dz.addEventListener("drop", e=>{
    e.preventDefault(); dz.classList.remove("drag");
    handleFiles(e.dataTransfer.files, tool.id);
  });
  input.addEventListener("change", e=> handleFiles(e.target.files, tool.id));

  renderFileList(tool);
  renderOptions(tool);
  renderAction(tool);
  renderStatus();
}

function multiFile(id){ return id==="merge" || id==="img2pdf" || id==="batch" || id==="compare"; }
function acceptAttr(id){
  if (id==="img2pdf") return "image/jpeg,image/png";
  return "application/pdf";
}
function acceptHint(id){
  if (id==="img2pdf") return "JPG or PNG images, up to 20 MB each";
  return "PDF files, up to 50 MB each";
}

/* ============================== FILE HANDLING (primary PDF/image files) ============================== */
async function handleFiles(fileListRaw, toolId){
  const s = getState();
  const incoming = Array.from(fileListRaw);
  const isImg = toolId === "img2pdf";
  const maxSize = isImg ? 20*1024*1024 : 50*1024*1024;
  const errors = [];

  for (const f of incoming){
    if (isImg && !["image/jpeg","image/png"].includes(f.type)){
      errors.push(`${f.name}: unsupported format (only JPG/PNG allowed).`); continue;
    }
    if (!isImg && f.type !== "application/pdf" && !f.name.toLowerCase().endsWith(".pdf")){
      errors.push(`${f.name}: not a PDF file.`); continue;
    }
    if (f.size === 0){ errors.push(`${f.name}: file is empty.`); continue; }
    if (f.size > maxSize){ errors.push(`${f.name}: exceeds ${formatBytes(maxSize)} limit.`); continue; }
    if (s.files.some(existing => fileKey(existing)===fileKey(f))){
      errors.push(`${f.name}: already added.`); continue;
    }
    if (toolId === "compare" && s.files.length >= 2){
      errors.push(`${f.name}: only two files can be compared — remove one first.`); continue;
    }
    if (!multiFile(toolId)){ s.files = []; s.options = {}; } // single-file tools replace selection & reset options
    if (!isImg){
      try {
        const buf = await f.arrayBuffer();
        await PDFLib.PDFDocument.load(buf, { ignoreEncryption:true });
        s.files.push(f);
      } catch(e){
        errors.push(`${f.name}: couldn't be read — the file may be corrupted or password-protected.`);
      }
    } else {
      s.files.push(f);
    }
  }

  s.status = errors.length ? "error" : s.status;
  s.statusMsg = errors.length ? errors.join(" ") : "";

  // Tool-specific setup once a single primary PDF is loaded
  if (s.files.length === 1 && !isImg){
    if (toolId === "reorder") await initReorder(s);
    if (toolId === "metadata") await initMetadata(s);
  }
  renderMain();
}

function removeFile(idx){
  const s = getState();
  s.files.splice(idx,1);
  s.options = {};
  renderMain();
}
function moveFile(idx, dir){
  const s = getState();
  const j = idx+dir;
  if (j<0 || j>=s.files.length) return;
  [s.files[idx], s.files[j]] = [s.files[j], s.files[idx]];
  renderMain();
}

async function renderFileList(tool){
  const s = getState();
  const el = document.getElementById("fileList");
  if (s.files.length === 0){ el.innerHTML = ""; return; }
  if (tool.id === "reorder"){ el.innerHTML = ""; return; } // page list shown separately

  let rows = "";
  for (let i=0;i<s.files.length;i++){
    const f = s.files[i];
    const ext = f.name.split(".").pop().toUpperCase().slice(0,4);
    rows += `
      <div class="file-row">
        <div class="file-icon">${esc(ext)}</div>
        <div class="file-meta">
          <div class="file-name">${esc(f.name)}</div>
          <div class="file-sub">${formatBytes(f.size)}</div>
        </div>
        <div class="file-actions">
          ${multiFile(tool.id) ? `
            <button class="icon-btn" data-act="up" data-idx="${i}" ${i===0?'disabled':''} title="Move up">↑</button>
            <button class="icon-btn" data-act="down" data-idx="${i}" ${i===s.files.length-1?'disabled':''} title="Move down">↓</button>
          ` : ``}
          <button class="icon-btn" data-act="remove" data-idx="${i}" title="Remove">✕</button>
        </div>
      </div>`;
  }
  el.innerHTML = rows;
  el.querySelectorAll("[data-act='remove']").forEach(b=>b.addEventListener("click", ()=>removeFile(+b.dataset.idx)));
  el.querySelectorAll("[data-act='up']").forEach(b=>b.addEventListener("click", ()=>moveFile(+b.dataset.idx,-1)));
  el.querySelectorAll("[data-act='down']").forEach(b=>b.addEventListener("click", ()=>moveFile(+b.dataset.idx,1)));

  if (tool.id !== "img2pdf"){
    for (let i=0;i<s.files.length;i++){
      const f = s.files[i];
      try{
        const buf = await f.arrayBuffer();
        const doc = await PDFLib.PDFDocument.load(buf, { ignoreEncryption:true });
        const subEl = el.querySelectorAll(".file-sub")[i];
        if (subEl) subEl.textContent = `${formatBytes(f.size)} · ${doc.getPageCount()} page${doc.getPageCount()!==1?'s':''}`;
      }catch(e){ /* leave as-is */ }
    }
  }
}

/* ============================== REORDER PAGES ============================== */
async function initReorder(s){
  const buf = await s.files[0].arrayBuffer();
  const doc = await PDFLib.PDFDocument.load(buf, { ignoreEncryption:true });
  s.options.maxPage = doc.getPageCount();
  s.options.order = Array.from({length:s.options.maxPage}, (_,i)=>i+1);
}
function renderReorderList(){
  const s = getState();
  const el = document.getElementById("reorderList");
  if (currentTool !== "reorder" || !s.options.order){ if(el) el.innerHTML=""; return; }
  let rows = "";
  s.options.order.forEach((pageNum, i)=>{
    rows += `
      <div class="file-row">
        <div class="file-icon">${pageNum}</div>
        <div class="file-meta"><div class="file-name">Page ${pageNum}</div></div>
        <div class="file-actions">
          <button class="icon-btn" data-act="up" data-idx="${i}" ${i===0?'disabled':''} title="Move up">↑</button>
          <button class="icon-btn" data-act="down" data-idx="${i}" ${i===s.options.order.length-1?'disabled':''} title="Move down">↓</button>
        </div>
      </div>`;
  });
  el.innerHTML = rows;
  el.querySelectorAll("[data-act='up']").forEach(b=>b.addEventListener("click", ()=>{
    const i = +b.dataset.idx; [s.options.order[i-1],s.options.order[i]] = [s.options.order[i],s.options.order[i-1]];
    renderReorderList();
  }));
  el.querySelectorAll("[data-act='down']").forEach(b=>b.addEventListener("click", ()=>{
    const i = +b.dataset.idx; [s.options.order[i+1],s.options.order[i]] = [s.options.order[i],s.options.order[i+1]];
    renderReorderList();
  }));
}

/* ============================== METADATA INIT ============================== */
async function initMetadata(s){
  const buf = await s.files[0].arrayBuffer();
  const doc = await PDFLib.PDFDocument.load(buf, { ignoreEncryption:true });
  s.options.title = doc.getTitle() || "";
  s.options.author = doc.getAuthor() || "";
  s.options.subject = doc.getSubject() || "";
  s.options.keywords = (doc.getKeywords() || "");
  s.options.creator = doc.getCreator() || "";
}

/* ============================== OPTIONS PER TOOL ============================== */
function renderOptions(tool){
  const s = getState();
  const el = document.getElementById("optionsArea");
  el.innerHTML = "";
  renderReorderList();

  if (tool.id === "reorder"){
    if (s.files.length === 0){ return; }
    el.innerHTML = `<div class="field hint">Use the arrows above to set the new page order, then reorder below.</div>`;
    return;
  }

  if (s.files.length === 0) return;

  if (tool.id === "split" || tool.id === "extract"){
    el.innerHTML = `
      <div class="field">
        <label for="rangeInput">${tool.id==="split" ? "Page ranges (each range becomes its own file)" : "Pages to extract"}</label>
        <input type="text" id="rangeInput" placeholder="e.g. 1-3, 5, 8-10" value="${esc(s.options.ranges||'')}" />
        <div class="hint">${tool.id==="split" ? "Separate ranges with commas — each range is exported as a separate PDF." : "These pages will be combined, in order, into one new PDF."}</div>
      </div>`;
    document.getElementById("rangeInput").addEventListener("input", e=> s.options.ranges = e.target.value);
  }

  if (tool.id === "delete"){
    el.innerHTML = `
      <div class="field">
        <label for="rangeInput">Pages to delete</label>
        <input type="text" id="rangeInput" placeholder="e.g. 2, 4-6" value="${esc(s.options.ranges||'')}" />
        <div class="hint">All other pages are kept. You can't delete every page in the document.</div>
      </div>`;
    document.getElementById("rangeInput").addEventListener("input", e=> s.options.ranges = e.target.value);
  }

  if (tool.id === "rotate"){
    if (!s.options.angle) s.options.angle = 90;
    if (!s.options.scope) s.options.scope = "all";
    el.innerHTML = `
      <div class="field">
        <label>Rotation</label>
        <div class="chip-group" id="angleChips">
          ${[90,180,270].map(a=>`<div class="chip ${s.options.angle===a?'active':''}" data-angle="${a}">${a===270?'90° CCW':a+'° CW'}</div>`).join("")}
        </div>
      </div>
      <div class="field">
        <label>Apply to</label>
        <div class="chip-group" id="scopeChips">
          <div class="chip ${s.options.scope==='all'?'active':''}" data-scope="all">All pages</div>
          <div class="chip ${s.options.scope==='selected'?'active':''}" data-scope="selected">Selected pages</div>
        </div>
      </div>
      ${s.options.scope==='selected' ? `
      <div class="field">
        <label for="rangeInput">Pages</label>
        <input type="text" id="rangeInput" placeholder="e.g. 1, 3-4" value="${esc(s.options.ranges||'')}" />
      </div>` : ``}
    `;
    el.querySelectorAll("[data-angle]").forEach(c=>c.addEventListener("click", ()=>{ s.options.angle=+c.dataset.angle; renderOptions(tool); }));
    el.querySelectorAll("[data-scope]").forEach(c=>c.addEventListener("click", ()=>{ s.options.scope=c.dataset.scope; renderOptions(tool); }));
    const ri = document.getElementById("rangeInput");
    if (ri) ri.addEventListener("input", e=> s.options.ranges = e.target.value);
  }

  if (tool.id === "img2pdf"){
    if (!s.options.pageSize) s.options.pageSize = "a4";
    if (!s.options.orientation) s.options.orientation = "portrait";
    if (!s.options.margin) s.options.margin = "small";
    el.innerHTML = `
      <div class="row">
        <div class="field col">
          <label>Page size</label>
          <select id="pageSize">
            <option value="a4" ${s.options.pageSize==='a4'?'selected':''}>A4</option>
            <option value="letter" ${s.options.pageSize==='letter'?'selected':''}>Letter</option>
            <option value="original" ${s.options.pageSize==='original'?'selected':''}>Original image size</option>
          </select>
        </div>
        <div class="field col">
          <label>Orientation</label>
          <select id="orientation" ${s.options.pageSize==='original'?'disabled':''}>
            <option value="portrait" ${s.options.orientation==='portrait'?'selected':''}>Portrait</option>
            <option value="landscape" ${s.options.orientation==='landscape'?'selected':''}>Landscape</option>
          </select>
        </div>
        <div class="field col">
          <label>Margin</label>
          <select id="margin">
            <option value="none" ${s.options.margin==='none'?'selected':''}>None</option>
            <option value="small" ${s.options.margin==='small'?'selected':''}>Small</option>
            <option value="medium" ${s.options.margin==='medium'?'selected':''}>Medium</option>
            <option value="large" ${s.options.margin==='large'?'selected':''}>Large</option>
          </select>
        </div>
      </div>`;
    document.getElementById("pageSize").addEventListener("change", e=>{ s.options.pageSize=e.target.value; renderOptions(tool); });
    document.getElementById("orientation").addEventListener("change", e=> s.options.orientation=e.target.value);
    document.getElementById("margin").addEventListener("change", e=> s.options.margin=e.target.value);
  }

  if (tool.id === "pdf2img"){
    if (!s.options.quality) s.options.quality = "standard";
    if (!s.options.scope) s.options.scope = "all";
    el.innerHTML = `
      <div class="field">
        <label>Quality</label>
        <div class="chip-group">
          <div class="chip ${s.options.quality==='standard'?'active':''}" data-q="standard">Standard</div>
          <div class="chip ${s.options.quality==='high'?'active':''}" data-q="high">High</div>
        </div>
      </div>
      <div class="field">
        <label>Pages</label>
        <div class="chip-group">
          <div class="chip ${s.options.scope==='all'?'active':''}" data-scope="all">All pages</div>
          <div class="chip ${s.options.scope==='selected'?'active':''}" data-scope="selected">Selected pages</div>
        </div>
      </div>
      ${s.options.scope==='selected' ? `
      <div class="field">
        <label for="rangeInput">Pages</label>
        <input type="text" id="rangeInput" placeholder="e.g. 1, 3-4" value="${esc(s.options.ranges||'')}" />
      </div>` : ``}
    `;
    el.querySelectorAll("[data-q]").forEach(c=>c.addEventListener("click", ()=>{ s.options.quality=c.dataset.q; renderOptions(tool); }));
    el.querySelectorAll("[data-scope]").forEach(c=>c.addEventListener("click", ()=>{ s.options.scope=c.dataset.scope; renderOptions(tool); }));
    const ri = document.getElementById("rangeInput");
    if (ri) ri.addEventListener("input", e=> s.options.ranges = e.target.value);
  }

  if (tool.id === "compress"){
    if (!s.options.level) s.options.level = "medium";
    el.innerHTML = `
      <div class="field">
        <label>Compression level</label>
        <div class="chip-group">
          <div class="chip ${s.options.level==='low'?'active':''}" data-lv="low">Low (best quality)</div>
          <div class="chip ${s.options.level==='medium'?'active':''}" data-lv="medium">Medium</div>
          <div class="chip ${s.options.level==='high'?'active':''}" data-lv="high">High (smallest file)</div>
        </div>
        <div class="hint">Each page is re-rendered as an optimized image, which shrinks file size significantly for image-heavy or scanned PDFs — but text is no longer selectable in the result. That trade-off is how most browser-based compressors work; it's disclosed here rather than hidden.</div>
      </div>`;
    el.querySelectorAll("[data-lv]").forEach(c=>c.addEventListener("click", ()=>{ s.options.level=c.dataset.lv; renderOptions(tool); }));
  }

  if (tool.id === "watermark"){
    if (!s.options.text) s.options.text = "CONFIDENTIAL";
    if (s.options.fontSize===undefined) s.options.fontSize = 48;
    if (s.options.opacity===undefined) s.options.opacity = 30;
    if (s.options.rotation===undefined) s.options.rotation = 45;
    if (!s.options.position) s.options.position = "center";
    if (!s.options.scope) s.options.scope = "all";
    el.innerHTML = `
      <div class="field">
        <label for="wmText">Watermark text</label>
        <input type="text" id="wmText" value="${esc(s.options.text)}" maxlength="60" />
      </div>
      <div class="row">
        <div class="field col">
          <label for="wmSize">Font size (${s.options.fontSize}pt)</label>
          <input type="number" id="wmSize" min="8" max="150" value="${s.options.fontSize}" />
        </div>
        <div class="field col">
          <label for="wmOpacity">Opacity (${s.options.opacity}%)</label>
          <input type="number" id="wmOpacity" min="5" max="100" value="${s.options.opacity}" />
        </div>
        <div class="field col">
          <label for="wmRotation">Rotation (${s.options.rotation}°)</label>
          <input type="number" id="wmRotation" min="0" max="359" value="${s.options.rotation}" />
        </div>
      </div>
      <div class="field">
        <label>Position</label>
        <div class="chip-group">
          ${["center","top-left","top-right","bottom-left","bottom-right"].map(p=>`<div class="chip ${s.options.position===p?'active':''}" data-pos="${p}">${p.replace('-',' ')}</div>`).join("")}
        </div>
      </div>
      <div class="field">
        <label>Apply to</label>
        <div class="chip-group">
          <div class="chip ${s.options.scope==='all'?'active':''}" data-scope="all">All pages</div>
          <div class="chip ${s.options.scope==='selected'?'active':''}" data-scope="selected">Selected pages</div>
        </div>
      </div>
      ${s.options.scope==='selected' ? `
      <div class="field">
        <label for="rangeInput">Pages</label>
        <input type="text" id="rangeInput" placeholder="e.g. 1, 3-4" value="${esc(s.options.ranges||'')}" />
      </div>` : ``}
    `;
    document.getElementById("wmText").addEventListener("input", e=> s.options.text = e.target.value);
    document.getElementById("wmSize").addEventListener("input", e=> s.options.fontSize = +e.target.value);
    document.getElementById("wmOpacity").addEventListener("input", e=> s.options.opacity = +e.target.value);
    document.getElementById("wmRotation").addEventListener("input", e=> s.options.rotation = +e.target.value);
    el.querySelectorAll("[data-pos]").forEach(c=>c.addEventListener("click", ()=>{ s.options.position=c.dataset.pos; renderOptions(tool); }));
    el.querySelectorAll("[data-scope]").forEach(c=>c.addEventListener("click", ()=>{ s.options.scope=c.dataset.scope; renderOptions(tool); }));
    const ri = document.getElementById("rangeInput");
    if (ri) ri.addEventListener("input", e=> s.options.ranges = e.target.value);
  }

  if (tool.id === "addtext"){
    if (!s.options.text) s.options.text = "";
    if (!s.options.page) s.options.page = 1;
    if (s.options.fontSize===undefined) s.options.fontSize = 24;
    if (!s.options.color) s.options.color = "#0F172A";
    if (s.options.xPct===undefined) s.options.xPct = 10;
    if (s.options.yPct===undefined) s.options.yPct = 10;
    el.innerHTML = `
      <div class="field">
        <label for="atText">Text</label>
        <input type="text" id="atText" value="${esc(s.options.text)}" placeholder="Type the text to place on the page" maxlength="200" />
      </div>
      <div class="row">
        <div class="field col">
          <label for="atPage">Page (1–${s.pageCount||'?'})</label>
          <input type="number" id="atPage" min="1" value="${s.options.page}" />
        </div>
        <div class="field col">
          <label for="atSize">Font size</label>
          <input type="number" id="atSize" min="6" max="200" value="${s.options.fontSize}" />
        </div>
      </div>
      <div class="field">
        <label>Color</label>
        <div class="chip-group">
          ${COLOR_SWATCHES.map(c=>`<div class="swatch ${s.options.color===c?'active':''}" data-color="${c}" style="background:${c};box-shadow:inset 0 0 0 1px var(--border);"></div>`).join("")}
        </div>
      </div>
      <div class="row">
        <div class="field col">
          <label for="atX">Horizontal position (${s.options.xPct}% from left)</label>
          <input type="number" id="atX" min="0" max="100" value="${s.options.xPct}" />
        </div>
        <div class="field col">
          <label for="atY">Vertical position (${s.options.yPct}% from top)</label>
          <input type="number" id="atY" min="0" max="100" value="${s.options.yPct}" />
        </div>
      </div>
    `;
    document.getElementById("atText").addEventListener("input", e=> s.options.text = e.target.value);
    document.getElementById("atPage").addEventListener("input", e=> s.options.page = +e.target.value);
    document.getElementById("atSize").addEventListener("input", e=> s.options.fontSize = +e.target.value);
    document.getElementById("atX").addEventListener("input", e=> s.options.xPct = +e.target.value);
    document.getElementById("atY").addEventListener("input", e=> s.options.yPct = +e.target.value);
    el.querySelectorAll("[data-color]").forEach(c=>c.addEventListener("click", ()=>{ s.options.color=c.dataset.color; renderOptions(tool); }));
    loadPageCount(s);
  }

  if (tool.id === "addimage"){
    if (!s.options.page) s.options.page = 1;
    if (s.options.widthPct===undefined) s.options.widthPct = 30;
    if (s.options.xPct===undefined) s.options.xPct = 35;
    if (s.options.yPct===undefined) s.options.yPct = 40;
    if (s.options.opacity===undefined) s.options.opacity = 100;
    el.innerHTML = `
      <div class="field">
        <label>Image</label>
        <button class="btn btn-secondary" id="pickImgBtn" type="button">Choose image…</button>
        <input type="file" id="imgPicker" accept="image/png,image/jpeg" style="display:none" />
        <div id="imgPreview"></div>
      </div>
      <div class="row">
        <div class="field col">
          <label for="aiPage">Page (1–${s.pageCount||'?'})</label>
          <input type="number" id="aiPage" min="1" value="${s.options.page}" />
        </div>
        <div class="field col">
          <label for="aiWidth">Width (${s.options.widthPct}% of page)</label>
          <input type="number" id="aiWidth" min="2" max="100" value="${s.options.widthPct}" />
        </div>
        <div class="field col">
          <label for="aiOpacity">Opacity (${s.options.opacity}%)</label>
          <input type="number" id="aiOpacity" min="5" max="100" value="${s.options.opacity}" />
        </div>
      </div>
      <div class="row">
        <div class="field col">
          <label for="aiX">Horizontal position (${s.options.xPct}% from left)</label>
          <input type="number" id="aiX" min="0" max="100" value="${s.options.xPct}" />
        </div>
        <div class="field col">
          <label for="aiY">Vertical position (${s.options.yPct}% from top)</label>
          <input type="number" id="aiY" min="0" max="100" value="${s.options.yPct}" />
        </div>
      </div>
    `;
    renderAssetPreview("imgPreview", s.options.assetDataUrl);
    document.getElementById("pickImgBtn").addEventListener("click", ()=> document.getElementById("imgPicker").click());
    document.getElementById("imgPicker").addEventListener("change", e=> handleAssetPick(e, tool));
    document.getElementById("aiPage").addEventListener("input", e=> s.options.page = +e.target.value);
    document.getElementById("aiWidth").addEventListener("input", e=> s.options.widthPct = +e.target.value);
    document.getElementById("aiOpacity").addEventListener("input", e=> s.options.opacity = +e.target.value);
    document.getElementById("aiX").addEventListener("input", e=> s.options.xPct = +e.target.value);
    document.getElementById("aiY").addEventListener("input", e=> s.options.yPct = +e.target.value);
    loadPageCount(s);
  }

  if (tool.id === "signature"){
    if (!s.options.sigMode) s.options.sigMode = "draw";
    if (!s.options.page) s.options.page = 1;
    if (s.options.widthPct===undefined) s.options.widthPct = 25;
    if (s.options.xPct===undefined) s.options.xPct = 60;
    if (s.options.yPct===undefined) s.options.yPct = 80;
    el.innerHTML = `
      <div class="field">
        <label>Create signature</label>
        <div class="chip-group">
          <div class="chip ${s.options.sigMode==='draw'?'active':''}" data-mode="draw">Draw</div>
          <div class="chip ${s.options.sigMode==='type'?'active':''}" data-mode="type">Type</div>
          <div class="chip ${s.options.sigMode==='upload'?'active':''}" data-mode="upload">Upload</div>
        </div>
      </div>
      <div id="sigModeArea"></div>
      <div id="imgPreview"></div>
      <div class="row" style="margin-top:6px;">
        <div class="field col">
          <label for="sgPage">Page (1–${s.pageCount||'?'})</label>
          <input type="number" id="sgPage" min="1" value="${s.options.page}" />
        </div>
        <div class="field col">
          <label for="sgWidth">Width (${s.options.widthPct}% of page)</label>
          <input type="number" id="sgWidth" min="5" max="100" value="${s.options.widthPct}" />
        </div>
      </div>
      <div class="row">
        <div class="field col">
          <label for="sgX">Horizontal position (${s.options.xPct}% from left)</label>
          <input type="number" id="sgX" min="0" max="100" value="${s.options.xPct}" />
        </div>
        <div class="field col">
          <label for="sgY">Vertical position (${s.options.yPct}% from top)</label>
          <input type="number" id="sgY" min="0" max="100" value="${s.options.yPct}" />
        </div>
      </div>
    `;
    el.querySelectorAll("[data-mode]").forEach(c=>c.addEventListener("click", ()=>{ s.options.sigMode=c.dataset.mode; renderOptions(tool); }));
    document.getElementById("sgPage").addEventListener("input", e=> s.options.page = +e.target.value);
    document.getElementById("sgWidth").addEventListener("input", e=> s.options.widthPct = +e.target.value);
    document.getElementById("sgX").addEventListener("input", e=> s.options.xPct = +e.target.value);
    document.getElementById("sgY").addEventListener("input", e=> s.options.yPct = +e.target.value);
    renderAssetPreview("imgPreview", s.options.assetDataUrl);
    renderSignatureMode(tool);
    loadPageCount(s);
  }

  if (tool.id === "metadata"){
    el.innerHTML = `
      <div class="field">
        <label for="mdTitle">Title</label>
        <input type="text" id="mdTitle" value="${esc(s.options.title||'')}" />
      </div>
      <div class="field">
        <label for="mdAuthor">Author</label>
        <input type="text" id="mdAuthor" value="${esc(s.options.author||'')}" />
      </div>
      <div class="field">
        <label for="mdSubject">Subject</label>
        <input type="text" id="mdSubject" value="${esc(s.options.subject||'')}" />
      </div>
      <div class="field">
        <label for="mdKeywords">Keywords (comma-separated)</label>
        <input type="text" id="mdKeywords" value="${esc(s.options.keywords||'')}" />
      </div>
      <div class="field">
        <label for="mdCreator">Creator</label>
        <input type="text" id="mdCreator" value="${esc(s.options.creator||'')}" />
      </div>
    `;
    document.getElementById("mdTitle").addEventListener("input", e=> s.options.title = e.target.value);
    document.getElementById("mdAuthor").addEventListener("input", e=> s.options.author = e.target.value);
    document.getElementById("mdSubject").addEventListener("input", e=> s.options.subject = e.target.value);
    document.getElementById("mdKeywords").addEventListener("input", e=> s.options.keywords = e.target.value);
    document.getElementById("mdCreator").addEventListener("input", e=> s.options.creator = e.target.value);
  }

  if (tool.id === "ocr"){
    el.innerHTML = `
      <div class="op-note">
        Each page is rendered as an image and scanned with on-device text recognition (Tesseract.js). The recognized
        words are written back into the PDF as invisible, selectable text positioned over the page image — so the
        result looks identical to the original but becomes searchable and copyable. Recognition runs entirely in
        your browser and can take a while for longer documents.
      </div>`;
  }

  if (tool.id === "compare"){
    el.innerHTML = `
      <div class="op-note">Text is extracted from both PDFs and compared line by line. This compares content, not visual layout — moved or reflowed text may show as both removed and added.</div>`;
  }

  if (tool.id === "batch"){
    if (!s.options.op) s.options.op = "rotate";
    if (!s.options.angle) s.options.angle = 90;
    if (!s.options.level) s.options.level = "medium";
    if (!s.options.text) s.options.text = "CONFIDENTIAL";
    if (s.options.fontSize===undefined) s.options.fontSize = 48;
    if (s.options.opacity===undefined) s.options.opacity = 30;
    if (s.options.rotation===undefined) s.options.rotation = 45;
    if (!s.options.position) s.options.position = "center";
    let opFields = "";
    if (s.options.op === "rotate"){
      opFields = `
        <div class="field">
          <label>Rotation (applied to all pages of every file)</label>
          <div class="chip-group" id="batchAngleChips">
            ${[90,180,270].map(a=>`<div class="chip ${s.options.angle===a?'active':''}" data-angle="${a}">${a===270?'90° CCW':a+'° CW'}</div>`).join("")}
          </div>
        </div>`;
    } else if (s.options.op === "watermark"){
      opFields = `
        <div class="field">
          <label for="batchWmText">Watermark text</label>
          <input type="text" id="batchWmText" value="${esc(s.options.text)}" maxlength="60" />
        </div>
        <div class="row">
          <div class="field col"><label>Font size (${s.options.fontSize}pt)</label><input type="number" id="batchWmSize" min="8" max="150" value="${s.options.fontSize}" /></div>
          <div class="field col"><label>Opacity (${s.options.opacity}%)</label><input type="number" id="batchWmOpacity" min="5" max="100" value="${s.options.opacity}" /></div>
          <div class="field col"><label>Rotation (${s.options.rotation}°)</label><input type="number" id="batchWmRotation" min="0" max="359" value="${s.options.rotation}" /></div>
        </div>
        <div class="field">
          <label>Position</label>
          <div class="chip-group" id="batchPosChips">
            ${["center","top-left","top-right","bottom-left","bottom-right"].map(p=>`<div class="chip ${s.options.position===p?'active':''}" data-pos="${p}">${p.replace('-',' ')}</div>`).join("")}
          </div>
        </div>`;
    } else if (s.options.op === "compress"){
      opFields = `
        <div class="field">
          <label>Compression level</label>
          <div class="chip-group" id="batchLevelChips">
            <div class="chip ${s.options.level==='low'?'active':''}" data-lv="low">Low</div>
            <div class="chip ${s.options.level==='medium'?'active':''}" data-lv="medium">Medium</div>
            <div class="chip ${s.options.level==='high'?'active':''}" data-lv="high">High</div>
          </div>
        </div>`;
    }
    el.innerHTML = `
      <div class="field">
        <label>Operation</label>
        <div class="chip-group" id="batchOpChips">
          <div class="chip ${s.options.op==='rotate'?'active':''}" data-op="rotate">Rotate</div>
          <div class="chip ${s.options.op==='watermark'?'active':''}" data-op="watermark">Watermark</div>
          <div class="chip ${s.options.op==='compress'?'active':''}" data-op="compress">Compress</div>
        </div>
        <div class="hint">Applied to every file above, using the same settings. Results download as a single ZIP.</div>
      </div>
      ${opFields}
    `;
    el.querySelectorAll("[data-op]").forEach(c=>c.addEventListener("click", ()=>{ s.options.op=c.dataset.op; renderOptions(tool); }));
    const angleEl = el.querySelectorAll("[data-angle]"); if (angleEl.length) angleEl.forEach(c=>c.addEventListener("click", ()=>{ s.options.angle=+c.dataset.angle; renderOptions(tool); }));
    const lvEl = el.querySelectorAll("[data-lv]"); if (lvEl.length) lvEl.forEach(c=>c.addEventListener("click", ()=>{ s.options.level=c.dataset.lv; renderOptions(tool); }));
    const posEl = el.querySelectorAll("[data-pos]"); if (posEl.length) posEl.forEach(c=>c.addEventListener("click", ()=>{ s.options.position=c.dataset.pos; renderOptions(tool); }));
    const wmText = document.getElementById("batchWmText"); if (wmText) wmText.addEventListener("input", e=> s.options.text = e.target.value);
    const wmSize = document.getElementById("batchWmSize"); if (wmSize) wmSize.addEventListener("input", e=> s.options.fontSize = +e.target.value);
    const wmOpacity = document.getElementById("batchWmOpacity"); if (wmOpacity) wmOpacity.addEventListener("input", e=> s.options.opacity = +e.target.value);
    const wmRotation = document.getElementById("batchWmRotation"); if (wmRotation) wmRotation.addEventListener("input", e=> s.options.rotation = +e.target.value);
  }

  if (tool.id === "pdf2word"){
    const s = getState();
    el.innerHTML = `
      <div class="op-note">
        <strong>Simple PDF → Word:</strong> extracts the PDF content as normal editable text.
        No text boxes, page images, complex formatting reconstruction, or artificial positioning.
        The converter keeps the reading order, line breaks, bullets/numbering characters, and page breaks
        so the resulting Word file is easy to edit and clean up.
      </div>`;
  }

  if (tool.id === "pdf2excel"){
    el.innerHTML = `
      <div class="op-note">
        <strong>What's reproduced:</strong> one sheet per page, with columns detected consistently down the whole
        page (not re-guessed per row), auto-sized column widths, and numbers/percentages/currency written as real
        numeric cells rather than text.<br/><br/>
        <strong>What isn't:</strong> original cell borders, shading, merged cells, or fonts — and very irregular or
        nested tables may still need manual cleanup. Works best on simple, grid-aligned tables.
      </div>`;
  }
}

async function loadPageCount(s){
  if (s.pageCount || s.files.length===0) return;
  try{
    const buf = await s.files[0].arrayBuffer();
    const doc = await PDFLib.PDFDocument.load(buf, { ignoreEncryption:true });
    s.pageCount = doc.getPageCount();
    const tool = ALL_TOOLS.find(t=>t.id===currentTool);
    renderOptions(tool);
  }catch(e){ /* ignore */ }
}

function renderAssetPreview(elId, dataUrl){
  const el = document.getElementById(elId);
  if (!el) return;
  el.innerHTML = dataUrl ? `<div class="asset-preview"><img src="${dataUrl}" /><div class="file-sub">Ready to place on the page</div></div>` : `<div class="hint" style="margin-top:8px;">No image selected yet.</div>`;
}

async function handleAssetPick(e, tool){
  const s = getState();
  const f = e.target.files[0];
  if (!f) return;
  if (!["image/png","image/jpeg"].includes(f.type)){
    setStatus("error", "Please choose a JPG or PNG image.");
    return;
  }
  const dataUrl = await fileToDataURL(f);
  const img = await loadImageEl(dataUrl);
  s.options.assetDataUrl = dataUrl;
  s.options.assetType = f.type;
  s.options.assetNaturalW = img.naturalWidth;
  s.options.assetNaturalH = img.naturalHeight;
  renderOptions(tool);
}

/* ---- Signature sub-modes ---- */
let sigCanvasCtx = null, sigDrawing = false, sigLastPt = null;

function renderSignatureMode(tool){
  const s = getState();
  const el = document.getElementById("sigModeArea");
  if (s.options.sigMode === "draw"){
    el.innerHTML = `
      <canvas id="sigCanvas" class="sig-canvas" width="600" height="180"></canvas>
      <div class="row" style="margin-top:8px;">
        <button class="btn btn-secondary" id="sigClear" type="button">Clear</button>
        <button class="btn btn-secondary" id="sigUse" type="button">Use this signature</button>
      </div>`;
    const canvas = document.getElementById("sigCanvas");
    sigCanvasCtx = canvas.getContext("2d");
    sigCanvasCtx.lineWidth = 3; sigCanvasCtx.lineCap = "round"; sigCanvasCtx.strokeStyle = "#0F172A";
    const getPt = (e)=>{
      const r = canvas.getBoundingClientRect();
      const cx = (e.touches ? e.touches[0].clientX : e.clientX) - r.left;
      const cy = (e.touches ? e.touches[0].clientY : e.clientY) - r.top;
      return { x: cx * canvas.width / r.width, y: cy * canvas.height / r.height };
    };
    const start = (e)=>{ e.preventDefault(); sigDrawing=true; sigLastPt = getPt(e); };
    const move = (e)=>{
      if (!sigDrawing) return; e.preventDefault();
      const p = getPt(e);
      sigCanvasCtx.beginPath(); sigCanvasCtx.moveTo(sigLastPt.x, sigLastPt.y); sigCanvasCtx.lineTo(p.x,p.y); sigCanvasCtx.stroke();
      sigLastPt = p;
    };
    const end = ()=>{ sigDrawing=false; };
    canvas.addEventListener("mousedown", start); canvas.addEventListener("mousemove", move);
    window.addEventListener("mouseup", end);
    canvas.addEventListener("touchstart", start); canvas.addEventListener("touchmove", move); canvas.addEventListener("touchend", end);
    document.getElementById("sigClear").addEventListener("click", ()=> sigCanvasCtx.clearRect(0,0,canvas.width,canvas.height));
    document.getElementById("sigUse").addEventListener("click", ()=>{
      s.options.assetDataUrl = canvas.toDataURL("image/png");
      s.options.assetNaturalW = canvas.width; s.options.assetNaturalH = canvas.height;
      renderOptions(tool);
    });
  } else if (s.options.sigMode === "type"){
    if (s.options.typedText === undefined) s.options.typedText = "Your Name";
    el.innerHTML = `
      <div class="field">
        <label for="sigTypeInput">Signature text</label>
        <input type="text" id="sigTypeInput" value="${esc(s.options.typedText)}" maxlength="40" />
      </div>
      <button class="btn btn-secondary" id="sigTypeUse" type="button">Use this signature</button>
    `;
    document.getElementById("sigTypeInput").addEventListener("input", e=> s.options.typedText = e.target.value);
    document.getElementById("sigTypeUse").addEventListener("click", ()=>{
      const canvas = document.createElement("canvas");
      canvas.width = 600; canvas.height = 180;
      const ctx = canvas.getContext("2d");
      ctx.clearRect(0,0,canvas.width,canvas.height);
      ctx.fillStyle = "#0F172A";
      ctx.font = "italic 64px 'Segoe Script','Brush Script MT',cursive";
      ctx.textBaseline = "middle";
      ctx.fillText(s.options.typedText || "Signature", 20, canvas.height/2);
      s.options.assetDataUrl = canvas.toDataURL("image/png");
      s.options.assetNaturalW = canvas.width; s.options.assetNaturalH = canvas.height;
      renderOptions(tool);
    });
  } else if (s.options.sigMode === "upload"){
    el.innerHTML = `
      <button class="btn btn-secondary" id="pickSigBtn" type="button">Choose image…</button>
      <input type="file" id="sigPicker" accept="image/png,image/jpeg" style="display:none" />
    `;
    document.getElementById("pickSigBtn").addEventListener("click", ()=> document.getElementById("sigPicker").click());
    document.getElementById("sigPicker").addEventListener("change", e=> handleAssetPick(e, tool));
  }
}

/* ============================== ACTION BUTTON ============================== */
function renderAction(tool){
  const s = getState();
  const el = document.getElementById("actionArea");
  const minFiles = tool.id === "merge" ? 2 : 1;
  const ready = s.files.length >= minFiles;
  const label = {
    merge:"Merge PDF", split:"Split PDF", reorder:"Save New Order", delete:"Delete Pages", extract:"Extract Pages",
    rotate:"Rotate PDF", img2pdf:"Create PDF", pdf2img:"Convert to JPG", compress:"Compress PDF",
    watermark:"Add Watermark", addtext:"Add Text", addimage:"Add Image", signature:"Add Signature", metadata:"Save Metadata",
    ocr:"Run OCR", compare:"Compare PDFs", batch:"Run Batch Job", pdf2word:"Convert to Word", pdf2excel:"Convert to Excel"
  }[tool.id];

  if (s.files.length === 0){
    el.innerHTML = `<div class="empty-note">Add ${tool.id==='merge'?'at least two PDF files':tool.id==='compare'?'two PDFs to compare':'a file'} to get started.</div>`;
    return;
  }
  if (tool.id === "merge" && s.files.length === 1){
    el.innerHTML = `<div class="empty-note">Add at least one more PDF to merge.</div>`;
    return;
  }
  if (tool.id === "compare" && s.files.length < 2){
    el.innerHTML = `<div class="empty-note">Add a second PDF to compare against the first.</div>`;
    return;
  }
  if (tool.id === "batch" && s.files.length < 1){
    el.innerHTML = `<div class="empty-note">Add one or more PDFs to process.</div>`;
    return;
  }
  if ((tool.id === "addimage" || tool.id === "signature") && !s.options.assetDataUrl){
    el.innerHTML = `<div class="empty-note">Choose or create an image to place on the page.</div>`;
    return;
  }
  if (tool.id === "addtext" && !(s.options.text||"").trim()){
    el.innerHTML = `<div class="empty-note">Enter the text you'd like to place on the page.</div>`;
    return;
  }
  el.innerHTML = `<button class="btn btn-primary" id="runBtn" ${s.status==='processing'?'disabled':''}>${s.status==='processing'?'Processing…':label}</button>`;
  document.getElementById("runBtn").addEventListener("click", ()=> runTool(tool.id));
}

/* ============================== STATUS ============================== */
function renderStatus(){
  const s = getState();
  const el = document.getElementById("statusArea");
  if (!el) return;
  if (!s.status){ el.innerHTML = ""; return; }
  if (s.status === "processing"){
    el.innerHTML = `<div class="status processing"><div class="spinner"></div><div>${esc(s.statusMsg||"Processing your file…")}</div></div>`;
  } else if (s.status === "success"){
    el.innerHTML = `<div class="status success"><div>✅</div><div>${s.statusMsg}</div></div>`;
  } else if (s.status === "error"){
    el.innerHTML = `<div class="status error"><div>⚠️</div><div>${esc(s.statusMsg)}</div></div>`;
  }
}
function setStatus(status, msg){
  const s = getState();
  s.status = status; s.statusMsg = msg;
  renderStatus();
  const tool = ALL_TOOLS.find(t=>t.id===currentTool);
  renderAction(tool);
}

/* ============================== TOOL LOGIC ============================== */
async function runTool(toolId){
  setStatus("processing", "Reading your file…");
  const resEl = document.getElementById("resultArea");
  if (resEl) resEl.innerHTML = "";
  try{
    if (toolId === "merge") await doMerge();
    else if (toolId === "split") await doSplit();
    else if (toolId === "reorder") await doReorder();
    else if (toolId === "delete") await doDelete();
    else if (toolId === "extract") await doExtract();
    else if (toolId === "rotate") await doRotate();
    else if (toolId === "img2pdf") await doImg2Pdf();
    else if (toolId === "pdf2img") await doPdf2Img();
    else if (toolId === "compress") await doCompress();
    else if (toolId === "watermark") await doWatermark();
    else if (toolId === "addtext") await doAddText();
    else if (toolId === "addimage") await doAddImage();
    else if (toolId === "signature") await doAddImage(true);
    else if (toolId === "metadata") await doMetadata();
    else if (toolId === "ocr") await doOcr();
    else if (toolId === "compare") await doCompare();
    else if (toolId === "batch") await doBatch();
    else if (toolId === "pdf2word") await doPdfToWord();
    else if (toolId === "pdf2excel") await doPdfToExcel();
  } catch(err){
    console.error(err);
    setStatus("error", err.message || "Something went wrong while processing your file. Please try again.");
  }
}

async function doMerge(){
  const s = getState();
  setStatus("processing", "Merging pages…");
  const merged = await PDFLib.PDFDocument.create();
  for (const f of s.files){
    const buf = await f.arrayBuffer();
    const src = await PDFLib.PDFDocument.load(buf, { ignoreEncryption:true });
    const pages = await merged.copyPages(src, src.getPageIndices());
    pages.forEach(p=>merged.addPage(p));
  }
  const bytes = await merged.save();
  downloadBlob(new Blob([bytes],{type:"application/pdf"}), "merged.pdf");
  setStatus("success", `Merged ${s.files.length} files into one PDF. Your download has started.`);
}

async function doSplit(){
  const s = getState();
  const buf = await s.files[0].arrayBuffer();
  const src = await PDFLib.PDFDocument.load(buf, { ignoreEncryption:true });
  const maxPage = src.getPageCount();
  const rangesStr = (s.options.ranges||"").trim();
  if (!rangesStr) throw new Error("Enter at least one page range to split by.");
  const groups = rangesStr.split(",").map(x=>x.trim()).filter(Boolean);
  setStatus("processing", "Splitting your PDF…");

  const zip = new JSZip();
  let count = 0;
  for (const g of groups){
    const pages = parseRanges(g, maxPage);
    const doc = await PDFLib.PDFDocument.create();
    const copied = await doc.copyPages(src, pages.map(p=>p-1));
    copied.forEach(p=>doc.addPage(p));
    const bytes = await doc.save();
    count++;
    zip.file(`split_${count}_p${pages[0]}-${pages[pages.length-1]}.pdf`, bytes);
  }
  const blob = await zip.generateAsync({type:"blob"});
  downloadBlob(blob, "split_pages.zip");
  setStatus("success", `Created ${count} file${count!==1?'s':''} from your ranges. Download started as a ZIP.`);
}

async function doReorder(){
  const s = getState();
  const buf = await s.files[0].arrayBuffer();
  const src = await PDFLib.PDFDocument.load(buf, { ignoreEncryption:true });
  setStatus("processing", "Rebuilding your PDF in the new order…");
  const doc = await PDFLib.PDFDocument.create();
  const copied = await doc.copyPages(src, s.options.order.map(p=>p-1));
  copied.forEach(p=>doc.addPage(p));
  const bytes = await doc.save();
  downloadBlob(new Blob([bytes],{type:"application/pdf"}), "reordered.pdf");
  setStatus("success", `Saved your new page order. Download started.`);
}

async function doDelete(){
  const s = getState();
  const buf = await s.files[0].arrayBuffer();
  const src = await PDFLib.PDFDocument.load(buf, { ignoreEncryption:true });
  const maxPage = src.getPageCount();
  const toDelete = new Set(parseRanges(s.options.ranges||"", maxPage));
  if (toDelete.size >= maxPage) throw new Error("You can't delete every page — the resulting PDF must have at least one page.");
  setStatus("processing", "Removing pages…");
  const keepIdx = [];
  for (let i=1;i<=maxPage;i++) if (!toDelete.has(i)) keepIdx.push(i-1);
  const doc = await PDFLib.PDFDocument.create();
  const copied = await doc.copyPages(src, keepIdx);
  copied.forEach(p=>doc.addPage(p));
  const bytes = await doc.save();
  downloadBlob(new Blob([bytes],{type:"application/pdf"}), "pages_deleted.pdf");
  setStatus("success", `Removed ${toDelete.size} page${toDelete.size!==1?'s':''}. Your download has started.`);
}

async function doExtract(){
  const s = getState();
  const buf = await s.files[0].arrayBuffer();
  const src = await PDFLib.PDFDocument.load(buf, { ignoreEncryption:true });
  const maxPage = src.getPageCount();
  const pages = parseRanges(s.options.ranges||"", maxPage);
  setStatus("processing", "Extracting pages…");
  const doc = await PDFLib.PDFDocument.create();
  const copied = await doc.copyPages(src, pages.map(p=>p-1));
  copied.forEach(p=>doc.addPage(p));
  const bytes = await doc.save();
  downloadBlob(new Blob([bytes],{type:"application/pdf"}), "extracted_pages.pdf");
  setStatus("success", `Extracted ${pages.length} page${pages.length!==1?'s':''} into a new PDF. Download started.`);
}

async function doRotate(){
  const s = getState();
  const buf = await s.files[0].arrayBuffer();
  const doc = await PDFLib.PDFDocument.load(buf, { ignoreEncryption:true });
  const maxPage = doc.getPageCount();
  const angle = s.options.angle || 90;
  let targetPages;
  if (s.options.scope === "selected"){
    targetPages = parseRanges(s.options.ranges||"", maxPage).map(p=>p-1);
  } else {
    targetPages = doc.getPageIndices();
  }
  setStatus("processing", "Rotating pages…");
  for (const idx of targetPages){
    const page = doc.getPage(idx);
    const current = page.getRotation().angle;
    page.setRotation(PDFLib.degrees((current + angle) % 360));
  }
  const bytes = await doc.save();
  downloadBlob(new Blob([bytes],{type:"application/pdf"}), "rotated.pdf");
  setStatus("success", `Rotated ${targetPages.length} page${targetPages.length!==1?'s':''} by ${angle}°. Download started.`);
}

async function doImg2Pdf(){
  const s = getState();
  setStatus("processing", "Building your PDF…");
  const doc = await PDFLib.PDFDocument.create();
  const PAGE_SIZES = { a4:[595.28,841.89], letter:[612,792] };
  const MARGINS = { none:0, small:20, medium:40, large:70 };
  const margin = MARGINS[s.options.margin] ?? 20;

  for (const f of s.files){
    const buf = await f.arrayBuffer();
    const img = f.type === "image/png" ? await doc.embedPng(buf) : await doc.embedJpg(buf);
    if (s.options.pageSize === "original"){
      const page = doc.addPage([img.width, img.height]);
      page.drawImage(img, { x:0, y:0, width:img.width, height:img.height });
      continue;
    }
    let [baseW, baseH] = PAGE_SIZES[s.options.pageSize] || PAGE_SIZES.a4;
    if (s.options.orientation === "landscape") [baseW, baseH] = [baseH, baseW];
    const page = doc.addPage([baseW, baseH]);
    const availW = baseW - margin*2, availH = baseH - margin*2;
    const scale = Math.min(availW/img.width, availH/img.height);
    const w = img.width*scale, h = img.height*scale;
    const x = (baseW - w)/2, y = (baseH - h)/2;
    page.drawImage(img, { x, y, width:w, height:h });
  }
  const bytes = await doc.save();
  downloadBlob(new Blob([bytes],{type:"application/pdf"}), "images.pdf");
  setStatus("success", `Created a ${s.files.length}-page PDF from your images. Download started.`);
}

async function canvasToJpegBlob(canvas, quality = 0.92){
  // Use toBlob when available, but fall back to a data URL so the downloaded
  // file is always a real JPEG binary rather than a text/base64 payload.
  const blob = await new Promise((resolve) => {
    canvas.toBlob(resolve, "image/jpeg", quality);
  });
  if (blob && blob.size > 0) {
    if (blob.type === "image/jpeg") return blob;
    const bytes = await blob.arrayBuffer();
    return new Blob([bytes], { type: "image/jpeg" });
  }

  const dataUrl = canvas.toDataURL("image/jpeg", quality);
  const response = await fetch(dataUrl);
  const fallback = await response.blob();
  if (!fallback || fallback.size === 0) {
    throw new Error("The browser could not create a JPEG image.");
  }
  return new Blob([await fallback.arrayBuffer()], { type: "image/jpeg" });
}

async function doPdf2Img(){
  const s = getState();
  if (!s.files.length) throw new Error("Please select a PDF first.");

  const buf = await s.files[0].arrayBuffer();
  const pdfjs = await getPdfJs();
  const pdf = await pdfjs.getDocument({ data: new Uint8Array(buf) }).promise;
  const maxPage = pdf.numPages;

  let targetPages;
  if (s.options.scope === "selected") {
    targetPages = parseRanges(s.options.ranges || "", maxPage);
    if (!targetPages.length) throw new Error(`Enter valid page numbers from 1 to ${maxPage}.`);
  } else {
    targetPages = Array.from({ length: maxPage }, (_, i) => i + 1);
  }

  const scale = s.options.quality === "high" ? 3 : s.options.quality === "medium" ? 2 : 1.5;
  setStatus("processing", `Rendering ${targetPages.length} page${targetPages.length !== 1 ? "s" : ""}…`);

  const zip = new JSZip();
  for (const pnum of targetPages) {
    const page = await pdf.getPage(pnum);
    const viewport = page.getViewport({ scale });
    const canvas = document.createElement("canvas");
    canvas.width = Math.ceil(viewport.width);
    canvas.height = Math.ceil(viewport.height);

    const ctx = canvas.getContext("2d", { alpha: false });
    if (!ctx) throw new Error("Your browser could not create a canvas context.");
    ctx.fillStyle = "#FFFFFF";
    ctx.fillRect(0, 0, canvas.width, canvas.height);

    await page.render({ canvasContext: ctx, viewport }).promise;
    const jpgBlob = await canvasToJpegBlob(canvas, 0.92);

    // Keep the MIME type and filename consistent. Word/Windows should open
    // the result as a normal JPEG image.
    if (targetPages.length === 1) {
      downloadBlob(jpgBlob, `page_${pnum}.jpg`);
    } else {
      zip.file(`page_${pnum}.jpg`, jpgBlob, { binary: true });
    }

    canvas.width = 1;
    canvas.height = 1;
  }

  if (targetPages.length > 1) {
    const zipBlob = await zip.generateAsync({
      type: "blob",
      compression: "DEFLATE",
      compressionOptions: { level: 6 }
    });
    downloadBlob(zipBlob, "pdf_pages.zip");
  }

  setStatus("success", `Converted ${targetPages.length} page${targetPages.length !== 1 ? "s" : ""} to valid JPG image${targetPages.length !== 1 ? "s" : ""}. Download started${targetPages.length > 1 ? " as a ZIP" : ""}.`);
}

async function doCompress(){
  const s = getState();
  const originalFile = s.files[0];
  const originalSize = originalFile.size;
  const buf = await originalFile.arrayBuffer();

  await getPdfJs();
  const pdf = await pdfjsLib.getDocument({ data: buf.slice(0) }).promise;
  const LEVELS = { low:{scale:2.0,q:0.9}, medium:{scale:1.4,q:0.7}, high:{scale:1.0,q:0.45} };
  const { scale, q } = LEVELS[s.options.level || "medium"];

  setStatus("processing", `Re-encoding ${pdf.numPages} page${pdf.numPages!==1?'s':''}…`);
  const outDoc = await PDFLib.PDFDocument.create();

  for (let i=1;i<=pdf.numPages;i++){
    const page = await pdf.getPage(i);
    const viewport = page.getViewport({ scale });
    const canvas = document.createElement("canvas");
    canvas.width = viewport.width; canvas.height = viewport.height;
    const ctx = canvas.getContext("2d");
    await page.render({ canvasContext: ctx, viewport }).promise;
    const jpgDataUrl = canvas.toDataURL("image/jpeg", q);
    const jpgImage = await outDoc.embedJpg(jpgDataUrl);
    const baseViewport = page.getViewport({ scale: 1 });
    const newPage = outDoc.addPage([baseViewport.width, baseViewport.height]);
    newPage.drawImage(jpgImage, { x:0, y:0, width:baseViewport.width, height:baseViewport.height });
  }
  const bytes = await outDoc.save({ useObjectStreams:true });
  const compressedSize = bytes.byteLength;
  downloadBlob(new Blob([bytes],{type:"application/pdf"}), "compressed.pdf");

  const reduction = Math.max(0, Math.round((1 - compressedSize/originalSize)*100));
  const grew = compressedSize >= originalSize;
  setStatus("success",
    grew
    ? `Original: ${formatBytes(originalSize)} → Result: ${formatBytes(compressedSize)}. This particular PDF was already efficiently encoded (likely mostly text), so rasterizing it didn't shrink it — try "High" or use this tool on scanned/image-heavy PDFs for the best results.`
    : `Original: ${formatBytes(originalSize)} → Compressed: ${formatBytes(compressedSize)} (${reduction}% smaller). Download started.`
  );
}

async function doWatermark(){
  const s = getState();
  const buf = await s.files[0].arrayBuffer();
  const doc = await PDFLib.PDFDocument.load(buf, { ignoreEncryption:true });
  const maxPage = doc.getPageCount();
  const font = await doc.embedFont(PDFLib.StandardFonts.HelveticaBold);
  const text = s.options.text || "WATERMARK";
  const size = s.options.fontSize || 48;
  const opacity = (s.options.opacity ?? 30) / 100;
  const rotation = s.options.rotation || 0;
  let targetPages;
  if (s.options.scope === "selected"){
    targetPages = parseRanges(s.options.ranges||"", maxPage).map(p=>p-1);
  } else {
    targetPages = doc.getPageIndices();
  }
  setStatus("processing", "Stamping watermark…");
  const textWidth = font.widthOfTextAtSize(text, size);
  for (const idx of targetPages){
    const page = doc.getPage(idx);
    const { width, height } = page.getSize();
    let x, y;
    switch(s.options.position){
      case "top-left": x = 40; y = height - 40 - size; break;
      case "top-right": x = width - textWidth - 40; y = height - 40 - size; break;
      case "bottom-left": x = 40; y = 40; break;
      case "bottom-right": x = width - textWidth - 40; y = 40; break;
      default: x = (width - textWidth)/2; y = height/2;
    }
    page.drawText(text, { x, y, size, font, opacity, rotate: PDFLib.degrees(rotation), color: PDFLib.rgb(0.4,0.4,0.4) });
  }
  const bytes = await doc.save();
  downloadBlob(new Blob([bytes],{type:"application/pdf"}), "watermarked.pdf");
  setStatus("success", `Watermarked ${targetPages.length} page${targetPages.length!==1?'s':''}. Download started.`);
}

async function doAddText(){
  const s = getState();
  const buf = await s.files[0].arrayBuffer();
  const doc = await PDFLib.PDFDocument.load(buf, { ignoreEncryption:true });
  const maxPage = doc.getPageCount();
  const pageNum = Math.min(Math.max(1, s.options.page||1), maxPage);
  const font = await doc.embedFont(PDFLib.StandardFonts.Helvetica);
  const page = doc.getPage(pageNum-1);
  const { width, height } = page.getSize();
  const size = s.options.fontSize || 24;
  const { r, g, b } = hexToRgb01(s.options.color || "#0F172A");
  const x = (s.options.xPct/100) * width;
  const y = height - (s.options.yPct/100) * height - size;
  setStatus("processing", "Placing text…");
  page.drawText(s.options.text, { x, y, size, font, color: PDFLib.rgb(r,g,b) });
  const bytes = await doc.save();
  downloadBlob(new Blob([bytes],{type:"application/pdf"}), "text_added.pdf");
  setStatus("success", `Added text to page ${pageNum}. Download started.`);
}

async function doAddImage(isSignature){
  const s = getState();
  const buf = await s.files[0].arrayBuffer();
  const doc = await PDFLib.PDFDocument.load(buf, { ignoreEncryption:true });
  const maxPage = doc.getPageCount();
  const pageNum = Math.min(Math.max(1, s.options.page||1), maxPage);
  const page = doc.getPage(pageNum-1);
  const { width, height } = page.getSize();

  setStatus("processing", isSignature ? "Placing signature…" : "Placing image…");
  const isPng = s.options.assetType === "image/png" || s.options.assetDataUrl.startsWith("data:image/png");
  const img = isPng ? await doc.embedPng(s.options.assetDataUrl) : await doc.embedJpg(s.options.assetDataUrl);
  const w = (s.options.widthPct/100) * width;
  const h = w * (s.options.assetNaturalH / s.options.assetNaturalW);
  const x = (s.options.xPct/100) * width;
  const y = height - (s.options.yPct/100) * height - h;
  const opacity = (s.options.opacity ?? 100) / 100;
  page.drawImage(img, { x, y, width:w, height:h, opacity });
  const bytes = await doc.save();
  downloadBlob(new Blob([bytes],{type:"application/pdf"}), isSignature ? "signed.pdf" : "image_added.pdf");
  setStatus("success", `${isSignature ? "Signature" : "Image"} placed on page ${pageNum}. Download started.`);
}

async function doMetadata(){
  const s = getState();
  const buf = await s.files[0].arrayBuffer();
  const doc = await PDFLib.PDFDocument.load(buf, { ignoreEncryption:true });
  setStatus("processing", "Updating metadata…");
  doc.setTitle(s.options.title || "");
  doc.setAuthor(s.options.author || "");
  doc.setSubject(s.options.subject || "");
  doc.setKeywords((s.options.keywords||"").split(",").map(k=>k.trim()).filter(Boolean));
  doc.setCreator(s.options.creator || "");
  doc.setModificationDate(new Date());
  const bytes = await doc.save();
  downloadBlob(new Blob([bytes],{type:"application/pdf"}), "metadata_updated.pdf");
  setStatus("success", `Metadata updated. Download started.`);
}

/* ============================== OCR ============================== */
async function doOcr(){
  const s = getState();
  const buf = await s.files[0].arrayBuffer();
  await getPdfJs();
  const pdf = await pdfjsLib.getDocument({ data: buf.slice(0) }).promise;
  const outDoc = await PDFLib.PDFDocument.create();
  const font = await outDoc.embedFont(PDFLib.StandardFonts.Helvetica);
  const scale = 2;

  setStatus("processing", "Starting text recognition engine…");
  const worker = await Tesseract.createWorker("eng", 1, {
    logger: m => {
      if (m.status === "recognizing text"){
        setStatus("processing", `Recognizing text… ${Math.round((m.progress||0)*100)}%`);
      }
    }
  });

  try{
    for (let i=1;i<=pdf.numPages;i++){
      setStatus("processing", `Rendering page ${i} of ${pdf.numPages}…`);
      const page = await pdf.getPage(i);
      const viewport = page.getViewport({ scale });
      const baseViewport = page.getViewport({ scale: 1 });
      const canvas = document.createElement("canvas");
      canvas.width = viewport.width; canvas.height = viewport.height;
      const ctx = canvas.getContext("2d");
      await page.render({ canvasContext: ctx, viewport }).promise;

      setStatus("processing", `Recognizing text on page ${i} of ${pdf.numPages}…`);
      const { data } = await worker.recognize(canvas);

      const jpgDataUrl = canvas.toDataURL("image/jpeg", 0.85);
      const bgImage = await outDoc.embedJpg(jpgDataUrl);
      const newPage = outDoc.addPage([baseViewport.width, baseViewport.height]);
      newPage.drawImage(bgImage, { x:0, y:0, width:baseViewport.width, height:baseViewport.height });

      const words = (data.words || []).filter(w => w.text && w.text.trim());
      for (const w of words){
        const bw = (w.bbox.x1 - w.bbox.x0) / scale;
        const bh = (w.bbox.y1 - w.bbox.y0) / scale;
        if (bw <= 0 || bh <= 0) continue;
        const x = w.bbox.x0 / scale;
        const y = baseViewport.height - (w.bbox.y1 / scale);
        const fontSize = Math.max(4, bh * 0.85);
        // Note: pdf-lib doesn't expose horizontal text scaling, so very wide/narrow
        // recognized words won't perfectly match their box width — the text is still
        // correctly positioned and fully searchable/selectable either way.
        newPage.drawText(w.text, { x, y, size: fontSize, font, opacity: 0, color: PDFLib.rgb(0,0,0) });
      }
    }
  } finally {
    await worker.terminate();
  }

  const bytes = await outDoc.save();
  downloadBlob(new Blob([bytes],{type:"application/pdf"}), "ocr_searchable.pdf");
  setStatus("success", `Recognized text on ${pdf.numPages} page${pdf.numPages!==1?'s':''}. The result looks the same as your original but its text is now searchable and selectable. Download started.`);
}

/* ============================== COMPARE ============================== */
async function extractPdfText(file){
  const buf = await file.arrayBuffer();
  await getPdfJs();
  const pdf = await pdfjsLib.getDocument({ data: buf }).promise;
  const lines = [];
  for (let i=1;i<=pdf.numPages;i++){
    const page = await pdf.getPage(i);
    const content = await page.getTextContent();
    let currentLine = [];
    let lastY = null;
    for (const item of content.items){
      const y = item.transform[5];
      if (lastY !== null && Math.abs(y - lastY) > 2){
        if (currentLine.length) lines.push(currentLine.join(" ").trim());
        currentLine = [];
      }
      currentLine.push(item.str);
      lastY = y;
    }
    if (currentLine.length) lines.push(currentLine.join(" ").trim());
    lines.push(`--- page ${i} end ---`);
  }
  return lines.filter(l => l.trim().length > 0);
}

// Simple LCS-based line diff.
function diffLines(a, b){
  const n = a.length, m = b.length;
  const dp = Array.from({length:n+1}, ()=> new Int32Array(m+1));
  for (let i=n-1;i>=0;i--){
    for (let j=m-1;j>=0;j--){
      dp[i][j] = a[i] === b[j] ? dp[i+1][j+1]+1 : Math.max(dp[i+1][j], dp[i][j+1]);
    }
  }
  const out = [];
  let i=0, j=0;
  while (i<n && j<m){
    if (a[i] === b[j]){ out.push({type:"same", text:a[i]}); i++; j++; }
    else if (dp[i+1][j] >= dp[i][j+1]){ out.push({type:"removed", text:a[i]}); i++; }
    else { out.push({type:"added", text:b[j]}); j++; }
  }
  while (i<n){ out.push({type:"removed", text:a[i]}); i++; }
  while (j<m){ out.push({type:"added", text:b[j]}); j++; }
  return out;
}

async function doCompare(){
  const s = getState();
  const MAX_LINES = 4000;
  setStatus("processing", "Extracting text from both PDFs…");
  const [linesA, linesB] = await Promise.all([extractPdfText(s.files[0]), extractPdfText(s.files[1])]);
  if (linesA.length > MAX_LINES || linesB.length > MAX_LINES){
    throw new Error(`One of these PDFs has too much text to compare in-browser (over ${MAX_LINES} lines). Try comparing smaller documents or specific page ranges extracted first.`);
  }
  setStatus("processing", "Comparing…");
  const diff = diffLines(linesA, linesB);
  const added = diff.filter(d=>d.type==="added").length;
  const removed = diff.filter(d=>d.type==="removed").length;

  const resEl = document.getElementById("resultArea");
  const rows = diff.map(d=>{
    const prefix = d.type==="added" ? "+ " : d.type==="removed" ? "− " : "  ";
    return `<div class="diff-line ${d.type}">${esc(prefix + d.text)}</div>`;
  }).join("");
  resEl.innerHTML = `
    <div class="diff-box">
      <div class="diff-header">
        <span>${added} line${added!==1?'s':''} added, ${removed} line${removed!==1?'s':''} removed</span>
        <button class="btn btn-secondary" id="dlDiffBtn" type="button">Download report (.txt)</button>
      </div>
      <div class="diff-body">${rows}</div>
    </div>`;
  document.getElementById("dlDiffBtn").addEventListener("click", ()=>{
    const text = diff.map(d => (d.type==="added"?"+ ":d.type==="removed"?"- ":"  ") + d.text).join("\n");
    downloadBlob(new Blob([text],{type:"text/plain"}), "compare_report.txt");
  });
  setStatus("success", `Compared "${s.files[0].name}" and "${s.files[1].name}". ${added} line${added!==1?'s':''} added, ${removed} line${removed!==1?'s':''} removed.`);
}

/* ============================== BATCH PROCESSING ============================== */
async function doBatch(){
  const s = getState();
  const zip = new JSZip();
  const op = s.options.op;

  for (let idx=0; idx<s.files.length; idx++){
    const f = s.files[idx];
    setStatus("processing", `Processing ${idx+1} of ${s.files.length}: ${f.name}…`);
    const buf = await f.arrayBuffer();
    const baseName = f.name.replace(/\.pdf$/i, "");

    if (op === "rotate"){
      const doc = await PDFLib.PDFDocument.load(buf, { ignoreEncryption:true });
      const angle = s.options.angle || 90;
      for (const p of doc.getPages()){
        p.setRotation(PDFLib.degrees((p.getRotation().angle + angle) % 360));
      }
      const bytes = await doc.save();
      zip.file(`rotated_${baseName}.pdf`, bytes);

    } else if (op === "watermark"){
      const doc = await PDFLib.PDFDocument.load(buf, { ignoreEncryption:true });
      const font = await doc.embedFont(PDFLib.StandardFonts.HelveticaBold);
      const text = s.options.text || "WATERMARK";
      const size = s.options.fontSize || 48;
      const opacity = (s.options.opacity ?? 30) / 100;
      const rotation = s.options.rotation || 0;
      const textWidth = font.widthOfTextAtSize(text, size);
      for (const page of doc.getPages()){
        const { width, height } = page.getSize();
        let x, y;
        switch(s.options.position){
          case "top-left": x = 40; y = height - 40 - size; break;
          case "top-right": x = width - textWidth - 40; y = height - 40 - size; break;
          case "bottom-left": x = 40; y = 40; break;
          case "bottom-right": x = width - textWidth - 40; y = 40; break;
          default: x = (width - textWidth)/2; y = height/2;
        }
        page.drawText(text, { x, y, size, font, opacity, rotate: PDFLib.degrees(rotation), color: PDFLib.rgb(0.4,0.4,0.4) });
      }
      const bytes = await doc.save();
      zip.file(`watermarked_${baseName}.pdf`, bytes);

    } else if (op === "compress"){
      await getPdfJs();
      const pdf = await pdfjsLib.getDocument({ data: buf.slice(0) }).promise;
      const LEVELS = { low:{scale:2.0,q:0.9}, medium:{scale:1.4,q:0.7}, high:{scale:1.0,q:0.45} };
      const { scale, q } = LEVELS[s.options.level || "medium"];
      const outDoc = await PDFLib.PDFDocument.create();
      for (let i=1;i<=pdf.numPages;i++){
        const page = await pdf.getPage(i);
        const viewport = page.getViewport({ scale });
        const canvas = document.createElement("canvas");
        canvas.width = viewport.width; canvas.height = viewport.height;
        const ctx = canvas.getContext("2d");
        await page.render({ canvasContext: ctx, viewport }).promise;
        const jpgImage = await outDoc.embedJpg(canvas.toDataURL("image/jpeg", q));
        const baseViewport = page.getViewport({ scale: 1 });
        const newPage = outDoc.addPage([baseViewport.width, baseViewport.height]);
        newPage.drawImage(jpgImage, { x:0, y:0, width:baseViewport.width, height:baseViewport.height });
      }
      const bytes = await outDoc.save({ useObjectStreams:true });
      zip.file(`compressed_${baseName}.pdf`, bytes);
    }
  }

  setStatus("processing", "Packaging results…");
  const zipBlob = await zip.generateAsync({type:"blob"});
  downloadBlob(zipBlob, `batch_${op}.zip`);
  setStatus("success", `Processed ${s.files.length} file${s.files.length!==1?'s':''}. Download started as a ZIP.`);
}

/* ============================== PDF TO WORD (advanced layout reconstruction) ============================== */

function xmlEscape(s){
  return String(s)
    .replace(/&/g,"&amp;")
    .replace(/</g,"&lt;")
    .replace(/>/g,"&gt;")
    .replace(/"/g,"&quot;")
    .replace(/'/g,"&apos;");
}

function xmlAttr(s){
  return xmlEscape(String(s)).replace(/\r?\n/g," ");
}

function safeWordFont(fontFamily){
  const raw = String(fontFamily || "").trim();
  if (!raw) return "Arial";
  // PDF.js may return a CSS-like family list. Use the first useful family.
  const first = raw.split(",")[0].replace(/['"]/g,"").trim();
  if (/^(sans-serif|serif|monospace|cursive|fantasy|system-ui)$/i.test(first)) {
    return first.toLowerCase() === "serif" ? "Times New Roman" :
           first.toLowerCase() === "monospace" ? "Courier New" : "Arial";
  }
  return first || "Arial";
}

function normalizePdfFontName(name){
  let raw = String(name || "").replace(/^\w+\+/, "").trim();
  if (!raw) return "Arial";
  raw = raw.replace(/PSMT$|PS-BoldMT$|MT$|Regular$/i, "");
  raw = raw.replace(/[-_](Bold|Italic|Oblique|Regular|Medium|Semibold|Demi|Black|Light)$/i, "");
  const map = [
    [/TimesNewRoman/i, "Times New Roman"],
    [/Times-Roman/i, "Times New Roman"],
    [/Arial/i, "Arial"],
    [/Aptos/i, "Aptos"],
    [/Calibri/i, "Calibri"],
    [/Cambria/i, "Cambria"],
    [/CourierNew/i, "Courier New"],
    [/Courier/i, "Courier New"],
    [/Helvetica/i, "Arial"],
    [/Georgia/i, "Georgia"],
    [/Verdana/i, "Verdana"],
    [/Tahoma/i, "Tahoma"],
    [/Trebuchet/i, "Trebuchet MS"],
    [/Symbol/i, "Symbol"]
  ];
  for (const [re, value] of map) if (re.test(raw)) return value;
  return raw || "Arial";
}

function safeWordFont(fontFamily){
  const raw = String(fontFamily || "").trim();
  if (!raw) return "Arial";
  if (/sans-serif/i.test(raw)) return "Arial";
  if (/serif/i.test(raw) && !/sans/i.test(raw)) return "Times New Roman";
  if (/monospace/i.test(raw)) return "Courier New";
  return normalizePdfFontName(raw);
}

function detectFontStyle(page, fontName){
  try{
    const fontObj = page.commonObjs.get(fontName);
    const rawName = (fontObj && (fontObj.name || fontObj.fallbackName)) || fontName || "";
    return {
      bold: /bold|black|heavy|demi|semibold/i.test(rawName),
      italic: /italic|oblique/i.test(rawName),
      family: normalizePdfFontName(rawName)
    };
  } catch(e){
    return { bold:false, italic:false, family:"Arial" };
  }
}

function median(values){
  if (!values.length) return 12;
  const a = values.slice().sort((x,y)=>x-y);
  return a[Math.floor(a.length/2)];
}

function cleanPdfText(str){
  return String(str || "").replace(/\u00a0/g," ").replace(/[\u200B\u200C\u200D]/g,"");
}

function detectListMarker(text){
  const bullet = text.match(/^\s*([•◦▪▫‣⁃●○■□])\s+/);
  if (bullet) return {type:"bullet", marker:bullet[1], prefixLength:bullet[0].length};
  const numbered = text.match(/^\s*(\d+)[.)]\s+/);
  if (numbered) return {type:"number", marker:numbered[1], prefixLength:numbered[0].length};
  const alpha = text.match(/^\s*([A-Za-z])[.)]\s+/);
  if (alpha) return {type:"number", marker:alpha[1], prefixLength:alpha[0].length};
  return null;
}

/*
 * Layout-aware extraction for normal editable Word paragraphs.
 * It intentionally does NOT create text boxes. The PDF is interpreted as
 * lines -> paragraphs -> runs, then reconstructed with normal WordprocessingML.
 */
function normalizePdfGlyphText(text, item = {}){
  let t = cleanPdfText(text);
  // Some PDF fonts expose bullets through private-use glyphs. When the
  // structure tree says this is a list label, normalize it to a real bullet
  // character so Word doesn't receive a private glyph such as U+F095/U+F0B7.
  if (item.structRole === "Lbl" || /Symbol|Wingdings|Zapf/i.test(item.family || item.fontName || "")) {
    t = t.replace(/[\uF000-\uF8FF]/g, "•");
  }
  return t;
}

function buildStructRoleMap(structTree){
  const roleById = new Map();
  function walk(node, inheritedRole = null){
    if (!node) return;
    if (node.type === "content" && node.id){
      roleById.set(node.id, inheritedRole || null);
      return;
    }
    const role = node.role || inheritedRole || null;
    if (Array.isArray(node.children)) node.children.forEach(child => walk(child, role));
  }
  walk(structTree, null);
  return roleById;
}

function semanticRoleForItem(item, activeRoles){
  const roles = Array.isArray(activeRoles) ? activeRoles.filter(Boolean) : [];
  if (roles.includes("H1")) return "H1";
  if (roles.includes("H2")) return "H2";
  if (roles.includes("H3")) return "H3";
  if (roles.includes("TH")) return "TH";
  if (roles.includes("TD")) return "TD";
  if (roles.includes("LBody")) return "LBody";
  if (roles.includes("Lbl")) return "Lbl";
  if (roles.includes("LI")) return "LI";
  if (roles.includes("L")) return "L";
  if (roles.includes("P")) return "P";
  if (roles.includes("Table")) return "Table";
  return null;
}

async function extractSemanticText(page, content){
  const roleById = new Map();
  try{
    if (typeof page.getStructTree === "function"){
      const tree = await page.getStructTree();
      if (tree) {
        const map = buildStructRoleMap(tree);
        for (const [id, role] of map) roleById.set(id, role);
      }
    }
  }catch(e){
    // Untagged PDFs simply fall back to geometric inference.
  }

  const textItems = [];
  const activeIds = [];
  for (const entry of content.items || []){
    if (!entry) continue;
    if (entry.type === "beginMarkedContentProps"){
      activeIds.push(entry.id || null);
      continue;
    }
    if (entry.type === "beginMarkedContent"){
      activeIds.push(null);
      continue;
    }
    if (entry.type === "endMarkedContent"){
      activeIds.pop();
      continue;
    }
    if (typeof entry.str !== "string" || !entry.str.length) continue;
    const roles = activeIds.map(id => id ? roleById.get(id) : null).filter(Boolean);
    textItems.push({entry, roles, structRole: semanticRoleForItem(entry, roles)});
  }
  return { textItems, roleById };
}

function isBulletGlyph(text){
  return /^[•◦▪▫‣⁃●○■□\uF000-\uF8FF]$/.test(String(text || "").trim());
}

function getLineListInfo(items, text){
  const first = items[0];
  if (first && (first.structRole === "Lbl" || isBulletGlyph(first.text)) && items.length > 1){
    return { type:"bullet", marker:"•", markerItem:first, bodyX:items[1].x };
  }
  const m = String(text || "").match(/^\s*(\d+)[.)]\s+/);
  if (m) return { type:"number", marker:m[1], prefix:m[0] };
  const a = String(text || "").match(/^\s*([A-Za-z])[.)]\s+/);
  if (a) return { type:"alpha", marker:a[1], prefix:a[0] };
  return null;
}

function semanticHeadingRole(line, medianSize){
  if (line.structRole === "H1" || line.size >= medianSize * 1.85) return "H1";
  if (line.structRole === "H2" || line.size >= medianSize * 1.42) return "H2";
  if (line.structRole === "H3" || (line.bold && line.size >= medianSize * 1.10)) return "H3";
  return null;
}

function buildTableCandidates(lines){
  // Detect simple Word-style tables from repeated X positions. This is much
  // safer than treating every multi-item line as a table: a candidate needs
  // repeated second-column starts across at least three adjacent rows.
  const candidates = [];
  let i = 0;
  while (i < lines.length){
    const row = lines[i];
    if (!row || row.items.length < 2){ i++; continue; }
    const secondX = row.items[1].x;
    let j = i + 1;
    const rows = [row];
    while (j < lines.length){
      const r = lines[j];
      if (!r || r.items.length < 2) break;
      if (Math.abs(r.items[1].x - secondX) > 4.5) break;
      if (r.x !== row.x && Math.abs(r.x-row.x)>5) break;
      rows.push(r);
      j++;
    }
    if (rows.length >= 3){
      const hasEnoughGap = rows.every(r => r.items[1].x - r.items[0].endX >= -2);
      if (hasEnoughGap) {
        candidates.push({start:i,end:j-1,rows,secondX});
        i = j;
        continue;
      }
    }
    i++;
  }
  return candidates;
}

async function extractPageStructured(page){
  const content = await page.getTextContent({
    includeMarkedContent: true,
    disableCombineTextItems: false
  });
  const styles = content.styles || {};
  const semantic = await extractSemanticText(page, content);
  const roleQueue = semantic.textItems;
  let semanticCursor = 0;
  const raw = [];

  for (const item of content.items){
    if (!item || typeof item.str !== "string" || !item.str.length) continue;
    const semanticInfo = roleQueue[semanticCursor++] || {roles:[],structRole:null};
    const style = styles[item.fontName] || {};
    const m = item.transform || [1,0,0,1,0,0];
    const size = Math.max(4, Math.hypot(m[2], m[3]) || item.height || 10);
    const x = Number(m[4] || 0);
    const y = Number(m[5] || 0);
    const font = detectFontStyle(page, item.fontName);
    const family = safeWordFont(font.family || style.fontFamily);
    const width = Math.abs(Number(item.width || 0));
    const text = normalizePdfGlyphText(item.str, {
      structRole: semanticInfo.structRole,
      family,
      fontName:item.fontName
    });
    if (!text.trim()) continue;
    raw.push({
      text, x, y, width,
      endX:x + width,
      size,
      fontName:item.fontName,
      family,
      bold:font.bold,
      italic:font.italic,
      ascent:style.ascent,
      descent:style.descent,
      structRole:semanticInfo.structRole,
      structRoles:semanticInfo.roles || [],
      hasEOL:!!item.hasEOL,
      transform:m
    });
  }

  // Cluster by baseline. The tolerance is proportional to font size and is
  // deliberately tighter than the previous version so nearby paragraphs don't
  // collapse into a single line.
  const lines = [];
  for (const item of raw){
    let best = null;
    let bestDiff = Infinity;
    for (const line of lines){
      const tolerance = Math.max(1.4, Math.min(item.size, line.size) * 0.22);
      const diff = Math.abs(line.y - item.y);
      if (diff <= tolerance && diff < bestDiff){
        best = line;
        bestDiff = diff;
      }
    }
    if (!best){
      best = {y:item.y, size:item.size, items:[]};
      lines.push(best);
    }
    best.items.push(item);
    best.size = Math.max(best.size, item.size);
  }

  lines.sort((a,b)=>b.y-a.y);
  for (const line of lines){
    line.items.sort((a,b)=>a.x-b.x);
    for(let i=1;i<line.items.length;i++){
      const prev=line.items[i-1];
      const cur=line.items[i];
      const gap=cur.x-prev.endX;
      // PDF.js may split words into separate items. Reinsert a space when the
      // geometry clearly contains one, but never between a bullet and its body.
      if(gap > Math.max(1.25,cur.size*0.16) &&
         prev.structRole !== "Lbl" && cur.structRole !== "Lbl" &&
         !/^\s/.test(cur.text) && !/\s$/.test(prev.text)){
        cur.text = " " + cur.text;
      }
    }
  }

  const pageWidth = page.view[2] - page.view[0];
  const pageHeight = page.view[3] - page.view[1];
  const medianSize = median(raw.map(x=>x.size));
  const result = [];

  for (let index=0; index<lines.length; index++){
    const source = lines[index];
    let items = source.items.slice();
    if (!items.length) continue;

    // Remove standalone list-label glyphs from the text runs. The DOCX will
    // use native Word numbering for bullets instead of a font-specific glyph.
    const textBefore = items.map(x=>x.text).join("");
    const listInfo = getLineListInfo(items, textBefore);
    if (listInfo && listInfo.type === "bullet" && listInfo.markerItem === items[0]){
      items = items.slice(1);
    }
    if (!items.length) continue;

    const text = items.map(x=>x.text).join("").replace(/[\t\r\n]+/g," ").trim();
    if (!text) continue;
    const right = Math.max(...items.map(i=>i.endX));
    const first = items[0];
    const center = (first.x + right) / 2;
    const size = median(items.map(i=>i.size));
    const boldRatio = items.filter(i=>i.bold).length / items.length;
    const italicRatio = items.filter(i=>i.italic).length / items.length;
    const role = items.reduce((best,it)=>{
      const r=it.structRole;
      if (r === "H1" || r === "H2" || r === "H3") return r;
      return best || r;
    }, null);

    const normalizedList = listInfo && listInfo.type === "bullet"
      ? {type:"bullet", marker:"•", bodyX:first.x}
      : listInfo;
    const heading = semanticHeadingRole({structRole:role,size,bold:boldRatio>=0.5}, medianSize);

    let align = "left";
    if (Math.abs(center - pageWidth/2) < pageWidth * 0.055) align = "center";
    else if (first.x < pageWidth*0.08 && right > pageWidth*0.90) align = "both";

    result.push({
      index, text, items,
      x:first.x, right, y:source.y, size,
      bold:boldRatio >= 0.5,
      italic:italicRatio >= 0.5,
      align,
      marker:normalizedList,
      semanticRole:role,
      headingRole:heading,
      isHeading:heading === "H1",
      isSubheading:heading === "H2" || heading === "H3",
      nextGap:0, prevGap:0,
      isParagraphBreak:false,
      hasEOL:!!source.items[source.items.length-1]?.hasEOL
    });
  }

  for(let i=0;i<result.length;i++){
    const line = result[i];
    const next = result[i+1];
    const prev = result[i-1];
    line.nextGap = next ? Math.max(0,line.y-next.y) : 0;
    line.prevGap = prev ? Math.max(0,prev.y-line.y) : 0;

    const nextIsList = !!next?.marker;
    const thisIsList = !!line.marker;
    const sameIndent = next && Math.abs(line.x-next.x) <= Math.max(4.5,line.size*0.42);
    const similarSize = next && Math.abs(line.size-next.size) <= Math.max(0.8,medianSize*0.09);
    const sameFamily = next && safeWordFont(line.items[0]?.family) === safeWordFont(next.items[0]?.family);
    const expectedLeading = Math.max(line.size*1.05, medianSize*1.05);
    const tightLeading = next && line.nextGap <= Math.max(line.size*1.38,medianSize*1.38);
    const semanticBoundary = line.headingRole || next?.headingRole || line.semanticRole === "TH" || next?.semanticRole === "TH";
    const verticalGap = line.nextGap > Math.max(expectedLeading*1.42, medianSize*1.55);

    line.isParagraphBreak = !next ||
      !!line.headingRole || !!next?.headingRole ||
      thisIsList || nextIsList ||
      semanticBoundary || verticalGap ||
      !sameIndent || !similarSize || !sameFamily ||
      (!tightLeading && !line.hasEOL);
  }

  // Detect native table-like regions before paragraph grouping.
  const tableCandidates = buildTableCandidates(result);
  const tableLineIndexes = new Set();
  const tables = [];
  for (const candidate of tableCandidates){
    const rows = candidate.rows.map((line,rowIndex)=>{
      const splitX = candidate.secondX;
      const leftItems = line.items.filter(it=>it.x < splitX + 0.1);
      const rightItems = line.items.filter(it=>it.x >= splitX - 0.1);
      return {
        y:line.y,
        cells:[
          leftItems.map(it=>it.text).join("").trim(),
          rightItems.map(it=>it.text).join("").trim()
        ],
        header: rowIndex === 0 || line.semanticRole === "TH"
      };
    });
    if (rows.some(r=>r.cells[0] && r.cells[1])){
      tables.push({
        startY:candidate.rows[0].y,
        x:candidate.rows[0].x,
        width:Math.max(...candidate.rows.map(r=>r.right))-candidate.rows[0].x,
        columns:[candidate.rows[0].x,candidate.secondX],
        rows
      });
      candidate.rows.forEach(r=>tableLineIndexes.add(r.index));
    }
  }

  const paragraphs = [];
  let current = null;
  for(let i=0;i<result.length;i++){
    const line = result[i];
    if (tableLineIndexes.has(line.index)) continue;
    if (!current){
      current={lines:[line],x:line.x,y:line.y,size:line.size,marker:line.marker,align:line.align};
      continue;
    }
    const prev=current.lines[current.lines.length-1];
    const sameIndent=Math.abs(prev.x-line.x)<=Math.max(4.5,medianSize*0.45);
    const sameSize=Math.abs(prev.size-line.size)<=Math.max(0.8,medianSize*0.09);
    const sameFamily=safeWordFont(prev.items[0]?.family)===safeWordFont(line.items[0]?.family);
    const canJoin=!prev.isParagraphBreak && !line.marker && !line.headingRole &&
      !prev.headingRole && sameIndent && sameSize && sameFamily;
    if (canJoin) current.lines.push(line);
    else { paragraphs.push(current); current={lines:[line],x:line.x,y:line.y,size:line.size,marker:line.marker,align:line.align}; }
  }
  if (current) paragraphs.push(current);

  for (const p of paragraphs){
    p.lines.forEach((line,idx)=>{
      line.paragraphIndex=paragraphs.indexOf(p);
      line.isFirstLine=idx===0;
      line.isLastLine=idx===p.lines.length-1;
    });
    p.first=p.lines[0];
    p.last=p.lines[p.lines.length-1];
    p.text=p.lines.map(l=>l.text).join(" ").replace(/[\t\r\n]+/g," ").trim();
    p.size=median(p.lines.map(l=>l.size));
    p.bold=p.lines.filter(l=>l.bold).length/p.lines.length>=0.5;
    p.italic=p.lines.filter(l=>l.italic).length/p.lines.length>=0.5;
    p.headingRole=p.first.headingRole;
    p.isHeading=p.headingRole === "H1";
    p.isSubheading=p.headingRole === "H2" || p.headingRole === "H3";
    p.marker=p.first.marker;
    p.align=p.first.align;
    p.left=Math.max(0,p.first.x);
    p.right=Math.max(...p.lines.map(l=>l.right));
    p.lineGap=p.lines.length>1
      ? median(p.lines.slice(0,-1).map(l=>l.nextGap || l.size*1.15))
      : p.size*1.15;
    p.spaceAfter=p.last.nextGap || 0;
    p.firstLineY=p.first.y;
    p.lastLineY=p.last.y;
  }

  const blocks=[];
  paragraphs.forEach(p=>blocks.push({type:"paragraph", y:p.firstLineY, data:p}));
  tables.forEach(t=>blocks.push({type:"table", y:t.startY, data:t}));
  blocks.sort((a,b)=>b.y-a.y);

  return {
    width:pageWidth,
    height:pageHeight,
    lines:result,
    paragraphs,
    tables,
    blocks,
    medianSize,
    tagged:roleQueue.some(x=>x.structRole)
  };
}

/* Extract embedded raster images. */
async function extractPageImages(page){
  const images = [];
  try{
    const opList = await page.getOperatorList();
    const seen = new Set();
    for (let i=0;i<opList.fnArray.length;i++){
      if (opList.fnArray[i] !== pdfjsLib.OPS.paintImageXObject &&
          opList.fnArray[i] !== pdfjsLib.OPS.paintJpegXObject) continue;
      const imgId = opList.argsArray[i][0];
      if (seen.has(imgId)) continue;
      seen.add(imgId);
      try{
        const img = await new Promise((resolve,reject)=>{
          try{ page.objs.get(imgId, resolve); } catch(e){ reject(e); }
        });
        if (!img || !img.width || !img.height || !img.data) continue;
        const canvas = document.createElement("canvas");
        canvas.width = img.width; canvas.height = img.height;
        const ctx = canvas.getContext("2d");
        const px = img.width * img.height;
        let rgba;
        if (img.data.length === px * 4) {
          rgba = new Uint8ClampedArray(img.data);
        } else if (img.data.length === px * 3) {
          rgba = new Uint8ClampedArray(px * 4);
          for(let p=0;p<px;p++){
            rgba[p*4]=img.data[p*3];
            rgba[p*4+1]=img.data[p*3+1];
            rgba[p*4+2]=img.data[p*3+2];
            rgba[p*4+3]=255;
          }
        } else continue;
        ctx.putImageData(new ImageData(rgba,img.width,img.height),0,0);
        images.push({
          dataUrl:canvas.toDataURL("image/png"),
          width:img.width,
          height:img.height
        });
      }catch(e){}
    }
  }catch(e){}
  return images;
}

function buildWordRunXml(item){
  const halfPt = Math.max(2, Math.round(item.size * 2));
  const family = xmlAttr(safeWordFont(item.family));
  const rPr = [
    `<w:rFonts w:ascii="${family}" w:hAnsi="${family}" w:cs="${family}"/>`,
    `<w:sz w:val="${halfPt}"/><w:szCs w:val="${halfPt}"/>`,
    item.bold ? "<w:b/><w:bCs/>" : "",
    item.italic ? "<w:i/><w:iCs/>" : ""
  ].join("");
  return `<w:r><w:rPr>${rPr}</w:rPr><w:t xml:space="preserve">${xmlEscape(item.text)}</w:t></w:r>`;
}

function twips(pt){ return Math.max(0,Math.round(Number(pt||0)*20)); }

function buildPrecisionParagraphXml(paragraph, pageWidth, pageHeight, marginLeft=72, marginRight=72, marginTop=72){
  const first = paragraph.first;
  const relativeLeft = Math.max(0, paragraph.left - marginLeft);
  const relativeRight = Math.max(0, (pageWidth - marginRight) - paragraph.right);
  const isBullet = paragraph.marker?.type === "bullet";
  const isNumbered = paragraph.marker && paragraph.marker.type !== "bullet";

  let left = relativeLeft;
  let hanging = 0;
  if (isBullet){
    // In the source PDF the bullet sits 18pt before the text. Reproduce that
    // with a real Word hanging indent rather than a literal bullet glyph.
    left = Math.max(relativeLeft, (paragraph.first.marker?.bodyX || paragraph.left) - marginLeft);
    hanging = 18;
  }

  const linePt = Math.max(9, paragraph.lines.length > 1
    ? (paragraph.lineGap || paragraph.size * 1.15)
    : paragraph.size * 1.05);
  const lineTwips = twips(linePt);

  // Convert the PDF baseline geometry into Word paragraph spacing. Word uses
  // normal flow, so we preserve the vertical rhythm rather than using text
  // boxes. The first paragraph gets the document's top margin; later paragraphs
  // use the gap between PDF baselines minus the previous line box.
  const previous = paragraph._previous;
  let beforePt = 0;
  if (previous){
    const baselineGap = Math.max(0, previous.lastLineY - paragraph.firstLineY);
    const previousLineHeight = Math.max(9, previous.lines.length > 1
      ? previous.lineGap || previous.size*1.05
      : previous.size*1.05);
    beforePt = Math.max(0, baselineGap - previousLineHeight);
  }
  const afterPt = 0;

  let align = paragraph.align === "right" ? "right" : paragraph.align === "center" ? "center" : paragraph.align === "both" ? "both" : "left";
  if (isBullet || isNumbered) align = "left";

  const styleId = paragraph.isHeading ? "Heading1" : paragraph.isSubheading ? "Heading2" : "Normal";
  const pPr = [
    `<w:pStyle w:val="${styleId}"/>`,
    `<w:jc w:val="${align}"/>`,
    `<w:ind w:left="${twips(left)}" w:right="${twips(relativeRight)}"${hanging ? ` w:hanging="${twips(hanging)}"` : ""}/>`,
    `<w:spacing w:before="${twips(beforePt)}" w:after="${twips(afterPt)}" w:line="${Math.max(120,lineTwips)}" w:lineRule="exact"/>`,
    paragraph.isHeading ? "<w:keepNext/><w:keepLines/>" : "",
    isBullet ? `<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>` : "",
  ].join("");

  let runs = "";
  paragraph.lines.forEach((line,lineIndex)=>{
    if (lineIndex > 0) runs += `<w:r><w:br/></w:r>`;
    line.items.forEach(item=>{ runs += buildWordRunXml(item); });
  });

  return `<w:p><w:pPr>${pPr}</w:pPr>${runs}</w:p>`;
}

function buildDocxNumberingXml(){
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
<w:abstractNum w:abstractNumId="0">
<w:multiLevelType w:val="singleLevel"/>
<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="•"/><w:lvlJc w:val="left"/>
<w:pPr><w:tabs><w:tab w:val="num" w:pos="360"/></w:tabs><w:ind w:left="360" w:hanging="360"/></w:pPr>
<w:rPr><w:rFonts w:ascii="Symbol" w:hAnsi="Symbol" w:hint="default"/></w:rPr></w:lvl>
</w:abstractNum>
<w:abstractNum w:abstractNumId="1">
<w:multiLevelType w:val="singleLevel"/>
<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/>
<w:pPr><w:tabs><w:tab w:val="num" w:pos="360"/></w:tabs><w:ind w:left="360" w:hanging="360"/></w:pPr>
</w:lvl>
</w:abstractNum>
<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>
<w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num>
</w:numbering>`;
}

function buildWordImageXml(index, widthEmu, heightEmu){
  const rId = `rIdImg${index}`;
  return `<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:drawing>
<wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" distT="0" distB="0" distL="0" distR="0">
<wp:extent cx="${widthEmu}" cy="${heightEmu}"/>
<wp:effectExtent l="0" t="0" r="0" b="0"/>
<wp:docPr id="${index}" name="Image${index}"/>
<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
<pic:nvPicPr><pic:cNvPr id="${index}" name="Image${index}"/><pic:cNvPicPr/></pic:nvPicPr>
<pic:blipFill><a:blip r:embed="${rId}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>
<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${widthEmu}" cy="${heightEmu}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>
</pic:pic></a:graphicData></a:graphic></wp:inline>
</w:drawing></w:r></w:p>`;
}

function buildDocxCoreXml(){
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties"
 xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/"
 xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
<dc:title>PDF Toolkit - Converted Document</dc:title>
<dc:creator>PDF Toolkit</dc:creator>
<cp:lastModifiedBy>PDF Toolkit</cp:lastModifiedBy>
</cp:coreProperties>`;
}

function buildDocxStylesXml(){
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
<w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="22"/><w:szCs w:val="22"/><w:lang w:val="en-US"/></w:rPr></w:rPrDefault></w:docDefaults>
<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/><w:rPr><w:sz w:val="22"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:qFormat/><w:pPr><w:keepNext/><w:keepLines/></w:pPr></w:style>
<w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:basedOn w:val="Normal"/><w:qFormat/><w:pPr><w:keepNext/><w:keepLines/></w:pPr></w:style>
</w:styles>`;
}

function buildDocxSettingsXml(){
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
<w:zoom w:percent="100"/>
<w:compat/>
</w:settings>`;
}

/* Build an editable DOCX using WordprocessingML directly. */
async function buildAdvancedDocx(pages){
  const zip = new JSZip();
  let bodyXml = "";
  let relsXml = "";
  const mediaFolder = zip.folder("word").folder("media");
  const imageTypes = new Set();
  let imgIndex = 0;

  pages.forEach((page,pIdx)=>{
    const marginLeft = 72;
    const marginRight = 72;
    const marginTop = 72;
    const marginBottom = 72;

    // Previous paragraph is used to reconstruct vertical rhythm from PDF
    // baseline coordinates. This keeps normal Word flow while staying close
    // to the source document's spacing.
    let previous = null;
    for (const block of page.blocks || page.paragraphs.map(p=>({type:"paragraph",y:p.firstLineY,data:p}))){
      if (block.type === "paragraph"){
        const paragraph = block.data;
        paragraph._previous = previous;
        bodyXml += buildPrecisionParagraphXml(
          paragraph,
          page.width,
          page.height,
          marginLeft,
          marginRight,
          marginTop
        );
        previous = paragraph;
      } else if (block.type === "table"){
        bodyXml += buildWordTableXml(block.data, page.width, marginLeft);
        previous = null;
      }
    }

    // Images are normal inline Word images. If the PDF contains images but no
    // usable placement information, place them after the text content rather
    // than dropping them.
    for (const img of page.images || []){
      imgIndex++;
      const base64 = img.dataUrl.split(",")[1];
      mediaFolder.file(`image${imgIndex}.png`,base64,{base64:true});
      imageTypes.add("png");
      const maxW = 5486400;
      const nativeW = Math.max(1,img.width*9525);
      const nativeH = Math.max(1,img.height*9525);
      const emuW = Math.min(maxW,nativeW);
      const scale = emuW/nativeW;
      const emuH = Math.round(nativeH*scale);
      bodyXml += buildWordImageXml(imgIndex,Math.round(emuW),emuH);
      relsXml += `<Relationship Id="rIdImg${imgIndex}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image${imgIndex}.png"/>`;
    }

    if (pIdx < pages.length-1){
      bodyXml += `<w:p><w:r><w:br w:type="page"/></w:r></w:p>`;
    }
  });

  const first = pages[0] || {width:612,height:792};
  const pageW = Math.round((first.width/72)*1440);
  const pageH = Math.round((first.height/72)*1440);

  bodyXml += `<w:sectPr>
<w:pgSz w:w="${pageW}" w:h="${pageH}"/>
<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="0" w:footer="0" w:gutter="0"/>
<w:cols w:num="1"/>
</w:sectPr>`;

  zip.file("[Content_Types].xml",`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
${[...imageTypes].map(ext=>`<Default Extension="${ext}" ContentType="image/${ext}"/>`).join("")}
<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>
<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>
</Types>`);

  zip.folder("_rels").file(".rels",`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
</Relationships>`);

  zip.folder("word").folder("_rels").file("document.xml.rels",
`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${relsXml}
<Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
<Relationship Id="rIdSettings" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>
<Relationship Id="rIdNumbering" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>
</Relationships>`);

  zip.folder("word").file("document.xml",
`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
 xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
 xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
 xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
 xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
<w:body>${bodyXml}</w:body></w:document>`);

  zip.folder("docProps").file("core.xml",buildDocxCoreXml());
  zip.folder("word").file("styles.xml",buildDocxStylesXml());
  zip.folder("word").file("settings.xml",buildDocxSettingsXml());
  zip.folder("word").file("numbering.xml",buildDocxNumberingXml());
  return zip.generateAsync({
    type:"blob",
    mimeType:"application/vnd.openxmlformats-officedocument.wordprocessingml.document"
  });
}

function buildWordTableXml(table, pageWidth, marginLeft=72){
  const rows = table.rows || [];
  if (!rows.length) return "";
  const firstCol = Math.max(900, twips((table.columns?.[1] || 180) - (table.columns?.[0] || marginLeft)));
  const totalWidth = Math.max(firstCol + 900, twips(table.width || 160));
  const secondCol = Math.max(900, totalWidth - firstCol);
  let xml = `<w:tbl><w:tblPr><w:tblW w:w="${totalWidth}" w:type="dxa"/><w:tblBorders><w:top w:val="nil"/><w:left w:val="nil"/><w:bottom w:val="nil"/><w:right w:val="nil"/><w:insideH w:val="nil"/><w:insideV w:val="nil"/>
</w:tblBorders><w:tblLayout w:type="fixed"/></w:tblPr>
<w:tblGrid><w:gridCol w:w="${firstCol}"/><w:gridCol w:w="${secondCol}"/></w:tblGrid>`;
  rows.forEach((row,idx)=>{
    xml += `<w:tr>`;
    row.cells.forEach((cell,ci)=>{
      const width=ci===0?firstCol:secondCol;
      const text=xmlEscape(cell||"");
      xml += `<w:tc><w:tcPr><w:tcW w:w="${width}" w:type="dxa"/><w:tcMar><w:top w:w="0" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:start w:w="0" w:type="dxa"/><w:end w:w="0" w:type="dxa"/></w:tcMar></w:tcPr>`;
      xml += `<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/>${row.header ? "<w:b/>" : ""}<w:sz w:val="24"/></w:rPr><w:t xml:space="preserve">${text}</w:t></w:r></w:p></w:tc>`;
    });
    xml += `</w:tr>`;
  });
  return xml + `</w:tbl>`;
}

/* Build a layout-preserving DOCX with editable, absolutely positioned Word text boxes. */
function buildExactEditableTextBoxXml(line, pageWidth, pageHeight, shapeId){
  const top = Math.max(0, pageHeight - line.y - (line.size * 0.92));
  const left = Math.max(0, line.x);
  const textWidth = Math.max(24, Math.min(pageWidth - left, (line.right - line.x) + Math.max(8, line.size * 0.8)));
  const textHeight = Math.max(line.size * 1.45, Math.min(line.nextGap || line.size * 1.5, line.size * 3.5));
  const style = [
    `position:absolute`,
    `left:${left.toFixed(2)}pt`,
    `top:${top.toFixed(2)}pt`,
    `width:${textWidth.toFixed(2)}pt`,
    `height:${textHeight.toFixed(2)}pt`,
    `mso-position-horizontal:absolute`,
    `mso-position-horizontal-relative:page`,
    `mso-position-vertical:absolute`,
    `mso-position-vertical-relative:page`,
    `mso-wrap-style:none`,
    `z-index:${shapeId}`,
    `margin:0`,
    `padding:0`
  ].join(";");

  const runs = line.items.map(buildWordRunXml).join("");
  const pPr = `<w:pPr><w:spacing w:before="0" w:after="0" w:line="${Math.max(120, Math.round(line.size * 20))}" w:lineRule="exact"/><w:jc w:val="left"/></w:pPr>`;

  return `<w:r><w:pict>
<v:rect id="TextBox${shapeId}" filled="f" stroked="f" style="${xmlAttr(style)}">
<v:textbox inset="0,0,0,0" style="mso-fit-shape-to-text:t">
<w:txbxContent><w:p>${pPr}${runs}</w:p></w:txbxContent>
</v:textbox>
</v:rect>
</w:pict></w:r>`;
}
function buildSectionXml(page){
  const pageW = Math.max(1, Math.min(31680, Math.round(page.width * 20)));
  const pageH = Math.max(1, Math.min(31680, Math.round(page.height * 20)));
  return `<w:sectPr><w:pgSz w:w="${pageW}" w:h="${pageH}"/><w:pgMar w:top="0" w:right="0" w:bottom="0" w:left="0" w:header="0" w:footer="0" w:gutter="0"/><w:cols w:num="1"/><w:docGrid w:linePitch="240"/></w:sectPr>`;
}

async function buildExactEditableDocx(pages){
  const zip = new JSZip();
  let bodyXml = "";
  let shapeId = 1;

  pages.forEach((page, pIdx)=>{
    let pageShapes = "";
    for(const line of page.lines){
      pageShapes += buildExactEditableTextBoxXml(line, page.width, page.height, shapeId++);
    }

    // One zero-height-ish anchor paragraph per PDF page prevents hundreds of
    // flow paragraphs from pushing the absolutely positioned text downward.
    bodyXml += `<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="1" w:lineRule="exact"/></w:pPr>${pageShapes}`;
    if(pIdx < pages.length - 1){
      bodyXml += `</w:p><w:p><w:pPr>${buildSectionXml(page)}</w:pPr></w:p>`;
    } else {
      bodyXml += `</w:p>${buildSectionXml(page)}`;
    }
  });

  zip.file("[Content_Types].xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>
</Types>`);

  zip.folder("_rels").file(".rels", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
</Relationships>`);

  zip.folder("word").file("document.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
 xmlns:v="urn:schemas-microsoft-com:vml"
 xmlns:o="urn:schemas-microsoft-com:office:office"
 xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
<w:body>${bodyXml}</w:body></w:document>`);

  zip.folder("docProps").file("core.xml",buildDocxCoreXml());
  zip.folder("word").file("styles.xml", buildDocxStylesXml());
  zip.folder("word").file("settings.xml", buildDocxSettingsXml());

  return zip.generateAsync({
    type:"blob",
    mimeType:"application/vnd.openxmlformats-officedocument.wordprocessingml.document"
  });
}
/* Render each PDF page to a high-resolution image for maximum visual fidelity. */
async function buildExactLayoutDocx(pdf){
  const zip = new JSZip();
  let bodyXml = "";
  let relsXml = "";
  const mediaFolder = zip.folder("word").folder("media");
  const scale = 2.5;

  for(let i=1;i<=pdf.numPages;i++){
    setStatus("processing",`Rendering page ${i} of ${pdf.numPages} at high quality…`);
    const page = await pdf.getPage(i);
    const viewport = page.getViewport({scale});
    const canvas = document.createElement("canvas");
    canvas.width = Math.ceil(viewport.width);
    canvas.height = Math.ceil(viewport.height);
    const ctx = canvas.getContext("2d",{alpha:false});
    await page.render({canvasContext:ctx,viewport,background:"#ffffff"}).promise;

    const dataUrl = canvas.toDataURL("image/png");
    const base64 = dataUrl.split(",")[1];
    const index = i;
    mediaFolder.file(`page${index}.png`,base64,{base64:true});
    relsXml += `<Relationship Id="rIdPage${index}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/page${index}.png"/>`;

    // Keep the rendered PDF page at its real PDF aspect ratio and within a
    // Word page. PDF.js viewport dimensions are in CSS points (72/in).
    // Word uses twentieths of a point for page size and EMUs for images.
    const maxWIn = 8.0;
    const maxHIn = 10.5;
    const pdfWIn = viewport.width / 72;
    const pdfHIn = viewport.height / 72;
    const fit = Math.min(maxWIn / pdfWIn, maxHIn / pdfHIn);
    const emuW = Math.round(pdfWIn * fit * 914400);
    const emuH = Math.round(pdfHIn * fit * 914400);

    bodyXml += `<w:p><w:pPr><w:jc w:val="center"/><w:spacing w:before="0" w:after="0" w:line="240"/></w:pPr>
<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">
<wp:extent cx="${emuW}" cy="${emuH}"/><wp:effectExtent l="0" t="0" r="0" b="0"/>
<wp:docPr id="${index}" name="PDF Page ${index}"/>
<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
<pic:pic><pic:nvPicPr><pic:cNvPr id="${index}" name="PDF Page ${index}"/><pic:cNvPicPr/></pic:nvPicPr>
<pic:blipFill><a:blip r:embed="rIdPage${index}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>
<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${emuW}" cy="${emuH}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>
</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`;
    if(i<pdf.numPages) bodyXml += `<w:p><w:r><w:br w:type="page"/></w:r></w:p>`;
  }

  // Use the PDF's actual first-page dimensions for the Word section.
  // Word page dimensions are twentieths of a point.
  const firstPage = await pdf.getPage(1);
  const firstViewport = firstPage.getViewport({scale:1});
  const pageW = Math.max(1, Math.min(31680, Math.round(firstViewport.width * 20)));
  const pageH = Math.max(1, Math.min(31680, Math.round(firstViewport.height * 20)));
  bodyXml += `<w:sectPr><w:pgSz w:w="${pageW}" w:h="${pageH}"/><w:pgMar w:top="0" w:right="0" w:bottom="0" w:left="0" w:header="0" w:footer="0"/></w:sectPr>`;

  zip.file("[Content_Types].xml",`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Default Extension="png" ContentType="image/png"/>
<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>
</Types>`);

  zip.folder("_rels").file(".rels",`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
</Relationships>`);

  zip.folder("word").folder("_rels").file("document.xml.rels",`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${relsXml}
<Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
<Relationship Id="rIdSettings" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/></Relationships>`);

  zip.folder("word").file("document.xml",`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
 xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
 xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
 xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
 xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
<w:body>${bodyXml}</w:body></w:document>`);

  zip.folder("docProps").file("core.xml",buildDocxCoreXml());
  zip.folder("word").file("styles.xml", buildDocxStylesXml());
  zip.folder("word").file("settings.xml", buildDocxSettingsXml());
  return zip.generateAsync({
    type:"blob",
    mimeType:"application/vnd.openxmlformats-officedocument.wordprocessingml.document"
  });
}


/* Simple PDF -> Word: plain editable text only. */
function normalizePlainText(text){
  return String(text || "")
    .replace(/\u00a0/g, " ")
    .replace(/[\uF0B7\uF0A7\uF0A8\uF0B0]/g, "•")
    .replace(/[\u200B-\u200D\uFEFF]/g, "")
    .replace(/[ \t]+$/g, "")
    .trim();
}

async function extractPlainTextPage(page){
  const content = await page.getTextContent({
    normalizeWhitespace: false,
    disableCombineTextItems: false
  });
  const items = (content.items || [])
    .map((item, index) => {
      const t = item.transform || [1,0,0,1,0,0];
      const text = normalizePlainText(item.str);
      return {
        index,
        text,
        x: Number(t[4] || 0),
        y: Number(t[5] || 0),
        height: Math.abs(Number(item.height || Math.abs(t[3]) || 10)),
        width: Number(item.width || 0)
      };
    })
    .filter(item => item.text);

  // PDF coordinates start at the bottom. Reading order is top-to-bottom,
  // then left-to-right. A small Y tolerance joins fragments on the same line.
  items.sort((a,b) => {
    const yTolerance = Math.max(2.5, Math.min(a.height,b.height) * 0.45);
    if (Math.abs(a.y - b.y) <= yTolerance) return a.x - b.x;
    return b.y - a.y;
  });

  const lines = [];
  for (const item of items){
    let line = lines[lines.length - 1];
    const tolerance = Math.max(2.5, item.height * 0.45);
    if (!line || Math.abs(line.y - item.y) > tolerance){
      line = { y:item.y, height:item.height, items:[] };
      lines.push(line);
    }
    line.items.push(item);
    line.height = Math.max(line.height, item.height);
  }

  return lines.map((line, index) => {
    line.items.sort((a,b) => a.x - b.x);
    let text = "";
    for (const item of line.items){
      const previous = line.items[line.items.indexOf(item) - 1];
      if (previous){
        const gap = item.x - (previous.x + previous.width);
        // Preserve a normal word boundary without attempting PDF layout reconstruction.
        if (gap > Math.max(1.5, item.height * 0.12) && !/^[,.;:!?%)\]}]/.test(item.text) && !/[([\{]$/.test(text)) {
          text += " ";
        }
      }
      text += item.text;
    }
    return { text:normalizePlainText(text), y:line.y, height:line.height };
  }).filter(line => line.text);
}

async function buildPlainTextDocx(pageTexts){
  const zip = new JSZip();
  let bodyXml = "";

  pageTexts.forEach((page, pageIndex) => {
    let previousY = null;
    page.lines.forEach((line) => {
      // Keep large vertical gaps as blank editable paragraphs, but do not
      // attempt to recreate fonts, boxes, coordinates, or other PDF styling.
      if (previousY !== null){
        const gap = previousY - line.y;
        if (gap > Math.max(line.height * 2.4, 24)) {
          bodyXml += `<w:p><w:r><w:t xml:space="preserve"> </w:t></w:r></w:p>`;
        }
      }
      bodyXml += `<w:p><w:r><w:t xml:space="preserve">${xmlEscape(line.text)}</w:t></w:r></w:p>`;
      previousY = line.y;
    });

    if (pageIndex < pageTexts.length - 1){
      bodyXml += `<w:p><w:r><w:br w:type="page"/></w:r></w:p>`;
    }
  });

  bodyXml += `<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="720" w:right="720" w:bottom="720" w:left="720"/></w:sectPr>`;

  zip.file("[Content_Types].xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>
<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
</Types>`);

  zip.folder("_rels").file(".rels", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
</Relationships>`);

  zip.folder("word").folder("_rels").file("document.xml.rels", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
<Relationship Id="rIdSettings" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>
</Relationships>`);

  zip.folder("word").file("document.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
<w:body>${bodyXml}</w:body>
</w:document>`);
  zip.folder("word").file("styles.xml", buildDocxStylesXml());
  zip.folder("word").file("settings.xml", buildDocxSettingsXml());
  zip.folder("docProps").file("core.xml", buildDocxCoreXml());

  return zip.generateAsync({
    type:"blob",
    mimeType:"application/vnd.openxmlformats-officedocument.wordprocessingml.document"
  });
}

async function doPdfToWord(){
  const s = getState();
  const buf = await s.files[0].arrayBuffer();
  await getPdfJs();
  const pdf = await pdfjsLib.getDocument({data:buf.slice(0)}).promise;
  const pages = [];
  let totalLines = 0;

  for(let i=1;i<=pdf.numPages;i++){
    setStatus("processing", `Extracting plain text from page ${i} of ${pdf.numPages}…`);
    const page = await pdf.getPage(i);
    const lines = await extractPlainTextPage(page);
    pages.push({lines});
    totalLines += lines.length;
  }

  if(totalLines === 0){
    throw new Error("No extractable text was found. If this is a scanned PDF, run OCR PDF first and then convert the searchable PDF to Word.");
  }

  setStatus("processing", "Creating a clean editable Word document…");
  const blob = await buildPlainTextDocx(pages);
  downloadBlob(blob, s.files[0].name.replace(/\.pdf$/i, "") + "_text.docx");
  setStatus("success", `Plain-text Word conversion complete: ${pdf.numPages} pages and ${totalLines} text lines.`);
}

/* ============================== PDF TO EXCEL (advanced: consistent columns + real number types) ============================== */
async function doPdfToExcel(){
  const s = getState();
  const buf = await s.files[0].arrayBuffer();
  await getPdfJs();
  const pdf = await pdfjsLib.getDocument({ data: buf }).promise;
  setStatus("processing", "Extracting text positions…");

  const wb = XLSX.utils.book_new();
  let sheetsAdded = 0;
  const NUM_RE = /^-?\$?\(?\d{1,3}(,\d{3})*(\.\d+)?\)?%?$/;

  function parseNumeric(text){
    if (!NUM_RE.test(text)) return null;
    let t = text.replace(/[$,]/g,"").trim();
    const isPct = t.endsWith("%");
    if (isPct) t = t.slice(0,-1);
    const negParen = /^\(.*\)$/.test(t);
    if (negParen) t = "-" + t.slice(1,-1);
    const n = parseFloat(t);
    if (isNaN(n)) return null;
    return isPct ? n/100 : n;
  }

  for (let pnum=1; pnum<=pdf.numPages; pnum++){
    const page = await pdf.getPage(pnum);
    const content = await page.getTextContent();
    if (content.items.length === 0) continue;

    // Pass 1: gather every text item's x-start across the whole page to find
    // consistent column boundaries (rather than re-guessing gaps per row).
    const allX = [];
    const rawItems = [];
    for (const item of content.items){
      if (!item.str || !item.str.trim()) continue;
      const x = item.transform[4], y = Math.round(item.transform[5]);
      allX.push(x);
      rawItems.push({ x, y, text: item.str });
    }
    if (rawItems.length === 0) continue;
    allX.sort((a,b)=>a-b);
    const bins = [allX[0]];
    for (let i=1;i<allX.length;i++){
      if (allX[i] - allX[i-1] > 14) bins.push(allX[i]);
    }
    function colFor(x){
      let idx = 0;
      for (let i=0;i<bins.length;i++){ if (x >= bins[i] - 0.5) idx = i; else break; }
      return idx;
    }

    // Pass 2: group into rows by y, then place each item's text into its column bin,
    // joining adjacent items that share a bin (wrapped words within the same cell).
    const rowsMap = [];
    for (const it of rawItems){
      let row = rowsMap.find(r => Math.abs(r.y - it.y) <= 3);
      if (!row){ row = { y: it.y, cells: {} }; rowsMap.push(row); }
      const col = colFor(it.x);
      row.cells[col] = row.cells[col] ? row.cells[col] + " " + it.text : it.text;
    }
    rowsMap.sort((a,b)=> b.y - a.y);

    const colCount = bins.length;
    const aoa = rowsMap.map(row=>{
      const arr = [];
      for (let c=0;c<colCount;c++){
        const raw = (row.cells[c] || "").trim();
        const num = raw ? parseNumeric(raw) : null;
        arr.push(num !== null ? num : raw);
      }
      // Trim fully-empty trailing columns for readability
      while (arr.length && arr[arr.length-1] === "") arr.pop();
      return arr;
    });

    const ws = XLSX.utils.aoa_to_sheet(aoa);
    // Auto-size columns based on the longest stringified value per column.
    const widths = [];
    for (const row of aoa){
      row.forEach((cell,ci)=>{
        const len = String(cell ?? "").length;
        widths[ci] = Math.max(widths[ci]||8, Math.min(40, len+2));
      });
    }
    ws['!cols'] = widths.map(w=>({ wch: w }));

    XLSX.utils.book_append_sheet(wb, ws, `Page ${pnum}`.slice(0,31));
    sheetsAdded++;
  }

  if (sheetsAdded === 0) throw new Error("No extractable text was found in this PDF (it may be a scanned image — try OCR PDF first).");

  const wbBytes = XLSX.write(wb, { bookType:"xlsx", type:"array" });
  downloadBlob(new Blob([wbBytes],{type:"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"}), s.files[0].name.replace(/\.pdf$/i,"") + ".xlsx");
  setStatus("success", `Extracted text into ${sheetsAdded} sheet${sheetsAdded!==1?'s':''} (one per page). Download started.`);
}
    renderSidebar();
    renderMain();

    return () => {
      // The original toolkit is intentionally DOM-driven for file-processing UI.
      // Removing the mounted DOM is sufficient to release the event handlers and
      // browser-created object URLs on navigation/reload.
    };
  }, []);

  return (
    <div className="app">
      <nav className="sidebar" id="sidebar" aria-label="PDF tools" />
      <main className="main" id="main" />
    </div>
  );
}
