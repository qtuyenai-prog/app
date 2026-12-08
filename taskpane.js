/* QR Drive – Word add-in (Office.js)
   1) Tạo mã QR từ đường dẫn (Google Drive...) + ghi chú, chèn vào Word
   2) Quét mã QR / đường dẫn trong vùng chọn hoặc cả tài liệu -> chọn, copy, mở, chèn */
"use strict";

const CM = 28.3465;               // 1 cm = 28.3465 pt
const $ = (id) => document.getElementById(id);
let lastResults = [];

/* ---------------- tiện ích ---------------- */
function msg(id, text, ok = true) {
  const el = $(id);
  el.textContent = text;
  el.className = "msg " + (ok ? "ok" : "err");
}
function esc(s) {
  return String(s).replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
}
function normUrl(u) {
  u = (u || "").trim();
  if (u && !/^[a-z]+:\/\//i.test(u) && /^[\w.-]+\.[a-z]{2,}/i.test(u)) u = "https://" + u;
  return u;
}
function driveInfo(u) {
  if (!/drive\.google\.com|docs\.google\.com/i.test(u)) return "";
  const m = u.match(/\/d\/([\w-]{15,})/) || u.match(/[?&]id=([\w-]{15,})/) || u.match(/\/folders\/([\w-]{15,})/);
  const kind = /\/folders\//.test(u) ? "Thư mục" : "File";
  return (m ? `${kind} Drive – ID: ${m[1]}. ` : "") +
    "Nhớ đặt chia sẻ “Bất kỳ ai có đường liên kết” để người quét mở được.";
}

/* ---------------- tạo QR ---------------- */
function makeQR(text) {
  // qrcode-generator: typeNumber 0 = tự chọn; mức sửa lỗi M
  if (qrcode.stringToBytesFuncs && qrcode.stringToBytesFuncs["UTF-8"]) qrcode.stringToBytes = qrcode.stringToBytesFuncs["UTF-8"];
  const q = qrcode(0, "M");
  q.addData(text, "Byte");
  q.make();
  return q;
}
function qrCanvas(text, px = 10, margin = 4) {
  const q = makeQR(text);
  const n = q.getModuleCount();
  const W = (n + margin * 2) * px;
  const cv = document.createElement("canvas");
  cv.width = cv.height = W;
  const g = cv.getContext("2d");
  g.fillStyle = "#fff"; g.fillRect(0, 0, W, W);
  g.fillStyle = "#000";
  for (let r = 0; r < n; r++)
    for (let c = 0; c < n; c++)
      if (q.isDark(r, c)) g.fillRect((c + margin) * px, (r + margin) * px, px, px);
  return cv;
}
const pngB64 = (text) => qrCanvas(text).toDataURL("image/png").split(",")[1];

function setMeta(pic, url, note, o) {
  pic.width = pic.height = o.cm * CM;
  pic.altTextTitle = "QR" + (note ? ": " + note.slice(0, 200) : "");
  pic.altTextDescription = url + (note ? "\n" + note : "");
  if (o.hl) pic.hyperlink = url;
}
function fmtNote(p, o) {
  p.font.size = o.fs;
  p.font.italic = o.italic;
  p.alignment = o.align;
  p.spaceBefore = 0; p.spaceAfter = 4;
}

async function insertOne() {
  const url = normUrl($("url").value);
  const note = $("note").value.trim();
  if (!url) return msg("msg1", "Chưa nhập đường dẫn.", false);
  const o = {
    cm: parseFloat($("size").value) || 3, pos: $("pos").value, align: $("align").value,
    fs: parseFloat($("fs").value) || 11, italic: $("italic").checked,
    showLink: $("showLink").checked, hl: $("hl").checked,
  };
  const b64 = pngB64(url);
  try {
    await Word.run(async (ctx) => {
      const cur = ctx.document.getSelection().paragraphs.getFirst();
      cur.load("text");
      await ctx.sync();
      const empty = cur.text.trim() === "";

      if (o.pos === "right") {
        const t = cur.insertTable(1, 2, "After", [["", ""]]);
        t.getBorder("All").type = "None";
        const c0 = t.getCell(0, 0), c1 = t.getCell(0, 1);
        c0.columnWidth = o.cm * CM + 12;
        c0.verticalAlignment = c1.verticalAlignment = "Center";
        const pic = c0.body.insertInlinePictureFromBase64(b64, "Start");
        setMeta(pic, url, note, o);
        const p = c1.body.paragraphs.getFirst();
        p.insertText(note || "", "Start");
        fmtNote(p, o); p.alignment = "Left";
        if (o.showLink) {
          const lp = p.insertParagraph(url, "After");
          lp.font.size = 8; lp.font.italic = false; lp.alignment = "Left";
          lp.getRange("Whole").hyperlink = url;
        }
        if (empty) cur.delete();
      } else {
        const host = empty ? cur : cur.insertParagraph("", "After");
        const pic = host.insertInlinePictureFromBase64(b64, "Start");
        setMeta(pic, url, note, o);
        host.alignment = o.align;
        host.spaceAfter = 2;
        let last = host;
        if (note) {
          const np = host.insertParagraph(note, o.pos === "above" ? "Before" : "After");
          fmtNote(np, o);
          if (o.pos !== "above") last = np;
        }
        if (o.showLink) {
          const lp = last.insertParagraph(url, "After");
          lp.font.size = 8; lp.font.italic = false; lp.alignment = o.align;
          lp.getRange("Whole").hyperlink = url;
        }
      }
      await ctx.sync();
    });
    msg("msg1", "Đã chèn mã QR.");
  } catch (e) {
    msg("msg1", "Lỗi: " + e.message, false);
  }
}

async function insertBatch() {
  const lines = $("batch").value.split(/\r?\n/).map((s) => s.trim()).filter(Boolean);
  const items = lines.map((l) => {
    const i = l.indexOf("|");
    return i < 0 ? { url: normUrl(l), note: "" } : { url: normUrl(l.slice(0, i)), note: l.slice(i + 1).trim() };
  }).filter((x) => x.url);
  if (!items.length) return msg("msg2", "Chưa có dòng hợp lệ.", false);
  const cols = Math.max(1, Math.min(6, parseInt($("cols").value) || 3));
  const rows = Math.ceil(items.length / cols);
  const o = { cm: parseFloat($("bsize").value) || 3, fs: 10, italic: true, align: "Centered", hl: true };
  try {
    await Word.run(async (ctx) => {
      const cur = ctx.document.getSelection().paragraphs.getFirst();
      const vals = Array.from({ length: rows }, () => Array(cols).fill(""));
      const t = cur.insertTable(rows, cols, "After", vals);
      t.getBorder("All").type = $("bborder").checked ? "Single" : "None";
      t.horizontalAlignment = "Centered";
      items.forEach((it, k) => {
        const cell = t.getCell(Math.floor(k / cols), k % cols);
        cell.horizontalAlignment = "Centered";
        cell.verticalAlignment = "Top";
        const pic = cell.body.insertInlinePictureFromBase64(pngB64(it.url), "Start");
        setMeta(pic, it.url, it.note, o);
        if (it.note) fmtNote(cell.body.insertParagraph(it.note, "End"), o);
      });
      await ctx.sync();
    });
    msg("msg2", `Đã chèn ${items.length} mã QR (${rows}×${cols}).`);
  } catch (e) {
    msg("msg2", "Lỗi: " + e.message, false);
  }
}

/* ---------------- đọc QR ---------------- */
function loadImg(src) {
  return new Promise((res, rej) => {
    const im = new Image();
    im.onload = () => res(im);
    im.onerror = () => rej(new Error("Không đọc được ảnh"));
    im.src = src;
  });
}
async function decodeSrc(src) {
  const im = await loadImg(src);
  const w0 = im.naturalWidth, h0 = im.naturalHeight;
  // thử nhiều tỉ lệ: ảnh nhỏ thì phóng to, ảnh lớn thì thu nhỏ
  const targets = [Math.max(w0, h0), 800, 1200, 500, 300];
  for (const T of targets) {
    const k = T / Math.max(w0, h0);
    const w = Math.round(w0 * k), h = Math.round(h0 * k);
    if (w < 21 || w > 2500) continue;
    const cv = document.createElement("canvas");
    cv.width = w; cv.height = h;
    const g = cv.getContext("2d");
    g.fillStyle = "#fff"; g.fillRect(0, 0, w, h);
    g.imageSmoothingEnabled = k < 1;
    g.drawImage(im, 0, 0, w, h);
    const d = g.getImageData(0, 0, w, h);
    const r = jsQR(d.data, w, h, { inversionAttempts: "attemptBoth" });
    if (r && r.data) return r.data;
  }
  return null;
}
function mimeOf(b64) {
  if (b64.startsWith("/9j/")) return "image/jpeg";
  if (b64.startsWith("R0lG")) return "image/gif";
  if (b64.startsWith("Qk")) return "image/bmp";
  return "image/png";
}
const URL_RE = /(https?:\/\/|www\.)[^\s<>"'“”‘’]+/gi;
const trimUrl = (u) => u.replace(/[.,;:!?)\]}>]+$/, "");

async function scan(scope) {
  $("results").innerHTML = "";
  $("allBar").style.display = "none";
  msg("msg3", "Đang quét...");
  try {
    const out = [];
    await Word.run(async (ctx) => {
      const rng = scope === "sel" ? ctx.document.getSelection() : ctx.document.body.getRange("Whole");
      const pics = rng.inlinePictures;
      pics.load("items/altTextDescription,items/altTextTitle,items/hyperlink");
      const links = rng.getHyperlinkRanges();
      links.load("items/hyperlink,items/text");
      rng.load("text");
      await ctx.sync();
      const srcs = pics.items.map((p) => p.getBase64ImageSrc());
      await ctx.sync();

      for (let i = 0; i < pics.items.length; i++) {
        const p = pics.items[i];
        let data = null;
        try { data = await decodeSrc(`data:${mimeOf(srcs[i].value)};base64,${srcs[i].value}`); } catch (e) { /* bỏ qua */ }
        const alt = (p.altTextDescription || "").split(/\r?\n/);
        const note = alt.length > 1 ? alt.slice(1).join(" ") : (p.altTextTitle || "").replace(/^QR:?\s*/, "");
        if (data) out.push({ kind: "qr", url: data, note, idx: i, scope });
        else if (/^https?:\/\//.test(alt[0])) out.push({ kind: "qr", url: alt[0], note: note + " (lấy từ alt text – ảnh không giải mã được)", idx: i, scope });
        else if (p.hyperlink) out.push({ kind: "qr", url: p.hyperlink, note: "(hyperlink của ảnh)", idx: i, scope });
      }
      const seen = new Set(out.map((x) => x.url));
      links.items.forEach((l, i) => {
        if (l.hyperlink && !seen.has(l.hyperlink)) {
          seen.add(l.hyperlink);
          out.push({ kind: "link", url: l.hyperlink, note: l.text !== l.hyperlink ? l.text : "", idx: i, scope });
        }
      });
      (rng.text.match(URL_RE) || []).map(trimUrl).forEach((u) => {
        const full = /^www\./i.test(u) ? "https://" + u : u;
        if (!seen.has(full) && !seen.has(u)) { seen.add(full); out.push({ kind: "text", url: full, raw: u, note: "", scope }); }
      });
    });
    lastResults = out;
    render(out);
    msg("msg3", out.length ? `Tìm thấy ${out.length} đường dẫn.` : "Không tìm thấy mã QR hay đường dẫn nào.", !!out.length);
  } catch (e) {
    msg("msg3", "Lỗi: " + e.message, false);
  }
}

async function decodeFiles(files) {
  const out = [];
  for (const f of files) {
    if (!f.type.startsWith("image/")) continue;
    const src = await new Promise((r) => { const fr = new FileReader(); fr.onload = () => r(fr.result); fr.readAsDataURL(f); });
    const data = await decodeSrc(src).catch(() => null);
    out.push(data ? { kind: "qr", url: data, note: f.name || "ảnh dán" } : null);
  }
  const ok = out.filter(Boolean);
  lastResults = ok.concat(lastResults);
  render(lastResults);
  msg("msg3", ok.length ? `Đọc được ${ok.length}/${out.length} ảnh.` : "Không nhận ra mã QR trong ảnh.", !!ok.length);
}

function render(list) {
  const LBL = { qr: ["QR", ""], link: ["Hyperlink", "lk"], text: ["Link chữ", "lk"] };
  $("results").innerHTML = list.map((r, k) => `
    <div class="item">
      <span class="tag ${LBL[r.kind][1]}">${LBL[r.kind][0]}</span>${r.note ? `<span class="note">${esc(r.note)}</span>` : ""}
      <div class="url">${esc(r.url)}</div>
      <button class="btn sm" data-a="copy" data-k="${k}">Copy</button>
      <button class="btn sec sm" data-a="open" data-k="${k}">Mở</button>
      ${r.scope ? `<button class="btn sec sm" data-a="sel" data-k="${k}">Chọn trong Word</button>` : ""}
      <button class="btn sec sm" data-a="ins" data-k="${k}">Chèn link</button>
    </div>`).join("");
  $("allBar").style.display = list.length > 1 ? "block" : "none";
}

/* ---------------- hành động trên kết quả ---------------- */
async function copyText(t) {
  try { await navigator.clipboard.writeText(t); return true; } catch (e) { /* fallback */ }
  const ta = document.createElement("textarea");
  ta.value = t; ta.style.position = "fixed"; ta.style.opacity = "0";
  document.body.appendChild(ta); ta.select();
  const ok = document.execCommand("copy");
  ta.remove();
  return ok;
}
function openUrl(u) {
  try { Office.context.ui.openBrowserWindow(u); } catch (e) { window.open(u, "_blank"); }
}
async function selectInDoc(r) {
  await Word.run(async (ctx) => {
    const rng = r.scope === "sel" ? ctx.document.getSelection() : ctx.document.body.getRange("Whole");
    if (r.kind === "qr") {
      const pics = rng.inlinePictures; pics.load("items"); await ctx.sync();
      if (pics.items[r.idx]) pics.items[r.idx].select();
    } else if (r.kind === "link") {
      const ls = rng.getHyperlinkRanges(); ls.load("items"); await ctx.sync();
      if (ls.items[r.idx]) ls.items[r.idx].select();
    } else {
      const f = ctx.document.body.search((r.raw || r.url).slice(0, 250), { matchCase: true });
      f.load("items"); await ctx.sync();
      if (f.items.length) f.items[0].select();
    }
    await ctx.sync();
  });
}
async function insertLink(u) {
  await Word.run(async (ctx) => {
    const r = ctx.document.getSelection().insertText(u, "After");
    r.hyperlink = u;
    await ctx.sync();
  });
}

/* ---------------- khởi tạo ---------------- */
function updatePreview() {
  const u = normUrl($("url").value);
  $("urlInfo").textContent = driveInfo(u);
  const pv = $("preview");
  pv.innerHTML = "";
  if (!u) return;
  const cv = qrCanvas(u, 4);
  pv.appendChild(cv);
  const n = $("note").value.trim();
  if (n) { const d = document.createElement("div"); d.className = "hint"; d.textContent = n; pv.appendChild(d); }
}

Office.onReady(() => {
  document.querySelectorAll(".tabs button").forEach((b) => (b.onclick = () => {
    document.querySelectorAll(".tabs button,.pane").forEach((x) => x.classList.remove("on"));
    b.classList.add("on"); $(b.dataset.t).classList.add("on");
  }));
  $("url").oninput = updatePreview;
  $("note").oninput = updatePreview;
  $("btnInsert").onclick = insertOne;
  $("btnCopyImg").onclick = () => {
    const u = normUrl($("url").value); if (!u) return;
    const a = document.createElement("a");
    a.href = qrCanvas(u).toDataURL("image/png");
    a.download = "QR.png"; a.click();
  };
  $("btnBatch").onclick = insertBatch;
  $("btnScanSel").onclick = () => scan("sel");
  $("btnScanAll").onclick = () => scan("all");
  $("pick").onclick = (e) => { e.preventDefault(); $("file").click(); };
  $("file").onchange = (e) => decodeFiles([...e.target.files]);
  document.addEventListener("paste", (e) => {
    const fs = [...(e.clipboardData?.items || [])].filter((i) => i.type.startsWith("image/")).map((i) => i.getAsFile());
    if (fs.length) { e.preventDefault(); $("doc").classList.contains("on") || document.querySelector('[data-t="doc"]').click(); decodeFiles(fs); }
  });
  $("results").onclick = async (e) => {
    const b = e.target.closest("button"); if (!b) return;
    const r = lastResults[+b.dataset.k];
    try {
      if (b.dataset.a === "copy") msg("msg3", (await copyText(r.url)) ? "Đã copy: " + r.url : "Không copy được – hãy bôi đen link và Ctrl+C.", true);
      if (b.dataset.a === "open") openUrl(r.url);
      if (b.dataset.a === "sel") await selectInDoc(r);
      if (b.dataset.a === "ins") { await insertLink(r.url); msg("msg3", "Đã chèn link vào vị trí con trỏ."); }
    } catch (err) { msg("msg3", "Lỗi: " + err.message, false); }
  };
  $("btnCopyAll").onclick = async () => {
    const t = lastResults.map((r) => (r.note ? r.note + "\t" : "") + r.url).join("\n");
    msg("msg3", (await copyText(t)) ? `Đã copy ${lastResults.length} link.` : "Không copy được.", true);
  };
});
