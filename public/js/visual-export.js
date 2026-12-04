// ══════════ أدوات مساعدة عامة (Escaping, Toast, Download, ZIP Store) ══════════
function esc(str) {
  return String(str ?? "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#39;");
}

function _xmlEsc(str) {
  return String(str ?? "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&apos;");
}

function _htmlToLines(html) {
  const div = document.createElement("div");
  div.innerHTML = html || "";
  const items = Array.from(div.querySelectorAll("li, p, h3, h4"));
  if (items.length) {
    return items
      .map((el) => el.textContent.replace(/\s+/g, " ").trim())
      .filter(Boolean);
  }
  return (div.textContent || "")
    .split(/\n+/)
    .map((s) => s.trim())
    .filter(Boolean);
}

function showToast(msg, type = "ok", duration = 3200) {
  let box = document.getElementById("appToast");
  if (!box) {
    box = document.createElement("div");
    box.id = "appToast";
    box.className = "toast-banner";
    document.body.appendChild(box);
  }
  box.textContent = msg;
  box.dataset.type = type;
  box.classList.add("visible");
  clearTimeout(box._hideTimer);
  box._hideTimer = setTimeout(() => box.classList.remove("visible"), duration);
}

function triggerBlobDownload(blob, filename) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

// ══════════ بناء ملف ZIP غير مضغوط (Store) متوافق مع PowerPoint (.pptx) ══════════
const _CRC_TABLE = (() => {
  const table = new Uint32Array(256);
  for (let i = 0; i < 256; i++) {
    let c = i;
    for (let k = 0; k < 8; k++) {
      c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    }
    table[i] = c >>> 0;
  }
  return table;
})();

function _crc32(bytes) {
  let crc = 0xffffffff;
  for (let i = 0; i < bytes.length; i++) {
    crc = _CRC_TABLE[(crc ^ bytes[i]) & 0xff] ^ (crc >>> 8);
  }
  return (crc ^ 0xffffffff) >>> 0;
}

function _buildZipStore(entries) {
  const encoder = new TextEncoder();
  const localParts = [];
  const centralParts = [];
  let offset = 0;

  for (const entry of entries) {
    const nameBytes = encoder.encode(entry.name);
    const dataBytes =
      entry.data instanceof Uint8Array
        ? entry.data
        : encoder.encode(String(entry.data ?? ""));
    const crc = _crc32(dataBytes);
    const size = dataBytes.length;

    const localHeader = new Uint8Array(30 + nameBytes.length);
    const lv = new DataView(localHeader.buffer);
    lv.setUint32(0, 0x04034b50, true);
    lv.setUint16(4, 20, true);
    lv.setUint16(6, 0x0800, true); // UTF-8
    lv.setUint16(8, 0, true); // Store
    lv.setUint16(10, 0, true);
    lv.setUint16(12, 0, true);
    lv.setUint32(14, crc, true);
    lv.setUint32(18, size, true);
    lv.setUint32(22, size, true);
    lv.setUint16(26, nameBytes.length, true);
    lv.setUint16(28, 0, true);
    localHeader.set(nameBytes, 30);

    localParts.push(localHeader, dataBytes);

    const centralHeader = new Uint8Array(46 + nameBytes.length);
    const cv = new DataView(centralHeader.buffer);
    cv.setUint32(0, 0x02014b50, true);
    cv.setUint16(4, 20, true);
    cv.setUint16(6, 20, true);
    cv.setUint16(8, 0x0800, true);
    cv.setUint16(10, 0, true);
    cv.setUint16(12, 0, true);
    cv.setUint16(14, 0, true);
    cv.setUint32(16, crc, true);
    cv.setUint32(20, size, true);
    cv.setUint32(24, size, true);
    cv.setUint16(28, nameBytes.length, true);
    cv.setUint16(30, 0, true);
    cv.setUint16(32, 0, true);
    cv.setUint16(34, 0, true);
    cv.setUint16(36, 0, true);
    cv.setUint32(38, 0, true);
    cv.setUint32(42, offset, true);
    centralHeader.set(nameBytes, 46);

    centralParts.push(centralHeader);
    offset += localHeader.length + size;
  }

  let centralSize = 0;
  for (const part of centralParts) centralSize += part.length;

  const eocd = new Uint8Array(22);
  const ev = new DataView(eocd.buffer);
  ev.setUint32(0, 0x06054b50, true);
  ev.setUint16(4, 0, true);
  ev.setUint16(6, 0, true);
  ev.setUint16(8, entries.length, true);
  ev.setUint16(10, entries.length, true);
  ev.setUint32(12, centralSize, true);
  ev.setUint32(16, offset, true);
  ev.setUint16(20, 0, true);

  return new Blob([...localParts, ...centralParts, eocd], {
    type: "application/vnd.openxmlformats-officedocument.presentationml.presentation",
  });
}

// ══════════ 1. تحويل أي صورة أو مخطط SVG إلى Base64 JPEG/PNG متوافق مع Word و PowerPoint و PDF ══════════
function resolveAbsoluteUrl(src) {
  if (!src || src.startsWith("data:") || /^https?:\/\//i.test(src)) return src;
  try {
    return new URL(src, window.location.href).href;
  } catch (_) {
    return src;
  }
}

function rasterizeVisualToDataUrl(
  src,
  maxWidth = 680,
  mime = "image/jpeg",
  quality = 0.86
) {
  return new Promise((resolve) => {
    if (!src) {
      resolve(null);
      return;
    }
    if (
      src.startsWith("data:image/jpeg") ||
      src.startsWith("data:image/png")
    ) {
      resolve(src);
      return;
    }
    const absSrc = resolveAbsoluteUrl(src);
    const img = new Image();
    if (!absSrc.startsWith("data:") && !absSrc.startsWith("file:")) {
      img.crossOrigin = "anonymous";
    }
    img.onload = () => {
      try {
        let w = img.naturalWidth || img.width || 640;
        let h = img.naturalHeight || img.height || 360;
        if (w > maxWidth) {
          h = Math.round(h * (maxWidth / w));
          w = maxWidth;
        }
        const canvas = document.createElement("canvas");
        canvas.width = w;
        canvas.height = h;
        const ctx = canvas.getContext("2d");
        ctx.fillStyle = "#ffffff";
        ctx.fillRect(0, 0, w, h);
        ctx.drawImage(img, 0, 0, w, h);
        resolve(canvas.toDataURL(mime, quality));
      } catch (_) {
        resolve(absSrc);
      }
    };
    img.onerror = () => resolve(absSrc);
    img.src = absSrc;
  });
}

async function convertElementVisualsToDataUrls(rawHtml, maxWidth = 640) {
  const wrapper = document.createElement("div");
  wrapper.innerHTML = rawHtml || "";

  const svgs = Array.from(wrapper.querySelectorAll("svg"));
  for (const svg of svgs) {
    try {
      const xml = new XMLSerializer().serializeToString(svg);
      const svgB64 =
        "data:image/svg+xml;base64," +
        btoa(unescape(encodeURIComponent(xml)));
      const pngData = await rasterizeVisualToDataUrl(
        svgB64,
        maxWidth,
        "image/png",
        0.92
      );
      if (pngData && pngData.startsWith("data:")) {
        const imgEl = document.createElement("img");
        imgEl.src = pngData;
        imgEl.setAttribute("width", "480");
        imgEl.style.cssText =
          "width:480px;max-width:100%;height:auto;display:block;margin:8pt auto;";
        svg.replaceWith(imgEl);
      }
    } catch (_) {}
  }

  const imgs = Array.from(wrapper.querySelectorAll("img"));
  for (const imgEl of imgs) {
    const rawSrc = imgEl.getAttribute("src") || "";
    if (!rawSrc) continue;
    const dataUrl = await rasterizeVisualToDataUrl(
      rawSrc,
      maxWidth,
      "image/jpeg",
      0.85
    );
    if (dataUrl) imgEl.setAttribute("src", dataUrl);
    imgEl.setAttribute("width", "460");
    imgEl.removeAttribute("height");
    imgEl.style.cssText =
      "width:460px;max-width:100%;height:auto;display:block;margin:8pt auto;border-radius:8px;";
  }

  wrapper.querySelectorAll(".figure-box").forEach((fb) => {
    fb.style.cssText =
      "text-align:center;margin:12pt auto;padding:10pt;border:1pt solid #dce6ee;background:#fafcfd;page-break-inside:avoid;";
  });
  return wrapper.innerHTML;
}

// ══════════ 2. تصدير Word بصيغة MHTML (يُدمج الصور داخل الملف) ══════════
function buildMhtmlWordBlob(fullHtml, host = "mutamayiz.local") {
  const boundary = "----=_NextPart_Mutamayiz_2026";
  const attachments = [];
  let idx = 0;

  const htmlWithCidRefs = fullHtml.replace(
    /src="(data:image\/(png|jpeg|jpg|gif);base64,([^"]+))"/gi,
    (_, _full, ext, b64) => {
      idx++;
      const normExt = ext.toLowerCase() === "jpg" ? "jpeg" : ext.toLowerCase();
      const loc = `http://${host}/media/img_${idx}.${
        normExt === "jpeg" ? "jpg" : normExt
      }`;
      const wrappedB64 = b64.replace(/(.{76})/g, "$1\r\n");
      attachments.push(
        `--${boundary}\r\n` +
          `Content-Location: ${loc}\r\n` +
          `Content-Transfer-Encoding: base64\r\n` +
          `Content-Type: image/${normExt}\r\n\r\n` +
          `${wrappedB64}\r\n`
      );
      return `src="${loc}"`;
    }
  );

  const mhtml =
    `MIME-Version: 1.0\r\n` +
    `Content-Type: multipart/related; boundary="${boundary}"; type="text/html"\r\n\r\n` +
    `--${boundary}\r\n` +
    `Content-Type: text/html; charset="utf-8"\r\n` +
    `Content-Transfer-Encoding: 8bit\r\n\r\n` +
    `${htmlWithCidRefs}\r\n\r\n` +
    attachments.join("") +
    `--${boundary}--\r\n`;

  return new Blob(["\uFEFF" + mhtml], {
    type: "application/msword;charset=utf-8",
  });
}

function _dataUrlToBytes(dataUrl) {
  const m = String(dataUrl || "").match(
    /^data:image\/(png|jpeg|jpg);base64,(.+)$/i
  );
  if (!m) return null;
  const ext = m[1].toLowerCase() === "png" ? "png" : "jpg";
  const bin = atob(m[2]);
  const arr = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) arr[i] = bin.charCodeAt(i);
  return { ext, bytes: arr };
}

// ══════════ 3. استخراج النصوص من ملفات Word (.docx) محلياً في المتصفح ══════════
async function extractDocxText(arrayBuffer) {
  const bytes = new Uint8Array(arrayBuffer);
  const view = new DataView(arrayBuffer);
  let eocdPos = -1;
  const minPos = Math.max(0, bytes.length - 65557);
  for (let i = bytes.length - 22; i >= minPos; i--) {
    if (view.getUint32(i, true) === 0x06054b50) {
      eocdPos = i;
      break;
    }
  }
  if (eocdPos < 0) return "";
  const totalEntries = view.getUint16(eocdPos + 10, true);
  let cdPos = view.getUint32(eocdPos + 16, true);
  const decoder = new TextDecoder("utf-8");

  for (let n = 0; n < totalEntries && cdPos + 46 <= bytes.length; n++) {
    if (view.getUint32(cdPos, true) !== 0x02014b50) break;
    const compMethod = view.getUint16(cdPos + 10, true);
    const compSize = view.getUint32(cdPos + 20, true);
    const nameLen = view.getUint16(cdPos + 28, true);
    const extraLen = view.getUint16(cdPos + 30, true);
    const commentLen = view.getUint16(cdPos + 32, true);
    const localOff = view.getUint32(cdPos + 42, true);
    const entryName = decoder.decode(
      bytes.slice(cdPos + 46, cdPos + 46 + nameLen)
    );

    if (entryName === "word/document.xml") {
      const lhNameLen = view.getUint16(localOff + 26, true);
      const lhExtraLen = view.getUint16(localOff + 28, true);
      const dataStart = localOff + 30 + lhNameLen + lhExtraLen;
      const compBytes = bytes.slice(dataStart, dataStart + compSize);
      let xmlStr = "";
      if (compMethod === 0) {
        xmlStr = decoder.decode(compBytes);
      } else if (compMethod === 8 && typeof DecompressionStream !== "undefined") {
        const ds = new DecompressionStream("deflate-raw");
        const writer = ds.writable.getWriter();
        writer.write(compBytes);
        writer.close();
        const outBuf = await new Response(ds.readable).arrayBuffer();
        xmlStr = decoder.decode(outBuf);
      }
      if (xmlStr) {
        const doc = new DOMParser().parseFromString(xmlStr, "application/xml");
        const paras = Array.from(doc.getElementsByTagName("w:p"));
        if (paras.length) {
          return paras
            .map((p) =>
              Array.from(p.getElementsByTagName("w:t"))
                .map((t) => t.textContent)
                .join("")
            )
            .join("\n")
            .trim();
        }
        return (doc.documentElement.textContent || "").trim();
      }
      break;
    }
    cdPos += 46 + nameLen + extraLen + commentLen;
  }
  return "";
}

// ══════════ 4. دوال التصدير (Word / PDF / PowerPoint) ══════════
async function exportResearchWordDoc(research) {
  if (!research) return;
  showToast("⏳ جاري تجهيز ملف Word وتضمين الصور والمخططات...", "ok", 2500);
  const dir = research.isLtr ? "ltr" : "rtl";
  const lang = research.lang || "ar";
  const fontFam = research.isLtr
    ? "'Times New Roman', Georgia, serif"
    : "'Simplified Arabic', 'Traditional Arabic', serif";

  const frontPages = research.pages.filter((p) => p.pageNum == null);
  const numberedPages = research.pages.filter((p) => p.pageNum != null);

  const frontHtmlParts = [];
  for (let i = 0; i < frontPages.length; i++) {
    const p = frontPages[i];
    const clean = await convertElementVisualsToDataUrls(p.html, 640);
    frontHtmlParts.push(
      `<div style="page-break-after:${
        i < frontPages.length - 1 ? "always" : "avoid"
      };padding:16px;border:${p.isCover ? "3pt double #1c3144" : "none"}">${clean}</div>`
    );
  }

  const bodyHtmlParts = [];
  for (let i = 0; i < numberedPages.length; i++) {
    const p = numberedPages[i];
    const clean = await convertElementVisualsToDataUrls(p.html, 640);
    bodyHtmlParts.push(
      `<div style="page-break-after:${
        i < numberedPages.length - 1 ? "always" : "avoid"
      };padding:8px 4px;">${clean}<p style="text-align:center;color:#333;font-size:12pt;font-weight:bold;margin-top:14pt;border-top:0.5pt solid #ddd;padding-top:6pt">${p.pageNum}</p></div>`
    );
  }

  const docHtml = `<html xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:w="urn:schemas-microsoft-com:office:word" lang="${lang}" dir="${dir}">
  <head><meta charset="UTF-8"><title>${esc(research.topic)}</title>
  <style>
    @page WordSection1 { size: 21cm 29.7cm; margin: 2cm; }
    @page WordSection2 { size: 21cm 29.7cm; margin: 2cm; mso-page-numbers: 1; }
    div.WordSection1 { page: WordSection1; }
    div.WordSection2 { page: WordSection2; }
    body { font-family:${fontFam}; mso-bidi-font-family:${fontFam}; font-size:14pt; direction:${dir}; line-height:1.85; color:#1e293b; }
    h2, h3 { color:#1565c0; font-family:${fontFam}; font-size:18pt; }
    h4 { color:#1e293b; font-family:${fontFam}; font-size:15pt; }
    p, li { font-family:${fontFam}; font-size:14pt; text-align:justify; }
  </style></head><body>
    ${
      frontHtmlParts.length
        ? `<div class="WordSection1">${frontHtmlParts.join(
            ""
          )}</div><br clear="all" style="mso-special-character:section-break;page-break-before:always" />`
        : ""
    }
    <div class="WordSection2">${bodyHtmlParts.join("")}</div>
  </body></html>`;

  const blob = buildMhtmlWordBlob(docHtml, "mutamayiz.local");
  triggerBlobDownload(blob, `${research.topic.replace(/\s+/g, "_")}_بحث.doc`);
  showToast("✅ تم تحميل ملف Word بالصور والمخططات المدمجة!", "ok");
}

async function exportSummaryWordDoc(summary) {
  if (!summary) return;
  showToast("⏳ جاري تجهيز ملف Word للملخص وتضمين الصور...", "ok", 2500);
  const isLtr = !!summary.isLtr;
  const dir = isLtr ? "ltr" : "rtl";
  const lang = summary.lang || "ar";
  const fontFam = isLtr
    ? "'Times New Roman', Georgia, serif"
    : "'Simplified Arabic', 'Traditional Arabic', serif";
  const pagesHtml = [];
  for (let i = 0; i < summary.pages.length; i++) {
    const clean = await convertElementVisualsToDataUrls(summary.pages[i], 640);
    pagesHtml.push(
      `<div style="page-break-after:${
        i < summary.pages.length - 1 ? "always" : "avoid"
      };padding:8px;">${clean}<p style="text-align:center;color:#333;font-size:12pt;font-weight:bold;margin-top:14pt;border-top:0.5pt solid #ddd;padding-top:6pt">${
        i + 1
      }</p></div>`
    );
  }
  const docHtml = `<html xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:w="urn:schemas-microsoft-com:office:word" lang="${lang}" dir="${dir}">
  <head><meta charset="UTF-8"><title>${esc(summary.lessonTitle)}</title>
  <style>
    @page WordSection1 { size: 21cm 29.7cm; margin: 2cm; mso-page-numbers: 1; }
    div.WordSection1 { page: WordSection1; }
    body { font-family:${fontFam}; mso-bidi-font-family:${fontFam}; font-size:14pt; direction:${dir}; line-height:1.85; color:#1e293b; }
    h3, h4 { color:#0B1F3A; font-family:${fontFam}; }
    table { width:100%; border-collapse:collapse; }
  </style></head><body><div class="WordSection1">${pagesHtml.join("")}</div></body></html>`;

  const blob = buildMhtmlWordBlob(docHtml, "mutamayiz.local");
  triggerBlobDownload(
    blob,
    `${summary.lessonTitle.replace(/\s+/g, "_")}_ملخص.doc`
  );
  showToast("✅ تم تحميل ملخص الدرس بـ Word مع الصور والمخططات!", "ok");
}

async function exportSummaryPDFDoc(summary) {
  if (!summary) return;
  const isLtr = !!summary.isLtr;
  const dir = isLtr ? "ltr" : "rtl";
  const fontFam = isLtr
    ? "'Times New Roman', Georgia, serif"
    : "'Simplified Arabic', 'Traditional Arabic', serif";
  const resolvedPages = [];
  for (const pHtml of summary.pages) {
    resolvedPages.push(await convertElementVisualsToDataUrls(pHtml, 680));
  }
  const w = window.open("", "_blank");
  if (!w) {
    showToast(
      "تم تفعيل الطباعة المباشرة (النوافذ المنبثقة محجوبة في المتصفح).",
      "warn"
    );
    window.print();
    return;
  }
  w.document.write(
    `<!DOCTYPE html><html lang="${
      summary.lang || "ar"
    }" dir="${dir}"><head><meta charset="UTF-8"><title>${esc(
      summary.lessonTitle
    )}</title>
  <style>
    @page { size: A4; margin: 15mm; }
    body { font-family: ${fontFam}; font-size: 14pt; line-height: 1.85; color: #1e293b; direction: ${dir}; }
    .pg { page-break-after: always; padding: 10px; }
    .pg:last-child { page-break-after: auto; }
    h3, h4 { color: #1565c0; }
    .figure-box { text-align: center; margin: 14px 0; page-break-inside: avoid; }
    .exam-box { background: #fffbeb; border: 1.5px solid #f59e0b; border-radius: 10px; padding: 12px; margin: 10px 0; }
    .answer-box { background: #f0fdf4; border: 1px solid #86efac; border-radius: 10px; padding: 12px; margin: 10px 0; }
    .page-footer { text-align: center; border-top: 1px solid #ddd; padding-top: 6px; margin-top: 16px; font-weight: bold; }
  </style></head><body>${resolvedPages
    .map(
      (p, i) =>
        `<div class="pg">${p}<div class="page-footer">${i + 1}</div></div>`
    )
    .join("")}
  <script>window.onload=function(){setTimeout(function(){window.print();},300);}<\/script></body></html>`
  );
  w.document.close();
}

async function exportResearchPPTDoc(research, slidesData) {
  if (!research) return;
  showToast("⏳ جاري بناء عرض PowerPoint وتضمين الصور...", "ok", 2500);
  const slides =
    slidesData && slidesData.length
      ? slidesData
      : [{ title: research.topic, body: `<p>${esc(research.level)}</p>` }];
  const rtlAttr = research.isLtr ? "0" : "1";
  const alignAttr = research.isLtr ? "l" : "r";
  const entries = [];
  const mediaFiles = [];

  const preparedSlides = [];
  for (let i = 0; i < slides.length; i++) {
    const s = slides[i];
    const lines = _htmlToLines(s.body).slice(0, 9);
    const enrichedHtml = await convertElementVisualsToDataUrls(s.body, 600);
    const tmp = document.createElement("div");
    tmp.innerHTML = enrichedHtml;
    const firstImg = tmp.querySelector("img");
    let mediaRef = null;
    if (firstImg && firstImg.src.startsWith("data:image/")) {
      const parsed = _dataUrlToBytes(firstImg.src);
      if (parsed) {
        const mediaName = `image${mediaFiles.length + 1}.${parsed.ext}`;
        mediaFiles.push({ name: `ppt/media/${mediaName}`, bytes: parsed.bytes });
        mediaRef = mediaName;
      }
    }
    preparedSlides.push({ title: s.title, lines, mediaRef });
  }

  const slideOverrides = preparedSlides
    .map(
      (_, i) =>
        `<Override PartName="/ppt/slides/slide${
          i + 1
        }.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>`
    )
    .join("");

  entries.push({
    name: "[Content_Types].xml",
    data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Default Extension="jpg" ContentType="image/jpeg"/><Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/><Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/><Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>${slideOverrides}</Types>`,
  });
  entries.push({
    name: "_rels/.rels",
    data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/></Relationships>`,
  });
  const sldIdList = preparedSlides
    .map((_, i) => `<p:sldId id="${256 + i}" r:id="rId${i + 2}"/>`)
    .join("");
  const presRels = preparedSlides
    .map(
      (_, i) =>
        `<Relationship Id="rId${
          i + 2
        }" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide${
          i + 1
        }.xml"/>`
    )
    .join("");
  entries.push({
    name: "ppt/presentation.xml",
    data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst><p:sldIdLst>${sldIdList}</p:sldIdLst><p:sldSz cx="9144000" cy="6858000" type="screen4x3"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>`,
  });
  entries.push({
    name: "ppt/_rels/presentation.xml.rels",
    data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>${presRels}</Relationships>`,
  });
  entries.push({
    name: "ppt/slideMasters/slideMaster1.xml",
    data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld><p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/><p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst></p:sldMaster>`,
  });
  entries.push({
    name: "ppt/slideMasters/_rels/slideMaster1.xml.rels",
    data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/></Relationships>`,
  });
  entries.push({
    name: "ppt/slideLayouts/slideLayout1.xml",
    data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="blank"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld></p:sldLayout>`,
  });
  entries.push({
    name: "ppt/slideLayouts/_rels/slideLayout1.xml.rels",
    data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/></Relationships>`,
  });

  mediaFiles.forEach((mf) => entries.push({ name: mf.name, data: mf.bytes }));

  preparedSlides.forEach((s, i) => {
    const hasImg = !!s.mediaRef;
    const textX = hasImg ? (research.isLtr ? 457200 : 4300000) : 457200;
    const textW = hasImg ? 4380000 : 8229600;
    const picX = research.isLtr ? 5000000 : 457200;

    const bodyParas = (s.lines.length ? s.lines : [research.level])
      .map(
        (ln) =>
          `<a:p><a:pPr algn="${alignAttr}" rtl="${rtlAttr}"/><a:r><a:rPr lang="ar-DZ" sz="${
            hasImg ? "1600" : "1800"
          }"/><a:t>${_xmlEsc(ln)}</a:t></a:r></a:p>`
      )
      .join("");

    const picXml = hasImg
      ? `<p:pic><p:nvPicPr><p:cNvPr id="4" name="Picture"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="rId2"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr><a:xfrm><a:off x="${picX}" y="1650000"/><a:ext cx="3650000" cy="2750000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>`
      : "";

    entries.push({
      name: `ppt/slides/slide${i + 1}.xml`,
      data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/><p:sp><p:nvSpPr><p:cNvPr id="2" name="Title"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="457200" y="365760"/><a:ext cx="8229600" cy="914400"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="0B1F3A"/></a:solidFill></p:spPr><p:txBody><a:bodyPr anchor="ctr"/><a:lstStyle/><a:p><a:pPr algn="ctr" rtl="${rtlAttr}"/><a:r><a:rPr lang="ar-DZ" sz="2400" b="1"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:rPr><a:t>${_xmlEsc(
        s.title
      )}</a:t></a:r></a:p></p:txBody></p:sp><p:sp><p:nvSpPr><p:cNvPr id="3" name="Body"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${textX}" y="1463040"/><a:ext cx="${textW}" cy="4900000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr wrap="square"/><a:lstStyle/>${bodyParas}</p:txBody></p:sp>${picXml}</p:spTree></p:cSld></p:sld>`,
    });

    const imgRel = hasImg
      ? `<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/${s.mediaRef}"/>`
      : "";
    entries.push({
      name: `ppt/slides/_rels/slide${i + 1}.xml.rels`,
      data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>${imgRel}</Relationships>`,
    });
  });

  const blob = _buildZipStore(entries);
  triggerBlobDownload(
    blob,
    `${research.topic.replace(/\s+/g, "_")}_عرض.pptx`
  );
  showToast("✅ تم تصدير عرض PowerPoint (.pptx) بالصور والمخططات المدمجة!", "ok");
}

async function downloadExamWordDoc(examHtml, fileName = "امتحان_طريق_النجاح.doc") {
  const cleanHtml = await convertElementVisualsToDataUrls(examHtml, 640);
  const blob = buildMhtmlWordBlob(cleanHtml, "tariqnajah.local");
  triggerBlobDownload(blob, fileName);
  showToast("✅ تم تحميل ملف الامتحان بصيغة Word!", "ok");
}
