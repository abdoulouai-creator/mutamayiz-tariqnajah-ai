// ══════════ الحالة المشتركة للتطبيقات الأربعة ══════════
let currentExam = null;
let currentSummary = null;
let currentResearch = null;
let slidesData = [];

// ══════════ التنقل بين التبويبات ودعم الروابط المباشرة (?app=...) ══════════
const APP_TAB_MAP = {
  exams: "tab-exams",
  summaries: "tab-summaries",
  research: "tab-research",
  updater: "tab-updater",
};

function activateTab(tabId) {
  const buttons = document.querySelectorAll(".tab-btn");
  const panels = document.querySelectorAll(".panel");
  if (!buttons.length || !panels.length) return;
  buttons.forEach((b) => b.classList.toggle("active", b.dataset.tab === tabId));
  panels.forEach((p) => p.classList.toggle("active", p.id === tabId));
}

function initTabs() {
  const buttons = document.querySelectorAll(".tab-btn");
  buttons.forEach((btn) => {
    btn.addEventListener("click", () => {
      const target = btn.dataset.tab;
      activateTab(target);
      const appName = Object.keys(APP_TAB_MAP).find((k) => APP_TAB_MAP[k] === target);
      if (appName && window.history?.replaceState) {
        const url = new URL(window.location.href);
        url.searchParams.set("app", appName);
        window.history.replaceState({}, "", url.toString());
      }
    });
  });

  const params = new URLSearchParams(window.location.search);
  const appParam = params.get("app");
  if (appParam && APP_TAB_MAP[appParam]) {
    activateTab(APP_TAB_MAP[appParam]);
  }
}

// ══════════ 1. تطبيق الامتحانات (TariqNajah) ══════════
async function handleExamDocxUpload(e) {
  const file = e.target.files?.[0];
  if (!file) return;
  showToast("⏳ جاري قراءة ملف Word...", "ok", 2000);
  try {
    const buf = await file.arrayBuffer();
    const text = await extractDocxText(buf);
    if (!text) {
      showToast("⚠️ لم يتم العثور على نص داخل ملف .docx.", "warn");
      return;
    }
    document.getElementById("examSourceText").value = text;
    showToast("✅ تم استخراج نص الدرس من ملف Word بنجاح!", "ok");
  } catch (err) {
    showToast(`❌ تعذر قراءة الملف: ${err.message}`, "err");
  }
}

function buildExamHtmlDoc(exam, includeAnswers = true) {
  const exercisesHtml = (exam.exercises || [])
    .map(
      (ex, idx) => `
      <div style="margin:12pt 0;padding:10pt;border:1pt solid #cbd5e1;border-radius:8px;">
        <h4 style="margin:0 0 6pt;color:#0B1F3A;">${idx + 1}. ${esc(
        ex.heading
      )} (${esc(ex.points)} نقاط)</h4>
        <p style="margin:4pt 0;"><strong>التعليمة:</strong> ${esc(ex.prompt)}</p>
        <ol>${(ex.questions || [])
          .map((q) => `<li>${esc(q)}</li>`)
          .join("")}</ol>
        ${
          includeAnswers
            ? `<div class="answer-box"><strong>الإجابة النموذجية:</strong><br>${esc(
                ex.modelAnswer
              )}</div>`
            : ""
        }
      </div>`
    )
    .join("");

  return `<html xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:w="urn:schemas-microsoft-com:office:word" lang="${esc(
    exam.lang || "ar"
  )}" dir="${exam.isLtr ? "ltr" : "rtl"}">
  <head><meta charset="UTF-8"><title>${esc(exam.title)}</title>
  <style>
    body { font-family:'Simplified Arabic', Tahoma, sans-serif; direction:${
      exam.isLtr ? "ltr" : "rtl"
    }; line-height:1.8; color:#1e293b; }
    .answer-box { background:#f0fdf4; border:1pt solid #86efac; padding:8pt; margin-top:8pt; }
  </style></head><body>
    <div style="text-align:center;border:2pt solid #0B1F3A;padding:10pt;margin-bottom:12pt;">
      <h2 style="margin:0;color:#0B1F3A;">${esc(exam.title)}</h2>
      <p style="margin:4pt 0;">المادة: ${esc(exam.subject)} | المستوى: ${esc(
    exam.level
  )} | المدة: ${esc(exam.duration)} | العلامة: /${esc(exam.totalPoints)}</p>
    </div>
    <p><em>${esc(exam.instructions)}</em></p>
    ${exercisesHtml}
  </body></html>`;
}

async function generateExamWithGemini() {
  const btn = document.getElementById("btnGenerateExam");
  btn.disabled = true;
  showToast("⏳ جاري توليد الامتحان عبر Gemini API...", "ok", 4000);
  try {
    const subject = document.getElementById("examSubject").value.trim();
    const level = document.getElementById("examLevel").value.trim();
    const examType = document.getElementById("examType").value;
    const lang = document.getElementById("examLang").value;
    const sourceText = document.getElementById("examSourceText").value.trim();

    const result = await callGeminiAction("exam", {
      subject,
      level,
      examType,
      lang,
      sourceText,
    });

    currentExam = {
      ...result,
      subject,
      level,
      lang,
      isLtr: lang === "fr" || lang === "en",
    };

    const includeAns = document.getElementById("examShowAnswers").checked;
    document.getElementById("examPreview").innerHTML = buildExamHtmlDoc(
      currentExam,
      includeAns
    );
    showToast("✅ تم توليد الامتحان والإجابة النموذجية!", "ok");
  } catch (err) {
    showToast(`❌ ${err.message}`, "err", 4500);
  } finally {
    btn.disabled = false;
  }
}

// ══════════ 2. تطبيق الملخصات (Mutamayiz) ══════════
async function generateSummaryWithGemini() {
  const btn = document.getElementById("btnGenerateSummary");
  btn.disabled = true;
  showToast("⏳ جاري توليد الملخص عبر Gemini API...", "ok", 4000);
  try {
    const lessonTitle = document.getElementById("sumTitle").value.trim();
    const moduleName = document.getElementById("sumModule").value.trim();
    const level = document.getElementById("sumLevel").value.trim();
    const lang = document.getElementById("sumLang").value;
    const sourceText = document.getElementById("sumSourceText").value.trim();
    const withImage = document.getElementById("sumWithImage").checked;

    const data = await callGeminiAction("summary", {
      lessonTitle,
      moduleName,
      level,
      lang,
      sourceText,
    });

    let imgHtml = "";
    if (withImage && data.illustrationPrompt) {
      showToast("🎨 جاري إنشاء رسم تعليمي بـ Nano Banana 2.1...", "ok", 4000);
      try {
        const img = await callGeminiAction("illustration", {
          prompt: `Clean educational textbook diagram with white background, no clutter: ${data.illustrationPrompt}`,
        });
        imgHtml = `<div class="figure-box"><img src="${img.dataUrl}" alt="${esc(
          data.title
        )}"/><div class="figure-caption">${esc(data.title)}</div></div>`;
      } catch (imgErr) {
        showToast(`⚠️ تم إنشاء النص لكن تعذر توليد الصورة: ${imgErr.message}`, "warn");
      }
    }

    const pages = [];
    pages.push(`
      <div class="page-header-bar">
        <span>📝 ${esc(data.title || lessonTitle)}</span>
        <span>${esc(moduleName)} — ${esc(level)}</span>
      </div>
      <h3>الملخص المركّز</h3>
      <p>${esc(data.overview)}</p>
      ${imgHtml}
      ${(data.sections || [])
        .slice(0, 2)
        .map(
          (sec) =>
            `<h4>${esc(sec.title)}</h4><ul>${(sec.points || [])
              .map((pt) => `<li>${esc(pt)}</li>`)
              .join("")}</ul>`
        )
        .join("")}
    `);

    const remainingSections = (data.sections || []).slice(2);
    pages.push(`
      <div class="page-header-bar">
        <span>📝 ${esc(data.title || lessonTitle)} — التطبيق والمنهجية</span>
        <span>${esc(moduleName)}</span>
      </div>
      ${remainingSections
        .map(
          (sec) =>
            `<h4>${esc(sec.title)}</h4><ul>${(sec.points || [])
              .map((pt) => `<li>${esc(pt)}</li>`)
              .join("")}</ul>`
        )
        .join("")}
      <div class="exam-box"><strong>💡 نصيحة امتحانية:</strong> ${esc(
        data.examTip
      )}<br><strong>سؤال تطبيقي:</strong> ${esc(data.sampleQuestion)}</div>
      <div class="answer-box"><strong>✅ الجواب النموذجي:</strong> ${esc(
        data.sampleAnswer
      )}</div>
    `);

    currentSummary = {
      lessonTitle: data.title || lessonTitle,
      lang,
      isLtr: lang === "fr" || lang === "en",
      pages,
    };

    document.getElementById("summaryPreview").innerHTML = pages
      .map((p) => `<div class="page-card">${p}</div>`)
      .join("");
    showToast("✅ تم توليد الملخص بنجاح!", "ok");
  } catch (err) {
    showToast(`❌ ${err.message}`, "err", 4500);
  } finally {
    btn.disabled = false;
  }
}

// ══════════ 3. تطبيق البحوث والعروض (Mutamayiz) ══════════
async function generateResearchWithGemini() {
  const btn = document.getElementById("btnGenerateResearch");
  btn.disabled = true;
  showToast("⏳ جاري إعداد البحث والشرائح عبر Gemini API...", "ok", 4500);
  try {
    const topic = document.getElementById("resTopic").value.trim();
    const level = document.getElementById("resLevel").value.trim();
    const lang = document.getElementById("resLang").value;
    const chaptersCount = Number(document.getElementById("resChapters").value) || 3;
    const withImage = document.getElementById("resWithImage").checked;

    const data = await callGeminiAction("research", {
      topic,
      level,
      lang,
      chaptersCount,
    });

    let imgHtml = "";
    if (withImage && data.illustrationPrompt) {
      showToast("🎨 جاري إنشاء صورة توضيحية للبحث والعرض...", "ok", 4000);
      try {
        const img = await callGeminiAction("illustration", {
          prompt: `Clean academic illustration with white background: ${data.illustrationPrompt}`,
        });
        imgHtml = `<div class="figure-box"><img src="${img.dataUrl}" alt="${esc(
          data.topic
        )}"/><div class="figure-caption">${esc(data.topic)}</div></div>`;
      } catch (imgErr) {
        showToast(`⚠️ تعذر توليد الصورة: ${imgErr.message}`, "warn");
      }
    }

    const pages = [];
    pages.push({
      pageNum: null,
      isCover: true,
      html: `<div style="text-align:center;padding:30px 10px;">
        <p><strong>المستوى / التخصص:</strong> ${esc(level)}</p>
        <h2 style="color:#0B1F3A;font-size:22pt;">${esc(data.topic || topic)}</h2>
        <p style="color:#475569;">بحث أكاديمي منظم ومُعد عبر منصة المتميّز</p>
      </div>`,
    });

    pages.push({
      pageNum: 1,
      html: `<h3>مقدمة البحث</h3><p>${esc(data.introduction)}</p>${imgHtml}`,
    });

    (data.chapters || []).forEach((ch, idx) => {
      pages.push({
        pageNum: idx + 2,
        html: `<h3>المبحث ${idx + 1}: ${esc(ch.title)}</h3>
          ${(ch.paragraphs || []).map((p) => `<p>${esc(p)}</p>`).join("")}
          <ul>${(ch.bulletPoints || [])
            .map((b) => `<li>${esc(b)}</li>`)
            .join("")}</ul>`,
      });
    });

    pages.push({
      pageNum: (data.chapters || []).length + 2,
      html: `<h3>الخاتمة</h3><p>${esc(data.conclusion)}</p>
        <h4>قائمة المراجع</h4>
        <ul>${(data.references || []).map((r) => `<li>${esc(r)}</li>`).join("")}</ul>`,
    });

    currentResearch = {
      topic: data.topic || topic,
      level,
      lang,
      isLtr: lang === "fr" || lang === "en",
      pages,
    };

    slidesData = (data.slides || []).map((s, idx) => ({
      title: s.title,
      body: `<ul>${(s.bullets || []).map((b) => `<li>${esc(b)}</li>`).join("")}</ul>${
        idx === 0 ? imgHtml : ""
      }`,
    }));

    document.getElementById("researchPreview").innerHTML = pages
      .map((p) => `<div class="page-card">${p.html}</div>`)
      .join("");
    showToast("✅ تم إعداد البحث وشرائح العرض التقديمي بنجاح!", "ok");
  } catch (err) {
    showToast(`❌ ${err.message}`, "err", 4500);
  } finally {
    btn.disabled = false;
  }
}

// ══════════ 4. فحص الاتصال وتطبيق التحديث وتوليد الأكواد ══════════
let lastGeneratedCode = "";

async function generateCodeWithGemini() {
  const btn = document.getElementById("btnGenerateCode");
  const taskEl = document.getElementById("codegenTask");
  const stackEl = document.getElementById("codegenStack");
  const preview = document.getElementById("codegenPreview");
  if (!btn || !taskEl || !preview) return;

  const task = taskEl.value.trim();
  if (!task) {
    showToast("يرجى كتابة وصف الكود أو الميزة المطلوبة.", "warn");
    return;
  }

  btn.disabled = true;
  showToast("⏳ جاري توليد الكود عبر Gemini API...", "ok", 4000);
  try {
    const res = await callGeminiAction("codegen", {
      task,
      targetStack: stackEl ? stackEl.value : "HTML / JavaScript",
    });
    lastGeneratedCode = res.code || "";
    preview.innerHTML = `
      <h4>${esc(res.title || "الكود المولّد")} (${esc(res.language || "")})</h4>
      <p>${esc(res.explanation || "")}</p>
      <pre style="direction:ltr;text-align:left;background:#0f172a;color:#e2e8f0;padding:14px;border-radius:8px;overflow:auto;font-size:0.88rem;"><code>${esc(lastGeneratedCode)}</code></pre>
      <p style="color:#475569;font-size:0.9rem;"><strong>ملاحظات الاستخدام:</strong> ${esc(res.usageNotes || "")}</p>
    `;
    showToast("✅ تم توليد الكود بنجاح!", "ok");
  } catch (err) {
    showToast(`❌ ${err.message}`, "err", 4500);
  } finally {
    btn.disabled = false;
  }
}

function generateSecureBatchCodes() {
  const prefix = (document.getElementById("promoPrefix")?.value || "MTZ").trim().toUpperCase();
  const count = Math.min(50, Math.max(1, Number(document.getElementById("promoCount")?.value) || 5));
  const outEl = document.getElementById("promoOutput");
  if (!outEl) return;

  const alphabet = "ABCDEFGHJKLMNPQRSTUVWXYZ23456789";
  const randBlock = (len) => {
    const bytes = new Uint8Array(len);
    crypto.getRandomValues(bytes);
    return Array.from(bytes, (b) => alphabet[b % alphabet.length]).join("");
  };

  const codes = [];
  for (let i = 0; i < count; i++) {
    codes.push(`${prefix}-${randBlock(4)}-${randBlock(4)}`);
  }
  outEl.value = codes.join("\n");
  showToast(`✅ تم توليد ${codes.length} كود عشوائي آمن.`, "ok");
}

async function refreshStatus() {
  const badge = document.getElementById("apiStatusBadge");
  const details = document.getElementById("updaterStatusText");
  const health = await checkGeminiHealth();
  if (health.serverConfigured) {
    if (badge) badge.textContent = "🟢 متصل بخادم Netlify (آمن)";
    if (details) details.textContent = `دالة Netlify تعمل بنجاح. النماذج: ${health.textModel} و ${health.imageModel}.`;
  } else if (health.localKeyPresent) {
    if (badge) badge.textContent = "🟡 يعمل بالمفتاح المحلي (معاينة)";
    if (details) details.textContent = `تم العثور على مفتاح محلي في المتصفح. النماذج: ${health.textModel} و ${health.imageModel}.`;
  } else {
    if (badge) badge.textContent = "🔴 بانتظار ضبط GEMINI_API_KEY";
    if (details) details.textContent =
      "أضف GEMINI_API_KEY في متغيرات بيئة Netlify أو أدخل مفتاحاً محلياً أدناه للتجربة الفورية.";
  }
}

document.addEventListener("DOMContentLoaded", () => {
  initTabs();
  refreshStatus();

  const localInput = document.getElementById("localGeminiKeyInput");
  if (localInput) localInput.value = getLocalGeminiKey();

  document.getElementById("examDocxFile")?.addEventListener("change", handleExamDocxUpload);
  document.getElementById("btnGenerateExam")?.addEventListener("click", generateExamWithGemini);
  document.getElementById("btnExportExamWord")?.addEventListener("click", () => {
    if (!currentExam) {
      showToast("يرجى توليد الامتحان أولاً.", "warn");
      return;
    }
    const includeAns = document.getElementById("examShowAnswers")?.checked ?? true;
    downloadExamWordDoc(
      buildExamHtmlDoc(currentExam, includeAns),
      `${(currentExam.title || "امتحان").replace(/\s+/g, "_")}.doc`
    );
  });

  document.getElementById("btnGenerateSummary")?.addEventListener("click", generateSummaryWithGemini);
  document.getElementById("btnExportSummaryWord")?.addEventListener("click", () => {
    if (!currentSummary) {
      showToast("يرجى توليد الملخص أولاً.", "warn");
      return;
    }
    exportSummaryWordDoc(currentSummary);
  });
  document.getElementById("btnExportSummaryPdf")?.addEventListener("click", () => {
    if (!currentSummary) {
      showToast("يرجى توليد الملخص أولاً.", "warn");
      return;
    }
    exportSummaryPDFDoc(currentSummary);
  });

  document.getElementById("btnGenerateResearch")?.addEventListener("click", generateResearchWithGemini);
  document.getElementById("btnExportResearchWord")?.addEventListener("click", () => {
    if (!currentResearch) {
      showToast("يرجى توليد البحث أولاً.", "warn");
      return;
    }
    exportResearchWordDoc(currentResearch);
  });
  document.getElementById("btnExportResearchPpt")?.addEventListener("click", () => {
    if (!currentResearch) {
      showToast("يرجى توليد البحث أولاً.", "warn");
      return;
    }
    exportResearchPPTDoc(currentResearch, slidesData);
  });

  document.getElementById("btnSaveLocalKey")?.addEventListener("click", () => {
    if (!localInput) return;
    setLocalGeminiKey(localInput.value);
    refreshStatus();
    showToast("✅ تم حفظ الإعداد محلياً في المتصفح.", "ok");
  });

  document.getElementById("btnGenerateCode")?.addEventListener("click", generateCodeWithGemini);
  document.getElementById("btnCopyCode")?.addEventListener("click", async () => {
    if (!lastGeneratedCode) {
      showToast("لا يوجد كود مولّد بعد.", "warn");
      return;
    }
    await navigator.clipboard.writeText(lastGeneratedCode);
    showToast("✅ تم نسخ الكود إلى الحافظة.", "ok");
  });
  document.getElementById("btnGenPromoCodes")?.addEventListener("click", generateSecureBatchCodes);
});
