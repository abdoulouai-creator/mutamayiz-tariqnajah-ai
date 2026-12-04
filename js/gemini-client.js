// ══════════ عميل Gemini API الموحد (يعمل عبر Netlify Function أو بمفتاح محلي للمعاينة) ══════════
const LOCAL_KEY_STORAGE = "gemini_api_key_local";
const TEXT_MODEL = "gemini-4-hydrogen";
const IMAGE_MODEL = "gemini-nano-banana-2.1";

function getLocalGeminiKey() {
  try {
    return localStorage.getItem(LOCAL_KEY_STORAGE) || "";
  } catch (_) {
    return "";
  }
}

function setLocalGeminiKey(key) {
  try {
    if (key && key.trim()) {
      localStorage.setItem(LOCAL_KEY_STORAGE, key.trim());
    } else {
      localStorage.removeItem(LOCAL_KEY_STORAGE);
    }
  } catch (_) {}
}

function _extractTextFromInteraction(data) {
  if (typeof data?.output_text === "string" && data.output_text) {
    return data.output_text;
  }
  const steps = Array.isArray(data?.steps) ? data.steps : [];
  const texts = [];
  for (const step of steps) {
    if (step?.type === "model_output" && Array.isArray(step.content)) {
      for (const item of step.content) {
        if (item?.type === "text" && item.text) texts.push(item.text);
      }
    }
  }
  return texts.join("");
}

function _extractImageFromInteraction(data) {
  if (data?.output_image?.data) return data.output_image;
  const steps = Array.isArray(data?.steps) ? data.steps : [];
  for (let i = steps.length - 1; i >= 0; i--) {
    const step = steps[i];
    if (step?.type === "model_output" && Array.isArray(step.content)) {
      for (const item of step.content) {
        if (item?.type === "image" && item.data) return item;
      }
    }
  }
  return null;
}

async function _callDirectRest(action, payload, apiKey) {
  const endpoint = "https://generativelanguage.googleapis.com/v1/interactions";
  const headers = {
    "Content-Type": "application/json",
    "x-goog-api-key": apiKey,
  };

  if (action === "illustration") {
    const res = await fetch(endpoint, {
      method: "POST",
      headers,
      body: JSON.stringify({
        model: IMAGE_MODEL,
        input: [{ type: "text", text: payload.prompt }],
        response_format: {
          type: "image",
          aspect_ratio: "4:3",
          image_size: "1K",
          mime_type: "image/jpeg",
        },
      }),
    });
    const data = await res.json();
    if (!res.ok) throw new Error(data?.error?.message || "فشل توليد الصورة.");
    const img = _extractImageFromInteraction(data);
    if (!img?.data) throw new Error("لم يرجع النموذج صورة.");
    const mimeType = img.mime_type || "image/jpeg";
    return { mimeType, dataUrl: `data:${mimeType};base64,${img.data}` };
  }

  const schemas = {
    exam: {
      type: "object",
      properties: {
        title: { type: "string" },
        duration: { type: "string" },
        totalPoints: { type: "number" },
        instructions: { type: "string" },
        exercises: {
          type: "array",
          items: {
            type: "object",
            properties: {
              heading: { type: "string" },
              points: { type: "number" },
              prompt: { type: "string" },
              questions: { type: "array", items: { type: "string" } },
              modelAnswer: { type: "string" },
            },
            required: ["heading", "points", "prompt", "questions", "modelAnswer"],
          },
        },
      },
      required: ["title", "duration", "totalPoints", "instructions", "exercises"],
    },
    summary: {
      type: "object",
      properties: {
        title: { type: "string" },
        overview: { type: "string" },
        sections: {
          type: "array",
          items: {
            type: "object",
            properties: {
              title: { type: "string" },
              points: { type: "array", items: { type: "string" } },
            },
            required: ["title", "points"],
          },
        },
        examTip: { type: "string" },
        sampleQuestion: { type: "string" },
        sampleAnswer: { type: "string" },
        illustrationPrompt: { type: "string" },
      },
      required: [
        "title",
        "overview",
        "sections",
        "examTip",
        "sampleQuestion",
        "sampleAnswer",
        "illustrationPrompt",
      ],
    },
    research: {
      type: "object",
      properties: {
        topic: { type: "string" },
        introduction: { type: "string" },
        chapters: {
          type: "array",
          items: {
            type: "object",
            properties: {
              title: { type: "string" },
              paragraphs: { type: "array", items: { type: "string" } },
              bulletPoints: { type: "array", items: { type: "string" } },
            },
            required: ["title", "paragraphs", "bulletPoints"],
          },
        },
        conclusion: { type: "string" },
        references: { type: "array", items: { type: "string" } },
        slides: {
          type: "array",
          items: {
            type: "object",
            properties: {
              title: { type: "string" },
              bullets: { type: "array", items: { type: "string" } },
            },
            required: ["title", "bullets"],
          },
        },
        illustrationPrompt: { type: "string" },
      },
      required: [
        "topic",
        "introduction",
        "chapters",
        "conclusion",
        "references",
        "slides",
        "illustrationPrompt",
      ],
    },
    codegen: {
      type: "object",
      properties: {
        title: { type: "string" },
        language: { type: "string" },
        explanation: { type: "string" },
        code: { type: "string" },
        usageNotes: { type: "string" },
      },
      required: ["title", "language", "explanation", "code", "usageNotes"],
    },
  };

  const prompts = {
    exam: {
      sys: "أنت أستاذ خبير في إعداد الفروض والاختبارات المدرسية والجامعية مع سلم التنقيط والإجابة النموذجية.",
      user: `أعدّ ${payload.examType || "فرض/اختبار"} للمادة "${payload.subject}" والمستوى "${payload.level}" باللغة "${payload.lang || "ar"}".\nالنص المرجعي:\n${payload.sourceText || "أنشئ موضوعاً نموذجياً شاملاً."}`,
    },
    summary: {
      sys: "أنت أستاذ ومصمم ملخصات دراسية مركزة، واكتب illustrationPrompt بالإنجليزية لرسم تعليمي نظيف.",
      user: `أنشئ ملخصاً لدرس "${payload.lessonTitle}" في مادة "${payload.moduleName}" (${payload.level}) باللغة "${payload.lang || "ar"}".\nمحتوى إضافي:\n${payload.sourceText || "لا يوجد."}`,
    },
    research: {
      sys: "أنت باحث أكاديمي تكتب بحوثاً منهجية موثقة مع شرائح عرض، واكتب illustrationPrompt بالإنجليزية لرسم توضيحي مناسب.",
      user: `أعدّ بحثاً حول "${payload.topic}" للمستوى "${payload.level}" باللغة "${payload.lang || "ar"}" في ${payload.chaptersCount || 3} مباحث.`,
    },
    codegen: {
      sys: "أنت مهندس برمجيات خبير في تطبيقات الويب التعليمية (HTML/CSS/JS وNetlify Functions وGemini API). اكتب كوداً نظيفاً وآمناً وجاهزاً للاستخدام.",
      user: `أنشئ كوداً برمجياً بالتقنية "${payload.targetStack || "HTML / JavaScript"}" للطلب التالي:\n${payload.task}`,
    },
  };

  const cfg = prompts[action];
  const res = await fetch(endpoint, {
    method: "POST",
    headers,
    body: JSON.stringify({
      model: TEXT_MODEL,
      system_instruction: cfg.sys,
      input: [{ type: "text", text: cfg.user }],
      response_format: {
        type: "text",
        mime_type: "application/json",
        schema: schemas[action],
      },
    }),
  });
  const data = await res.json();
  if (!res.ok) throw new Error(data?.error?.message || "فشل الطلب إلى Gemini API.");
  const raw = _extractTextFromInteraction(data);
  return JSON.parse(raw || "{}");
}

async function callGeminiAction(action, payload) {
  if (window.location.protocol !== "file:") {
    try {
      const res = await fetch("/.netlify/functions/gemini", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ action, payload }),
      });
      if (res.ok) {
        const json = await res.json();
        return json.result;
      }
      const errJson = await res.json().catch(() => ({}));
      const localKey = getLocalGeminiKey();
      if (!localKey) {
        throw new Error(errJson.error || `خطأ خادم Netlify (${res.status})`);
      }
    } catch (err) {
      const localKey = getLocalGeminiKey();
      if (!localKey) throw err;
    }
  }

  const localKey = getLocalGeminiKey();
  if (!localKey) {
    throw new Error(
      "يرجى ضبط GEMINI_API_KEY على Netlify أو إدخال مفتاح محلي في نافذة الإعدادات للتشغيل المباشر."
    );
  }
  return _callDirectRest(action, payload, localKey);
}

async function checkGeminiHealth() {
  if (window.location.protocol !== "file:") {
    try {
      const res = await fetch("/.netlify/functions/gemini?action=health");
      if (res.ok) return await res.json();
    } catch (_) {}
  }
  return {
    ok: true,
    serverConfigured: false,
    localKeyPresent: Boolean(getLocalGeminiKey()),
    textModel: TEXT_MODEL,
    imageModel: IMAGE_MODEL,
  };
}
