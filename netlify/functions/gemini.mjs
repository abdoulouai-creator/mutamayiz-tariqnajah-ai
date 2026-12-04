import { GoogleGenAI } from "@google/genai";

const TEXT_MODEL = "gemini-4-hydrogen";
const IMAGE_MODEL = "gemini-nano-banana-2.1";

const CORS_HEADERS = {
  "Access-Control-Allow-Origin": "*",
  "Access-Control-Allow-Methods": "GET, POST, OPTIONS",
  "Access-Control-Allow-Headers": "Content-Type",
};

function jsonResponse(data, status = 200) {
  return new Response(JSON.stringify(data), {
    status,
    headers: {
      "Content-Type": "application/json; charset=utf-8",
      ...CORS_HEADERS,
    },
  });
}

const EXAM_SCHEMA = {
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
};

const SUMMARY_SCHEMA = {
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
};

const RESEARCH_SCHEMA = {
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
};

const CODEGEN_SCHEMA = {
  type: "object",
  properties: {
    title: { type: "string" },
    language: { type: "string" },
    explanation: { type: "string" },
    code: { type: "string" },
    usageNotes: { type: "string" },
  },
  required: ["title", "language", "explanation", "code", "usageNotes"],
};

async function generateStructuredText(ai, systemInstruction, userPrompt, schema) {
  const interaction = await ai.interactions.create({
    model: TEXT_MODEL,
    system_instruction: systemInstruction,
    input: userPrompt,
    response_format: {
      type: "text",
      mime_type: "application/json",
      schema,
    },
  });
  return JSON.parse(interaction.output_text || "{}");
}

async function generateIllustration(ai, prompt) {
  const interaction = await ai.interactions.create({
    model: IMAGE_MODEL,
    input: prompt,
    response_format: {
      type: "image",
      aspect_ratio: "4:3",
      image_size: "1K",
      mime_type: "image/jpeg",
    },
  });
  const image = interaction.output_image;
  if (!image || !image.data) {
    throw new Error("لم يرجع النموذج صورة صالحة.");
  }
  const mimeType = image.mime_type || "image/jpeg";
  return {
    mimeType,
    dataUrl: `data:${mimeType};base64,${image.data}`,
  };
}

export default async function handler(request) {
  if (request.method === "OPTIONS") {
    return new Response(null, { status: 204, headers: CORS_HEADERS });
  }

  const url = new URL(request.url);
  const apiKey = process.env.GEMINI_API_KEY || process.env.GOOGLE_API_KEY;

  if (request.method === "GET" && url.searchParams.get("action") === "health") {
    return jsonResponse({
      ok: true,
      serverConfigured: Boolean(apiKey),
      textModel: TEXT_MODEL,
      imageModel: IMAGE_MODEL,
    });
  }

  if (request.method !== "POST") {
    return jsonResponse({ error: "Method not allowed" }, 405);
  }

  if (!apiKey) {
    return jsonResponse(
      {
        error:
          "مفتاح GEMINI_API_KEY غير مضبوط في متغيرات بيئة Netlify. أضفه في إعدادات الموقع أو استخدم المفتاح المحلي في المتصفح.",
      },
      500
    );
  }

  try {
    const body = await request.json();
    const { action, payload = {} } = body || {};
    const ai = new GoogleGenAI({ apiKey });

    if (action === "exam") {
      const {
        subject = "العلوم الطبيعية",
        level = "السنة الرابعة متوسط",
        examType = "فرض/اختبار فصلي",
        lang = "ar",
        sourceText = "",
      } = payload;

      const result = await generateStructuredText(
        ai,
        "أنت أستاذ خبير في إعداد الفروض والاختبارات المدرسية والجامعية وفق المنهج التربوي مع سلم التنقيط والإجابة النموذجية الدقيقة.",
        `أعدّ ${examType} كاملاً بالمواصفات التالية:\n- المادة: ${subject}\n- المستوى: ${level}\n- اللغة: ${lang}\n- النص المرجعي للدرس:\n${sourceText || "أنشئ موضوعاً نموذجياً شاملاً حسب المستوى والمادة."}`,
        EXAM_SCHEMA
      );
      return jsonResponse({ ok: true, result });
    }

    if (action === "summary") {
      const {
        lessonTitle = "",
        moduleName = "",
        level = "",
        lang = "ar",
        sourceText = "",
      } = payload;

      const result = await generateStructuredText(
        ai,
        "أنت أستاذ ومصمم ملخصات دراسية مركزة وواضحة تسهّل المراجعة للاختبارات، واكتب وصفاً بالإنجليزية في illustrationPrompt لإنشاء رسم تعليمي نظيف وواضح للمفهوم.",
        `أنشئ ملخصاً منهجياً متكاملاً:\n- عنوان الدرس: ${lessonTitle}\n- المادة/المقياس: ${moduleName}\n- المستوى: ${level}\n- اللغة: ${lang}\n- محتوى إضافي:\n${sourceText || "لا يوجد نص إضافي."}`,
        SUMMARY_SCHEMA
      );
      return jsonResponse({ ok: true, result });
    }

    if (action === "research") {
      const {
        topic = "",
        level = "",
        lang = "ar",
        chaptersCount = 3,
      } = payload;

      const result = await generateStructuredText(
        ai,
        "أنت باحث أكاديمي تكتب بحوثاً منهجية موثقة باللغة المطلوبة مع فصول متوازنة وشرائح عرض تقديمي موجزة، واكتب وصفاً بالإنجليزية في illustrationPrompt لرسم توضيحي مناسب للبحث.",
        `أعدّ بحثاً أكاديمياً متكاملاً:\n- عنوان البحث: ${topic}\n- المستوى: ${level}\n- اللغة: ${lang}\n- عدد المباحث/الفصول المطلوبة: ${chaptersCount}`,
        RESEARCH_SCHEMA
      );
      return jsonResponse({ ok: true, result });
    }

    if (action === "illustration") {
      const { prompt } = payload;
      if (!prompt) {
        return jsonResponse({ error: "وصف الصورة مطلوب." }, 400);
      }
      const imageResult = await generateIllustration(ai, prompt);
      return jsonResponse({ ok: true, result: imageResult });
    }

    if (action === "codegen") {
      const { task = "", targetStack = "HTML / JavaScript" } = payload;
      if (!task) {
        return jsonResponse({ error: "يرجى كتابة وصف الكود المطلوب." }, 400);
      }
      const result = await generateStructuredText(
        ai,
        "أنت مهندس برمجيات خبير في تطبيقات الويب التعليمية (HTML/CSS/JS وNetlify Functions وGemini API). اكتب كوداً نظيفاً وآمناً وجاهزاً للاستخدام.",
        `أنشئ كوداً برمجياً نظيفاً وموثقاً:\n- التقنية المطلوبة: ${targetStack}\n- الوصف المطلوب:\n${task}`,
        CODEGEN_SCHEMA
      );
      return jsonResponse({ ok: true, result });
    }

    return jsonResponse({ error: `إجراء غير معروف: ${action}` }, 400);
  } catch (err) {
    return jsonResponse(
      { error: err?.message || "حدث خطأ أثناء الاتصال بـ Gemini API." },
      500
    );
  }
}
