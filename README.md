# منصة المتميّز وطريق النجاح (مدعومة بـ Gemini API)

مجلد مشروع متكامل يجمع تطبيقاتك الأربعة في بنية نظيفة جاهزة للنشر على Netlify:

1. **الامتحانات (`TariqNajah`)**: استخراج نص الدرس من ملفات `.docx` وتوليد امتحان متكامل بالإجابة النموذجية عبر Gemini (`gemini-4-hydrogen`) مع التصدير إلى Word.
2. **الملخصات (`Mutamayiz`)**: توليد ملخصات دروس منظمة + صور توضيحية (`gemini-nano-banana-2.1`) مع التصدير إلى Word وPDF.
3. **البحوث (`Mutamayiz`)**: توليد خطة بحث ومحتوى أكاديمي وشرائح عرض مع التصدير إلى Word وPowerPoint (`.pptx`).
4. **التحديث والنشر (Netlify)**: روابط التحديث المباشرة لمشروع `melodic-malabi-72a5d7` مع دالة خادمية آمنة `netlify/functions/gemini.mjs`.

## الإعداد والنشر على Netlify

1. ثبّت الحزم عند البناء على Netlify (تلقائياً من `package.json`) أو محلياً عبر:
   ```bash
   npm install
   ```
2. أضف متغير البيئة `GEMINI_API_KEY` في لوحة تحكم Netlify (`Site configuration -> Environment variables`).
3. انشر المجلد أو اربطه بمستودع Git على Netlify.
4. *(للمعاينة المحلية بدون خادم Netlify)*: يمكنك فتح `public/index.html` مباشرة في المتصفح وإدخال مفتاح `GEMINI_API_KEY` مؤقتاً في نافذة الإعدادات (يُحفظ في `localStorage` للمتصفح فقط).
