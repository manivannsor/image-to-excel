const { GoogleGenAI } = require('@google/genai');

/**
 * Extracts structured data from image buffers using Google Gemini API.
 * Supports School Score Lists AND any Generic Table (invoices, attendance, inventory, etc.).
 * @param {Array<{buffer: Buffer, mimeType: string}>} images
 * @param {string} apiKey
 * @param {'auto' | 'generic' | 'score_list'} mode
 */
async function extractTableFromImages(images, apiKey, mode = 'auto') {
  if (!apiKey) {
    throw new Error('API_KEY_REQUIRED: Please provide your Gemini API Key in the settings or .env file.');
  }

  const ai = new GoogleGenAI({ apiKey });

  const prompt = `
You are an expert AI document analyzer and OCR specialist specializing in recognizing Khmer Unicode script, English text, and handwritten numbers in tables, spreadsheets, forms, and documents.

Analyze the uploaded image(s).
Processing mode requested: "${mode}".

TASK:
Identify whether the document is:
1) A school score list / grade sheet (like "តារាងសម្រង់ពិន្ទុ / Score List" with Homework, Quizzes, Monthly Test, etc.).
OR
2) ANY other type of table or list (e.g. attendance list, payroll/salary table, invoice, receipts, inventory, timetable, custom report, or any other table with columns and rows).

OUTPUT RULES:
- If the document is a generic/other table OR mode === "generic":
  Set "isScoreList": false
  Return JSON matching this schema:
  {
    "isScoreList": false,
    "title": "Title or Header of the table if available, else empty string",
    "headers": ["Col 1 Header", "Col 2 Header", "Col 3 Header", ...],
    "rows": [
      ["Row 1 Col 1", "Row 1 Col 2", "Row 1 Col 3", ...],
      ["Row 2 Col 1", "Row 2 Col 2", "Row 2 Col 3", ...]
    ],
    "notes": "Any footer notes, summary, or date if present"
  }

- If the document is a school score list (e.g. from Western International School or similar) AND mode !== "generic":
  Set "isScoreList": true
  Return JSON matching this schema:
  {
    "isScoreList": true,
    "schoolNameKh": "សាលាអន្តរជាតិ វេស្ទើន",
    "officeName": "Registrar's Office SSK",
    "title": "តារាងសម្រង់ពិន្ទុ / Score List",
    "teacherName": "Teacher name if found",
    "subject": "Subject if found",
    "grade": "Grade if found",
    "quarter": "Quarter if found",
    "date": "Date if found",
    "notesKh1": "Footer note Khmer line 1",
    "notesKh2": "Footer note Khmer line 2",
    "notesEn1": "Footer note English line 1",
    "notesEn2": "Footer note English line 2",
    "rows": [
      {
        "no": 1,
        "name_en": "STUDENT ENGLISH NAME",
        "name_kh": "ឈ្មោះសិស្សជាភាសាខ្មែរ",
        "sex": "M or F",
        "group": "III",
        "conduct": "",
        "cp": "",
        "hw": [100, 100, 100, 100, "", ""],
        "qz": [100, 91, 95, "", "", ""],
        "mt": [95, 94, ""]
      }
    ]
  }

CRITICAL OCR ACCURACY RULES:
1. Pay maximum attention to Khmer spelling, sub-consonants (ជើងអក្សរ), independent vowels, and vowel diacritics.
2. Transcribe numbers, prices, and handwritten scores with 100% precision. If a cell is blank or empty, use "".
3. If there are multiple page images, merge all table rows in sequential order.
4. Output strictly valid JSON without markdown code fences or backticks.
`;

  const contents = [];
  contents.push(prompt);

  for (const img of images) {
    contents.push({
      inlineData: {
        data: img.buffer.toString('base64'),
        mimeType: img.mimeType || 'image/jpeg'
      }
    });
  }

  // Models to attempt in order of preference
  const candidateModels = ['gemini-3.8-flash', 'gemini-1.5-flash', 'gemini-2.0-flash'];
  let lastError = null;

  for (const modelName of candidateModels) {
    try {
      console.log(`Attempting extraction with model: ${modelName}...`);
      const response = await ai.models.generateContent({
        model: modelName,
        contents: contents,
        config: {
          temperature: 0.1,
          responseMimeType: 'application/json'
        }
      });

      const text = response.text.trim();
      const cleaned = text.replace(/^```json\s*/i, '').replace(/```$/i, '').trim();
      const parsed = JSON.parse(cleaned);
      return parsed;
    } catch (err) {
      console.warn(`Model ${modelName} failed:`, err.message || err);
      lastError = err;
      // If error indicates 404 or model unavailable, try next candidate
      if (err.status === 404 || (err.message && (err.message.includes('404') || err.message.includes('not found') || err.message.includes('no longer available')))) {
        continue;
      }
      throw err;
    }
  }

  throw lastError || new Error('All candidate Gemini models failed.');
}

module.exports = {
  extractTableFromImages
};

