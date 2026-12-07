const { GoogleGenAI } = require('@google/genai');

// Priority order for multimodal OCR / table extraction models
const PREFERRED_MODEL_ORDER = [
  'gemini-3.8-flash',
  'gemini-3.7-flash',
  'gemini-3.6-flash',
  'gemini-3.5-flash',
  'gemini-flash-latest',
  'gemini-2.5-flash',
  'gemini-3-flash-preview',
  'gemini-3.8-flash-lite',
  'gemini-3.5-flash-lite',
  'gemini-flash-lite-latest',
  'gemini-2.5-flash-lite',
  'gemini-3.1-flash-lite',
  'gemini-4-argon',
  'gemini-4-carbon',
  'gemini-pro-latest',
  'gemini-2.5-pro',
  'gemini-3.1-pro-preview'
];

const EXCLUDED_MODEL_PATTERNS = [
  '-tts',
  '-image',
  'imagen',
  'lyria',
  'transcribe',
  'embedding',
  'robotics',
  'veo',
  'audio',
  'live',
  'aqa',
  'customtools',
  'computer-use',
  'deep-research'
];

function sleep(ms) {
  return new Promise(resolve => setTimeout(resolve, ms));
}

function isSuitableOcrModel(modelId, supportedActions) {
  if (!modelId || !modelId.startsWith('gemini-')) return false;
  const lower = modelId.toLowerCase();
  if (EXCLUDED_MODEL_PATTERNS.some(pat => lower.includes(pat))) {
    return false;
  }
  if (Array.isArray(supportedActions) && supportedActions.length > 0) {
    return supportedActions.includes('generateContent');
  }
  return true;
}

function sortModelsByPreference(modelIds) {
  return [...new Set(modelIds)].sort((a, b) => {
    const idxA = PREFERRED_MODEL_ORDER.indexOf(a);
    const idxB = PREFERRED_MODEL_ORDER.indexOf(b);
    if (idxA !== -1 && idxB !== -1) return idxA - idxB;
    if (idxA !== -1) return -1;
    if (idxB !== -1) return 1;
    // Prefer flash models over other unlisted gemini models
    const aFlash = a.includes('flash') ? 0 : 1;
    const bFlash = b.includes('flash') ? 0 : 1;
    if (aFlash !== bFlash) return aFlash - bFlash;
    return a.localeCompare(b);
  });
}

async function discoverAvailableModels(ai) {
  try {
    const pager = await ai.models.list({ config: { pageSize: 100 } });
    const discovered = [];
    let count = 0;
    for await (const model of pager) {
      const id = (model.name || '').replace(/^models\//, '').trim();
      if (isSuitableOcrModel(id, model.supportedActions)) {
        discovered.push(id);
      }
      count++;
      if (count >= 200) break;
    }
    return sortModelsByPreference(discovered);
  } catch (err) {
    console.warn('Could not list Gemini models dynamically:', err.message || err);
    return [];
  }
}

function isAuthError(err) {
  const status = err?.status || err?.code;
  const msg = (err?.message || '').toLowerCase();
  if (status === 401 || status === 403) return true;
  if (msg.includes('api_key_invalid') || msg.includes('api key not valid') || msg.includes('permission_denied')) {
    return true;
  }
  return false;
}

function isLocationError(err) {
  const msg = (err?.message || '').toLowerCase();
  return msg.includes('user location is not supported');
}

function isTransientError(err) {
  const status = err?.status || err?.code;
  const msg = (err?.message || '').toLowerCase();
  return status === 503 || status === 429 || msg.includes('503') || msg.includes('unavailable') || msg.includes('high demand') || msg.includes('overloaded');
}

function parseJsonResponse(rawText) {
  if (!rawText || !rawText.trim()) {
    throw new Error('Empty response from Gemini model');
  }
  const cleaned = rawText
    .trim()
    .replace(/^```json\s*/i, '')
    .replace(/^```\s*/i, '')
    .replace(/```$/i, '')
    .trim();

  try {
    return JSON.parse(cleaned);
  } catch (firstErr) {
    const firstBrace = cleaned.indexOf('{');
    const lastBrace = cleaned.lastIndexOf('}');
    if (firstBrace !== -1 && lastBrace > firstBrace) {
      return JSON.parse(cleaned.slice(firstBrace, lastBrace + 1));
    }
    throw firstErr;
  }
}

function extractReadableErrorMessage(err) {
  const raw = err?.message || String(err);
  try {
    const parsed = JSON.parse(raw);
    if (parsed?.error?.message) {
      return parsed.error.message;
    }
  } catch (_) {}
  return raw;
}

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

  const contents = [prompt];
  for (const img of images) {
    contents.push({
      inlineData: {
        data: img.buffer.toString('base64'),
        mimeType: img.mimeType || 'image/jpeg'
      }
    });
  }

  // Try v1beta first (supports latest aliases & preview models + JSON mode), then v1
  const apiVersions = ['v1beta', 'v1'];
  const failureSummaries = [];
  const triedPairs = new Set();

  for (const apiVersion of apiVersions) {
    const ai = new GoogleGenAI({ apiKey, apiVersion });

    let candidateModels = await discoverAvailableModels(ai);
    if (candidateModels.length === 0) {
      candidateModels = PREFERRED_MODEL_ORDER.slice(0, 8);
    } else {
      console.log(`Discovered ${candidateModels.length} Gemini OCR models on ${apiVersion}:`, candidateModels.slice(0, 8).join(', '));
    }

    // Cap attempts per API version to keep total wait bounded
    const modelsToTry = candidateModels.slice(0, 6);

    for (const modelName of modelsToTry) {
      const pairKey = `${apiVersion}:${modelName}`;
      if (triedPairs.has(pairKey)) continue;
      triedPairs.add(pairKey);

      const maxAttempts = 2; // 1 initial attempt + 1 quick retry on transient 503/429
      for (let attempt = 1; attempt <= maxAttempts; attempt++) {
        try {
          console.log(`Attempting extraction [${apiVersion}] with model: ${modelName} (attempt ${attempt})...`);
          let response;
          try {
            response = await ai.models.generateContent({
              model: modelName,
              contents: contents,
              config: {
                temperature: 0.1,
                responseMimeType: 'application/json'
              }
            });
          } catch (innerErr) {
            const innerMsg = (innerErr?.message || '').toLowerCase();
            if (innerErr?.status === 400 && (innerMsg.includes('responsemimetype') || innerMsg.includes('response_mime_type') || innerMsg.includes('json mode'))) {
              response = await ai.models.generateContent({
                model: modelName,
                contents: contents,
                config: {
                  temperature: 0.1
                }
              });
            } else {
              throw innerErr;
            }
          }

          const parsed = parseJsonResponse(response.text);
          console.log(`Successfully extracted table data using ${modelName} [${apiVersion}]!`);
          return parsed;
        } catch (err) {
          if (isAuthError(err)) {
            throw new Error(`API Key Error: ${extractReadableErrorMessage(err)}`);
          }
          if (isLocationError(err)) {
            throw new Error(
              'ទីតាំង Server (Render Region) មិនត្រូវបានគាំទ្រដោយ Google Gemini API ទេ ("User location is not supported")។ សូមបង្កើត Render Service ថ្មីនៅ Region: Oregon (US West) ឬប្រើប្រាស់លើកុំព្យូទ័រផ្ទាល់ (start.bat)។'
            );
          }

          const shortMsg = extractReadableErrorMessage(err);
          console.warn(`Model ${modelName} [${apiVersion}] attempt ${attempt} failed: ${shortMsg}`);

          if (isTransientError(err) && attempt < maxAttempts) {
            await sleep(1500);
            continue;
          }

          failureSummaries.push(`${modelName} (${apiVersion}): ${shortMsg}`);
          break;
        }
      }
    }
  }

  throw new Error(
    `មិនអាចដំណើរការ Gemini AI បានទេ៖ ${failureSummaries[0] || 'All available Gemini models failed.'}`
  );
}

module.exports = {
  extractTableFromImages
};
