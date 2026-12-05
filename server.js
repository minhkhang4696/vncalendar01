import express from 'express';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { GoogleGenAI, Type } from '@google/genai';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

if (typeof process.loadEnvFile === 'function' && fs.existsSync(path.join(__dirname, '.env'))) {
  try {
    process.loadEnvFile(path.join(__dirname, '.env'));
  } catch {
    // Ignore malformed optional local .env file
  }
}

const app = express();
const PORT = Number(process.env.PORT) || 3000;
const HOST = '0.0.0.0';
const GEMINI_MODEL = 'gemini-4-hydrogen';

app.disable('x-powered-by');
app.use(express.json({ limit: '1mb' }));

const BLOCKED_FILES = new Set([
  '/server.js',
  '/package.json',
  '/package-lock.json',
  '/bun.lock',
  '/metadata.json',
  '/firebase-applet-config.json',
  '/readme.md',
  '/render.yaml',
  '/.env',
  '/.env.example',
]);

app.use((req, res, next) => {
  const normalizedPath = req.path.toLowerCase();
  if (
    BLOCKED_FILES.has(normalizedPath) ||
    normalizedPath.startsWith('/node_modules') ||
    normalizedPath.includes('/.')
  ) {
    return res.status(404).send('Not Found');
  }
  return next();
});

function getGeminiClient() {
  const apiKey = process.env.GEMINI_API_KEY || process.env.API_KEY;
  if (!apiKey || !apiKey.trim()) {
    return null;
  }
  return new GoogleGenAI({
    apiKey: apiKey.trim(),
    httpOptions: {
      headers: {
        'User-Agent': 'aistudio-build',
      },
    },
  });
}

function sleep(ms) {
  return new Promise((resolve) => setTimeout(resolve, ms));
}

async function generateWithRetry(ai, params, maxRetries = 2) {
  let lastError;
  for (let attempt = 0; attempt <= maxRetries; attempt += 1) {
    try {
      return await ai.models.generateContent(params);
    } catch (err) {
      lastError = err;
      const status = Number(err?.status || err?.code || 0);
      const isTransient = status === 500 || status === 502 || status === 503 || status === 504 || status === 0;
      if (!isTransient || attempt === maxRetries) {
        throw err;
      }
      await sleep(500 * Math.pow(2, attempt));
    }
  }
  throw lastError;
}

function formatGeminiError(err) {
  const rawMessage = String(err?.message || '');
  const status = Number(err?.status || err?.code || 0);
  if (
    status === 403 ||
    rawMessage.includes('PERMISSION_DENIED') ||
    rawMessage.includes('API_KEY_INVALID') ||
    rawMessage.includes('API key not valid')
  ) {
    return {
      httpStatus: 403,
      message: 'API key Gemini chưa hợp lệ hoặc thiếu quyền truy cập. Vui lòng kiểm tra trong mục Settings > Secrets.',
    };
  }
  if (status === 429 || rawMessage.includes('RESOURCE_EXHAUSTED')) {
    return {
      httpStatus: 429,
      message: 'Hệ thống Gemini đang vượt hạn mức gọi API. Vui lòng thử lại sau ít phút hoặc kiểm tra quota trong Settings > Secrets.',
    };
  }
  if (status === 404 || rawMessage.includes('NOT_FOUND')) {
    return {
      httpStatus: 404,
      message: 'Không tìm thấy model Gemini được cấu hình. Vui lòng thử lại sau.',
    };
  }
  return {
    httpStatus: 502,
    message: 'Không thể kết nối Google Gemini lúc này. Vui lòng thử lại sau vài giây.',
  };
}

function sanitizeText(value, maxLength = 300) {
  return String(value ?? '').trim().slice(0, maxLength);
}

function calcTripDays(startDate, endDate) {
  const isoPattern = /^\d{4}-\d{2}-\d{2}$/;
  if (!isoPattern.test(startDate)) {
    return 1;
  }
  const effectiveEnd = isoPattern.test(endDate) && endDate >= startDate ? endDate : startDate;
  const start = new Date(`${startDate}T00:00:00Z`);
  const end = new Date(`${effectiveEnd}T00:00:00Z`);
  const diff = Math.round((end.getTime() - start.getTime()) / 86400000) + 1;
  return Math.max(1, Math.min(21, Number.isFinite(diff) ? diff : 1));
}

const PLAN_RESPONSE_SCHEMA = {
  type: Type.OBJECT,
  properties: {
    tripTitle: {
      type: Type.STRING,
      description: 'Short, natural Vietnamese title for the trip, e.g. "Tokyo – Kyoto 6 ngày né đông".',
    },
    summary: {
      type: Type.STRING,
      description: 'Concise 1-2 sentence Vietnamese overview tailored to the dates and crowd avoidance.',
    },
    itinerary: {
      type: Type.ARRAY,
      description: 'Day-by-day practical itinerary covering all days of the trip (3-5 slots per day).',
      items: {
        type: Type.OBJECT,
        properties: {
          dayNumber: { type: Type.INTEGER, description: '1-based day index (1, 2, 3...).' },
          date: { type: Type.STRING, description: 'ISO date YYYY-MM-DD for this day.' },
          timeSlot: { type: Type.STRING, description: 'Time range, e.g. "08:30 – 11:00".' },
          activity: { type: Type.STRING, description: 'Clear activity title in Vietnamese.' },
          location: { type: Type.STRING, description: 'Specific area, landmark, or station name.' },
          estimatedCost: { type: Type.STRING, description: 'Estimated cost per person in VND or local currency, e.g. "450.000đ" or "Miễn phí".' },
          notes: { type: Type.STRING, description: 'Practical tip or crowd-avoidance advice.' },
        },
        required: ['dayNumber', 'date', 'timeSlot', 'activity', 'location', 'estimatedCost', 'notes'],
      },
    },
    places: {
      type: Type.ARRAY,
      description: '6 to 10 curated must-visit places, eateries, or neighborhoods.',
      items: {
        type: Type.OBJECT,
        properties: {
          name: { type: Type.STRING, description: 'Place name.' },
          category: { type: Type.STRING, description: 'Category in Vietnamese: Tham quan, Ẩm thực, Mua sắm, Trải nghiệm, or Nghỉ dưỡng.' },
          area: { type: Type.STRING, description: 'District or city area.' },
          bestTime: { type: Type.STRING, description: 'Best time of day to visit and avoid crowds.' },
          description: { type: Type.STRING, description: 'Concise reason to visit (1-2 sentences).' },
        },
        required: ['name', 'category', 'area', 'bestTime', 'description'],
      },
    },
    handbook: {
      type: Type.ARRAY,
      description: '6 practical travel handbook items covering Entry/Visa, Currency/Payment, SIM/4G, Local Transport, Weather/Packing, and Etiquette/Emergency.',
      items: {
        type: Type.OBJECT,
        properties: {
          section: { type: Type.STRING, description: 'Section name, e.g. "Nhập cảnh & Visa", "Tiền tệ & Thanh toán", "SIM & Kết nối", "Di chuyển nội địa", "Thời tiết & Hành lý", "Lưu ý & Khẩn cấp".' },
          title: { type: Type.STRING, description: 'Short actionable headline.' },
          content: { type: Type.STRING, description: 'Concrete, practical Vietnamese guidance (2-4 sentences).' },
        },
        required: ['section', 'title', 'content'],
      },
    },
    costs: {
      type: Type.ARRAY,
      description:
        'Comprehensive itemized trip cost estimates in VND covering the entire trip across 6 categories: Vé máy bay, Lưu trú, Ăn uống, Di chuyển, Tham quan & Trải nghiệm, and Visa, SIM & Khác.',
      items: {
        type: Type.OBJECT,
        properties: {
          category: {
            type: Type.STRING,
            description:
              'Must be one of: "Vé máy bay", "Lưu trú", "Ăn uống", "Di chuyển", "Tham quan & Trải nghiệm", "Visa, SIM & Khác".',
          },
          title: {
            type: Type.STRING,
            description:
              'Clear Vietnamese line item title, e.g. "Vé máy bay khứ hồi SGN – NRT" or "Khách sạn khu Shinjuku (5 đêm)".',
          },
          amountVnd: {
            type: Type.INTEGER,
            description:
              'Estimated cost as a non-negative integer in VND (e.g. 12500000 for 12.500.000đ).',
          },
          pricingBasis: {
            type: Type.STRING,
            description:
              'Must be "per_person" when amountVnd is per traveler (flights, food, tickets, visa/SIM) or "per_group" when shared by the whole group (hotel room, private car).',
          },
          notes: {
            type: Type.STRING,
            description: 'Short calculation explanation, e.g. "Bay thẳng khứ hồi / người" or "1 phòng đôi × 5 đêm".',
          },
        },
        required: ['category', 'title', 'amountVnd', 'pricingBasis', 'notes'],
      },
    },
  },
  required: ['tripTitle', 'summary', 'itinerary', 'places', 'handbook', 'costs'],
};

const EXTRACT_DOC_SCHEMA = {
  type: Type.OBJECT,
  properties: {
    documents: {
      type: Type.ARRAY,
      description: 'List of structured travel documents extracted from the pasted booking confirmation text.',
      items: {
        type: Type.OBJECT,
        properties: {
          docType: {
            type: Type.STRING,
            description: 'Must be one of: "Vé máy bay", "Khách sạn", "Bảo hiểm", "Khác".',
          },
          title: {
            type: Type.STRING,
            description: 'Short clear label, e.g. "VN300 · SGN → NRT" or "Hotel Gracery Shinjuku".',
          },
          bookingCode: {
            type: Type.STRING,
            description: 'PNR, confirmation number, or reservation ID (empty string if not present).',
          },
          provider: {
            type: Type.STRING,
            description: 'Airline, hotel brand, booking platform, or insurer.',
          },
          dateTime: {
            type: Type.STRING,
            description: 'Flight departure/arrival date & time or check-in/check-out dates.',
          },
          locationOrRoute: {
            type: Type.STRING,
            description: 'Flight route/terminal or hotel address.',
          },
          notes: {
            type: Type.STRING,
            description:
              'For flights, include ALL passenger names ("Hành khách: ...") and complete carry-on & checked baggage for the entire group ("Hành lý mỗi khách: ..." if uniform, or per-passenger "Hành lý: Name 1 (...); Name 2 (...)" if different). For hotels/others, include room type, cancellation deadline, or key remarks.',
          },
        },
        required: ['docType', 'title', 'bookingCode', 'provider', 'dateTime', 'locationOrRoute', 'notes'],
      },
    },
  },
  required: ['documents'],
};

app.get('/api/health', (_req, res) => {
  return res.json({ ok: true });
});

function extractSheetIdEnv(raw) {
  const trimmed = sanitizeText(raw, 240);
  if (!trimmed) return '';
  const match = trimmed.match(/\/spreadsheets\/d\/([a-zA-Z0-9-_]+)/);
  if (match && match[1]) return match[1];
  return /^[a-zA-Z0-9-_]{20,}$/.test(trimmed) ? trimmed : '';
}

app.get('/api/firebase-config', (_req, res) => {
  const defaultSheetId = extractSheetIdEnv(process.env.DEFAULT_GOOGLE_SHEET_ID);
  const envConfig = {
    apiKey: sanitizeText(process.env.FIREBASE_API_KEY, 200),
    authDomain: sanitizeText(process.env.FIREBASE_AUTH_DOMAIN, 200),
    projectId: sanitizeText(process.env.FIREBASE_PROJECT_ID, 200),
    storageBucket: sanitizeText(process.env.FIREBASE_STORAGE_BUCKET, 200),
    messagingSenderId: sanitizeText(process.env.FIREBASE_MESSAGING_SENDER_ID, 200),
    appId: sanitizeText(process.env.FIREBASE_APP_ID, 200),
  };

  if (envConfig.apiKey && envConfig.projectId) {
    return res.json({
      ...envConfig,
      authDomain: envConfig.authDomain || `${envConfig.projectId}.firebaseapp.com`,
      defaultSheetId,
    });
  }

  const configPath = path.join(__dirname, 'firebase-applet-config.json');
  try {
    if (!fs.existsSync(configPath)) {
      return res.status(404).json({ error: 'Chưa cấu hình đăng nhập Google cho ứng dụng này.' });
    }
    const raw = JSON.parse(fs.readFileSync(configPath, 'utf8'));
    return res.json({
      apiKey: raw.apiKey || '',
      authDomain: raw.authDomain || '',
      projectId: raw.projectId || '',
      storageBucket: raw.storageBucket || '',
      messagingSenderId: raw.messagingSenderId || '',
      appId: raw.appId || '',
      defaultSheetId,
    });
  } catch (err) {
    console.error('Failed to read firebase-applet-config.json:', err);
    return res.status(500).json({ error: 'Không đọc được cấu hình đăng nhập Google.' });
  }
});

app.post('/api/gemini/plan', async (req, res) => {
  const destinationName = sanitizeText(req.body?.destinationName, 100);
  const city = sanitizeText(req.body?.city, 140);
  const startDate = sanitizeText(req.body?.startDate, 20);
  const endDate = sanitizeText(req.body?.endDate, 20) || startDate;
  const travelers = sanitizeText(req.body?.travelers, 80) || '2 người';
  const budgetLevel = sanitizeText(req.body?.budgetLevel, 60) || 'Cân bằng';
  const travelStyle = sanitizeText(req.body?.travelStyle, 100) || 'Khám phá & Văn hóa';
  const notes = sanitizeText(req.body?.notes, 600);
  const originAirport = sanitizeText(req.body?.originAirport, 10);
  const destinationAirport = sanitizeText(req.body?.destinationAirport, 10);
  const holidayContext = sanitizeText(req.body?.holidayContext, 300);

  if (!destinationName || !/^\d{4}-\d{2}-\d{2}$/.test(startDate)) {
    return res.status(400).json({
      error: 'Vui lòng cung cấp điểm đến và ngày khởi hành hợp lệ trước khi tạo kế hoạch.',
    });
  }

  const ai = getGeminiClient();
  if (!ai) {
    return res.status(503).json({
      error: 'Chưa tìm thấy GEMINI_API_KEY trên máy chủ. Vui lòng kiểm tra trong mục Settings > Secrets.',
    });
  }

  const totalDays = calcTripDays(startDate, endDate);
  const itineraryDayCap = Math.min(totalDays, 10);

  const prompt = [
    `Hãy lập kế hoạch du lịch chi tiết bằng tiếng Việt cho chuyến đi sau:`,
    `- Quốc gia / Điểm đến: ${destinationName}`,
    `- Thành phố / Khu vực trọng tâm: ${city || destinationName}`,
    `- Thời gian: từ ${startDate} đến ${endDate} (${totalDays} ngày)`,
    originAirport && destinationAirport ? `- Chặng bay dự kiến: ${originAirport} → ${destinationAirport}` : '',
    `- Số người: ${travelers}`,
    `- Ngân sách: ${budgetLevel}`,
    `- Phong cách chuyến đi: ${travelStyle}`,
    holidayContext ? `- Bối cảnh lễ / cao điểm từ Lịch Né Đông: ${holidayContext}` : '',
    notes ? `- Yêu cầu bổ sung của người đi: ${notes}` : '',
    '',
    `Yêu cầu đầu ra:`,
    `1. Lịch trình (itinerary): Lập lịch chi tiết cho ${itineraryDayCap} ngày${totalDays > itineraryDayCap ? ` (tóm lược hợp lý cho chặng ${totalDays} ngày)` : ''}, mỗi ngày 3–4 mốc giờ thực tế, sắp xếp theo cụm địa lý gần nhau để tiết kiệm di chuyển, kèm mẹo né đông đúng khung giờ và chi phí dự kiến quy đổi sang VND.`,
    `2. Địa điểm nên đến (places): 7–9 địa điểm nổi bật (kết hợp tham quan, ẩm thực địa phương, trải nghiệm), nêu rõ khu vực và khung giờ đẹp ít đông.`,
    `3. Cẩm nang điểm đến (handbook): Đủ 6 hạng mục thiết yếu cho du khách Việt Nam đi ${destinationName} (Nhập cảnh & Visa, Tiền tệ & Thanh toán, SIM & Kết nối, Di chuyển nội địa, Thời tiết & Hành lý theo đúng mùa tháng ${startDate.slice(5, 7)}, Lưu ý văn hóa & Số khẩn cấp).`,
    `4. Chi phí dự kiến toàn chuyến đi (costs): 8–12 khoản chi thực tế bằng số nguyên VND (amountVnd) theo đúng mức ngân sách "${budgetLevel}" và số lượng "${travelers}", bao phủ đủ 6 nhóm ("Vé máy bay", "Lưu trú", "Ăn uống", "Di chuyển", "Tham quan & Trải nghiệm", "Visa, SIM & Khác"). Ghi rõ pricingBasis là "per_person" cho khoản tính theo từng người (vé máy bay, ăn uống, vé tham quan, visa/SIM) hoặc "per_group" cho khoản dùng chung cả đoàn (phòng khách sạn, thuê xe riêng).`,
    `Giọng văn gọn gàng, thực dụng, chính xác, không sáo rỗng.`,
  ]
    .filter(Boolean)
    .join('\n');

  try {
    const response = await generateWithRetry(ai, {
      model: GEMINI_MODEL,
      contents: prompt,
      config: {
        systemInstruction:
          'Bạn là chuyên gia lập kế hoạch du lịch thực chiến cho du khách Việt Nam. Luôn trả về JSON hợp lệ theo schema được yêu cầu, thông tin cụ thể, địa danh có thật, chi phí ước tính hợp lý bằng VND, ưu tiên mẹo di chuyển thuận tiện và né khung giờ đông đúc.',
        responseMimeType: 'application/json',
        responseSchema: PLAN_RESPONSE_SCHEMA,
      },
    });

    const rawJson = (response.text ?? '{}').trim();
    const parsed = JSON.parse(rawJson);
    return res.json({
      tripTitle: sanitizeText(parsed.tripTitle, 160) || `${city || destinationName} (${totalDays} ngày)`,
      summary: sanitizeText(parsed.summary, 400),
      itinerary: Array.isArray(parsed.itinerary) ? parsed.itinerary : [],
      places: Array.isArray(parsed.places) ? parsed.places : [],
      handbook: Array.isArray(parsed.handbook) ? parsed.handbook : [],
      costs: Array.isArray(parsed.costs) ? parsed.costs : [],
    });
  } catch (err) {
    console.error('Gemini plan generation failed:', err);
    const { httpStatus, message } = formatGeminiError(err);
    return res.status(httpStatus).json({ error: message });
  }
});

app.post('/api/gemini/extract-document', async (req, res) => {
  const rawText = sanitizeText(req.body?.rawText, 12000);
  const destinationName = sanitizeText(req.body?.destinationName, 100);
  const startDate = sanitizeText(req.body?.startDate, 20);
  const endDate = sanitizeText(req.body?.endDate, 20);

  if (rawText.length < 10) {
    return res.status(400).json({
      error: 'Vui lòng dán nội dung vé máy bay hoặc xác nhận đặt phòng khách sạn (tối thiểu 10 ký tự).',
    });
  }

  const ai = getGeminiClient();
  if (!ai) {
    return res.status(503).json({
      error: 'Chưa tìm thấy GEMINI_API_KEY trên máy chủ. Vui lòng kiểm tra trong mục Settings > Secrets.',
    });
  }

  const prompt = [
    `Hãy trích xuất toàn bộ thông tin vé máy bay, đặt phòng khách sạn, bảo hiểm du lịch hoặc giấy tờ đặt chỗ từ nội dung sau thành danh sách thẻ có cấu trúc bằng tiếng Việt:`,
    destinationName ? `Bối cảnh chuyến đi: ${destinationName}${startDate ? ` (${startDate} – ${endDate || startDate})` : ''}.` : '',
    '',
    '--- NỘI DUNG NGƯỜI DÙNG DÁN ---',
    rawText,
    '--- HẾT NỘI DUNG ---',
    '',
    'Chỉ trích xuất thông tin thực sự có trong văn bản (không tự bịa mã đặt chỗ hoặc giờ bay). Nếu có nhiều chặng bay hoặc nhiều đặt phòng, tách thành từng mục riêng trong mảng documents.',
    'Với vé máy bay: luôn ghi đầy đủ danh sách TẤT CẢ hành khách ("Hành khách: ...") và TOÀN BỘ hành lý xách tay + ký gửi của cả đoàn trong trường notes (ghi "Hành lý mỗi khách: ..." nếu tất cả hành khách giống nhau, hoặc ghi riêng từng khách "Hành lý: Tên 1 (...); Tên 2 (...)" nếu từng người có mức hành lý khác nhau).',
    'Với khách sạn: ghi rõ ngày giờ nhận/trả phòng trong dateTime (VD: "02/04/2026 15:00 – 06/04/2026 11:00 (4 đêm)"), địa chỉ đầy đủ trong locationOrRoute, và ghi khách lưu trú, loại phòng, bữa sáng, chính sách hủy/thanh toán, mã PIN (nếu có) trong notes.',
  ]
    .filter(Boolean)
    .join('\n');

  try {
    const response = await generateWithRetry(ai, {
      model: GEMINI_MODEL,
      contents: prompt,
      config: {
        systemInstruction:
          'Bạn là trợ lý trích xuất dữ liệu đặt chỗ du lịch chính xác. Luôn trả về JSON theo schema, phân loại docType đúng một trong 4 giá trị: "Vé máy bay", "Khách sạn", "Bảo hiểm", "Khác". Không bịa đặt thông tin không có trong văn bản gốc.',
        responseMimeType: 'application/json',
        responseSchema: EXTRACT_DOC_SCHEMA,
      },
    });

    const rawJson = (response.text ?? '{}').trim();
    const parsed = JSON.parse(rawJson);
    const docs = Array.isArray(parsed.documents) ? parsed.documents : [];
    return res.json({ documents: docs });
  } catch (err) {
    console.error('Gemini document extraction failed:', err);
    const { httpStatus, message } = formatGeminiError(err);
    return res.status(httpStatus).json({ error: message });
  }
});

const FALLBACK_VND_RATES = {
  VND: 1,
  THB: 750,
  JPY: 168,
  KRW: 18.2,
  TWD: 790,
  SGD: 19200,
  MYR: 5750,
  IDR: 1.6,
  CNY: 3550,
  EUR: 27500,
  USD: 25400,
  HKD: 3270,
  AUD: 16600,
  GBP: 32200,
};

const FX_CACHE_TTL_MS = 6 * 60 * 60 * 1000;
const fxRateCache = new Map();

function roundFxRate(rate) {
  if (!Number.isFinite(rate) || rate <= 0) return 0;
  if (rate < 10) return Math.round(rate * 100) / 100;
  if (rate < 100) return Math.round(rate * 10) / 10;
  return Math.round(rate);
}

app.get('/api/exchange-rate', async (req, res) => {
  const from = String(req.query?.from || '')
    .trim()
    .toUpperCase();
  const to = String(req.query?.to || 'VND')
    .trim()
    .toUpperCase();

  if (!Object.prototype.hasOwnProperty.call(FALLBACK_VND_RATES, from) || to !== 'VND') {
    return res.status(400).json({
      error: 'Mã tiền tệ không được hỗ trợ.',
    });
  }

  if (from === 'VND') {
    return res.json({
      from: 'VND',
      to: 'VND',
      rate: 1,
      source: 'fixed',
      updatedAt: new Date().toISOString(),
    });
  }

  const cacheKey = `${from}_${to}`;
  const cached = fxRateCache.get(cacheKey);
  if (cached && Date.now() - cached.fetchedAt < FX_CACHE_TTL_MS) {
    return res.json({
      from,
      to,
      rate: cached.rate,
      source: cached.source,
      updatedAt: cached.updatedAt,
    });
  }

  try {
    const upstream = await fetch(`https://open.er-api.com/v6/latest/${encodeURIComponent(from)}`, {
      signal: AbortSignal.timeout(4500),
      headers: { Accept: 'application/json' },
    });
    if (upstream.ok) {
      const data = await upstream.json();
      const rawRate = Number(data?.rates?.VND);
      const rounded = roundFxRate(rawRate);
      if (rounded > 0) {
        const updatedAt =
          typeof data?.time_last_update_utc === 'string' && data.time_last_update_utc
            ? new Date(data.time_last_update_utc).toISOString()
            : new Date().toISOString();
        fxRateCache.set(cacheKey, {
          rate: rounded,
          source: 'live',
          updatedAt,
          fetchedAt: Date.now(),
        });
        return res.json({
          from,
          to,
          rate: rounded,
          source: 'live',
          updatedAt,
        });
      }
    }
  } catch (err) {
    console.warn(`FX rate lookup failed for ${from}->VND, using fallback:`, err?.message || err);
  }

  return res.json({
    from,
    to,
    rate: FALLBACK_VND_RATES[from],
    source: 'fallback',
    updatedAt: new Date().toISOString(),
  });
});

app.use(
  express.static(__dirname, {
    dotfiles: 'deny',
    index: 'index.html',
    setHeaders: (res, filePath) => {
      if (filePath.endsWith('.csv')) {
        res.setHeader('Content-Type', 'text/csv; charset=utf-8');
      }
    },
  })
);

app.use((req, res) => {
  if (req.path.startsWith('/api/')) {
    return res.status(404).json({ error: 'API endpoint not found.' });
  }
  if (req.method === 'GET') {
    return res.sendFile(path.join(__dirname, 'index.html'));
  }
  return res.status(404).send('Not Found');
});

app.listen(PORT, HOST, () => {
  console.log(`Server listening on http://${HOST}:${PORT}`);
});
