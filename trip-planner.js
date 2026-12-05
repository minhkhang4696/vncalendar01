import { initializeApp, getApps } from 'https://www.gstatic.com/firebasejs/11.6.1/firebase-app.js';
import {
  getAuth,
  setPersistence,
  browserLocalPersistence,
  signInWithPopup,
  GoogleAuthProvider,
  onAuthStateChanged,
  signOut,
} from 'https://www.gstatic.com/firebasejs/11.6.1/firebase-auth.js';

const SCOPES = [
  'https://www.googleapis.com/auth/spreadsheets',
];

const DEFAULT_SHEET_TITLE = 'Lịch Né Đông - Kế Hoạch Chuyến Đi';
const LAST_SHEET_ID_PREFIX = 'lnd_sheet_id_';
const LEGACY_SHEET_ID_KEY = 'lnd_last_spreadsheet_id';
const WORKSPACE_CACHE_PREFIX = 'lnd_workspace_cache_v1_';
const ISO_DATE_PATTERN = /^\d{4}-\d{2}-\d{2}$/;

const SHEET_TABS = {
  Trips: [
    'trip_id',
    'title',
    'destination_id',
    'destination_name',
    'city',
    'start_date',
    'end_date',
    'travelers',
    'budget_level',
    'travel_style',
    'notes',
    'updated_at',
  ],
  Wallet: [
    'trip_id',
    'item_id',
    'doc_type',
    'title',
    'booking_code',
    'provider',
    'date_time',
    'location_or_route',
    'notes',
  ],
  Itinerary: [
    'trip_id',
    'item_id',
    'day_number',
    'date',
    'time_slot',
    'activity',
    'location',
    'estimated_cost',
    'notes',
  ],
  Places: [
    'trip_id',
    'item_id',
    'name',
    'category',
    'area',
    'best_time',
    'description',
  ],
  Handbook: [
    'trip_id',
    'item_id',
    'section',
    'title',
    'content',
  ],
  Costs: [
    'trip_id',
    'item_id',
    'category',
    'title',
    'amount_vnd',
    'pricing_basis',
    'notes',
  ],
  TripBudgets: [
    'trip_id',
    'budget_vnd',
    'default_currency',
    'exchange_rate',
    'notes',
    'updated_at',
  ],
  ActualExpenses: [
    'trip_id',
    'expense_id',
    'expense_date',
    'category',
    'title',
    'currency',
    'amount_original',
    'exchange_rate',
    'amount_vnd',
    'payment_method',
    'notes',
    'created_at',
  ],
};

const TAB_NAMES = Object.keys(SHEET_TABS);

const DEFAULT_CITY_BY_DESTINATION = {
  all: 'Tokyo – Kyoto',
  vn: 'Đà Nẵng – Hội An',
  jp: 'Tokyo – Kyoto',
  kr: 'Seoul – Busan',
  tw: 'Đài Bắc – Đài Trung',
  th: 'Bangkok – Chiang Mai',
  bali: 'Bali (Ubud – Seminyak)',
  sg: 'Singapore',
  my: 'Kuala Lumpur – Penang',
  id: 'Bali (Ubud – Seminyak)',
  cn: 'Thượng Hải – Hàng Châu',
  eu: 'Paris – Thụy Sĩ',
};

const CITY_BY_AIRPORT = {
  SGN: 'TP. Hồ Chí Minh',
  HAN: 'Hà Nội – Ninh Bình',
  DAD: 'Đà Nẵng – Hội An',
  PQC: 'Phú Quốc',
  CXR: 'Nha Trang',
  DLI: 'Đà Lạt',
  HUI: 'Huế',
  HPH: 'Hải Phòng – Cát Bà',
  VCA: 'Cần Thơ – Miền Tây',
  ICN: 'Seoul',
  PUS: 'Busan',
  CJU: 'Đảo Jeju',
  NRT: 'Tokyo – Phú Sĩ',
  HND: 'Tokyo – Yokohama',
  KIX: 'Osaka – Kyoto',
  FUK: 'Fukuoka – Kyushu',
  CTS: 'Sapporo – Hokkaido',
  TPE: 'Đài Bắc – Cửu Phần',
  KHH: 'Cao Hùng – Đài Nam',
  RMQ: 'Đài Trung – Nhật Nguyệt Đàm',
  BKK: 'Bangkok',
  DMK: 'Bangkok',
  CNX: 'Chiang Mai',
  HKT: 'Phuket',
  SIN: 'Singapore',
  KUL: 'Kuala Lumpur',
  PEN: 'Penang',
  BKI: 'Kota Kinabalu',
  DPS: 'Bali (Ubud – Uluwatu)',
  PVG: 'Thượng Hải – Tô Châu',
  PEK: 'Bắc Kinh',
  CAN: 'Quảng Châu',
  CTU: 'Thành Đô',
  CDG: 'Paris',
  FRA: 'Frankfurt – Munich',
  AMS: 'Amsterdam',
  FCO: 'Rome – Florence',
  LHR: 'London',
};

const DOC_TYPES = ['Vé máy bay', 'Khách sạn', 'Bảo hiểm', 'Khác'];
const TRAVELER_OPTIONS = ['1 người', '2 người', 'Nhóm 3–4 người', 'Gia đình có trẻ nhỏ', 'Nhóm 5+ người'];
const BUDGET_OPTIONS = ['Tiết kiệm', 'Cân bằng', 'Thoải mái'];
const STYLE_OPTIONS = [
  'Khám phá & Văn hóa',
  'Ẩm thực địa phương',
  'Nghỉ dưỡng chậm',
  'Mua sắm & Thành phố',
  'Thiên nhiên & Trải nghiệm',
];
const PLACE_CATEGORY_OPTIONS = ['Tham quan', 'Ẩm thực', 'Mua sắm', 'Trải nghiệm', 'Nghỉ dưỡng'];
const HANDBOOK_SECTIONS = [
  'Nhập cảnh & Visa',
  'Tiền tệ & Thanh toán',
  'SIM & Kết nối',
  'Di chuyển nội địa',
  'Thời tiết & Hành lý',
  'Lưu ý & Khẩn cấp',
];
const COST_CATEGORIES = [
  'Vé máy bay',
  'Lưu trú',
  'Ăn uống',
  'Di chuyển',
  'Tham quan & Trải nghiệm',
  'Visa, SIM & Khác',
];
const COST_CATEGORY_COLORS = {
  'Vé máy bay': '#171913',
  'Lưu trú': '#506e24',
  'Ăn uống': '#c97b18',
  'Di chuyển': '#2d6a7a',
  'Tham quan & Trải nghiệm': '#7b5c9e',
  'Visa, SIM & Khác': '#8b9282',
};
const COST_BASIS_OPTIONS = [
  { value: 'per_person', label: 'Theo người' },
  { value: 'per_group', label: 'Cả đoàn / Dùng chung' },
];

const EXPENSE_CATEGORIES = [
  'Ăn uống ẩm thực',
  'Di chuyển',
  'Lưu trú / Khách sạn',
  'Tham quan & Trải nghiệm',
  'Mua sắm & Quà',
  'Vé máy bay',
  'Visa, SIM & Khác',
];

const EXPENSE_CATEGORY_COLORS = {
  'Ăn uống ẩm thực': '#c97b18',
  'Di chuyển': '#2d6a7a',
  'Lưu trú / Khách sạn': '#506e24',
  'Tham quan & Trải nghiệm': '#7b5c9e',
  'Mua sắm & Quà': '#b45309',
  'Vé máy bay': '#171913',
  'Visa, SIM & Khác': '#6b7280',
};

const PAYMENT_METHODS = [
  'Tiền mặt (ngoại tệ)',
  'Tiền mặt (VNĐ)',
  'Thẻ tín dụng / Debit',
  'Ví điện tử / QR',
  'Chuyển khoản',
];

const DESTINATION_CURRENCY_MAP = {
  all: 'VND',
  vn: 'VND',
  th: 'THB',
  jp: 'JPY',
  kr: 'KRW',
  tw: 'TWD',
  sg: 'SGD',
  my: 'MYR',
  bali: 'IDR',
  id: 'IDR',
  cn: 'CNY',
  eu: 'EUR',
};

const CURRENCIES = {
  VND: {
    code: 'VND',
    symbol: 'đ',
    label: 'VNĐ (Việt Nam)',
    fallbackRate: 1,
    quickChips: [
      { label: '+10k', add: 10000 },
      { label: '+20k', add: 20000 },
      { label: '+50k', add: 50000 },
      { label: '+100k', add: 100000 },
      { label: '+200k', add: 200000 },
      { label: '+500k', add: 500000 },
      { label: '+1tr', add: 1000000 },
    ],
  },
  THB: {
    code: 'THB',
    symbol: '฿',
    label: 'THB (Baht Thái)',
    fallbackRate: 750,
    quickChips: [
      { label: '+1 ฿', add: 1 },
      { label: '+2 ฿', add: 2 },
      { label: '+5 ฿', add: 5 },
      { label: '+10 ฿', add: 10 },
      { label: '+50 ฿', add: 50 },
      { label: '+100 ฿', add: 100 },
      { label: '+200 ฿', add: 200 },
      { label: '+500 ฿', add: 500 },
      { label: '+1.000 ฿', add: 1000 },
    ],
  },
  JPY: {
    code: 'JPY',
    symbol: '¥',
    label: 'JPY (Yên Nhật)',
    fallbackRate: 168,
    quickChips: [
      { label: '+100 ¥', add: 100 },
      { label: '+200 ¥', add: 200 },
      { label: '+500 ¥', add: 500 },
      { label: '+1.000 ¥', add: 1000 },
      { label: '+2.000 ¥', add: 2000 },
      { label: '+5.000 ¥', add: 5000 },
      { label: '+10.000 ¥', add: 10000 },
    ],
  },
  KRW: {
    code: 'KRW',
    symbol: '₩',
    label: 'KRW (Won Hàn)',
    fallbackRate: 18.2,
    quickChips: [
      { label: '+1.000 ₩', add: 1000 },
      { label: '+2.000 ₩', add: 2000 },
      { label: '+5.000 ₩', add: 5000 },
      { label: '+10.000 ₩', add: 10000 },
      { label: '+20.000 ₩', add: 20000 },
      { label: '+50.000 ₩', add: 50000 },
      { label: '+100.000 ₩', add: 100000 },
    ],
  },
  TWD: {
    code: 'TWD',
    symbol: 'NT$',
    label: 'TWD (Đài tệ)',
    fallbackRate: 790,
    quickChips: [
      { label: '+10', add: 10 },
      { label: '+50', add: 50 },
      { label: '+100', add: 100 },
      { label: '+200', add: 200 },
      { label: '+500', add: 500 },
      { label: '+1.000', add: 1000 },
    ],
  },
  SGD: {
    code: 'SGD',
    symbol: 'S$',
    label: 'SGD (Đô Sing)',
    fallbackRate: 19200,
    quickChips: [
      { label: '+1', add: 1 },
      { label: '+2', add: 2 },
      { label: '+5', add: 5 },
      { label: '+10', add: 10 },
      { label: '+20', add: 20 },
      { label: '+50', add: 50 },
      { label: '+100', add: 100 },
    ],
  },
  MYR: {
    code: 'MYR',
    symbol: 'RM',
    label: 'MYR (Ringgit)',
    fallbackRate: 5750,
    quickChips: [
      { label: '+1', add: 1 },
      { label: '+5', add: 5 },
      { label: '+10', add: 10 },
      { label: '+20', add: 20 },
      { label: '+50', add: 50 },
      { label: '+100', add: 100 },
      { label: '+200', add: 200 },
    ],
  },
  IDR: {
    code: 'IDR',
    symbol: 'Rp',
    label: 'IDR (Rupiah)',
    fallbackRate: 1.6,
    quickChips: [
      { label: '+10k', add: 10000 },
      { label: '+20k', add: 20000 },
      { label: '+50k', add: 50000 },
      { label: '+100k', add: 100000 },
      { label: '+200k', add: 200000 },
      { label: '+500k', add: 500000 },
    ],
  },
  CNY: {
    code: 'CNY',
    symbol: '¥',
    label: 'CNY (Nhân dân tệ)',
    fallbackRate: 3550,
    quickChips: [
      { label: '+5 ¥', add: 5 },
      { label: '+10 ¥', add: 10 },
      { label: '+20 ¥', add: 20 },
      { label: '+50 ¥', add: 50 },
      { label: '+100 ¥', add: 100 },
      { label: '+200 ¥', add: 200 },
      { label: '+500 ¥', add: 500 },
    ],
  },
  EUR: {
    code: 'EUR',
    symbol: '€',
    label: 'EUR (Euro)',
    fallbackRate: 27500,
    quickChips: [
      { label: '+1 €', add: 1 },
      { label: '+2 €', add: 2 },
      { label: '+5 €', add: 5 },
      { label: '+10 €', add: 10 },
      { label: '+20 €', add: 20 },
      { label: '+50 €', add: 50 },
      { label: '+100 €', add: 100 },
    ],
  },
  USD: {
    code: 'USD',
    symbol: '$',
    label: 'USD (Đô Mỹ)',
    fallbackRate: 25400,
    quickChips: [
      { label: '+1 $', add: 1 },
      { label: '+2 $', add: 2 },
      { label: '+5 $', add: 5 },
      { label: '+10 $', add: 10 },
      { label: '+20 $', add: 20 },
      { label: '+50 $', add: 50 },
      { label: '+100 $', add: 100 },
    ],
  },
};

const CURRENCY_CODES = Object.keys(CURRENCIES);

function getCurrencyMeta(code) {
  const upper = String(code || 'VND').trim().toUpperCase();
  return CURRENCIES[upper] || CURRENCIES.VND;
}

function getDefaultCurrencyForDestination(destinationId, destinationName = '') {
  const id = String(destinationId || '').trim().toLowerCase();
  if (DESTINATION_CURRENCY_MAP[id]) {
    return DESTINATION_CURRENCY_MAP[id];
  }
  const name = String(destinationName || '').toLowerCase();
  if (/thái|bangkok|phuket|chiang mai/.test(name)) return 'THB';
  if (/nhật|tokyo|osaka|kyoto/.test(name)) return 'JPY';
  if (/hàn|seoul|busan|jeju/.test(name)) return 'KRW';
  if (/đài loan|đài bắc|taipei/.test(name)) return 'TWD';
  if (/singapore/.test(name)) return 'SGD';
  if (/malaysia|kuala lumpur/.test(name)) return 'MYR';
  if (/bali|indonesia/.test(name)) return 'IDR';
  if (/trung quốc|thượng hải|bắc kinh/.test(name)) return 'CNY';
  if (/châu âu|paris|pháp|ý|đức|thụy sĩ/.test(name)) return 'EUR';
  return 'VND';
}

function normalizeExpenseCategory(raw) {
  const text = String(raw || '').trim();
  if (EXPENSE_CATEGORIES.includes(text)) {
    return text;
  }
  const lower = text.toLowerCase();
  if (/ăn|ẩm thực|uống|quán|nhà hàng|cafe|cà phê|trà/.test(lower)) return 'Ăn uống ẩm thực';
  if (/di chuyển|grab|taxi|tàu|metro|xe|bus|sân bay/.test(lower)) return 'Di chuyển';
  if (/lưu trú|khách sạn|hotel|resort|homestay|phòng/.test(lower)) return 'Lưu trú / Khách sạn';
  if (/tham quan|vé vào|trải nghiệm|tour|vui chơi|bảo tàng/.test(lower)) return 'Tham quan & Trải nghiệm';
  if (/mua sắm|quà|shopping|siêu thị|mỹ phẩm/.test(lower)) return 'Mua sắm & Quà';
  if (/máy bay|flight|vé bay/.test(lower)) return 'Vé máy bay';
  return 'Visa, SIM & Khác';
}

function parseDecimalAmount(raw) {
  if (typeof raw === 'number') {
    return Number.isFinite(raw) && raw >= 0 ? raw : 0;
  }
  const cleaned = String(raw ?? '')
    .trim()
    .replace(/\s+/g, '')
    .replace(/,/g, '.');
  if (!cleaned) return 0;
  const num = Number.parseFloat(cleaned);
  return Number.isFinite(num) && num >= 0 ? num : 0;
}

function formatOriginalAmount(amount, currencyCode) {
  const meta = getCurrencyMeta(currencyCode);
  const num = Number(amount);
  const safe = Number.isFinite(num) && num >= 0 ? num : 0;
  const formatted = Number.isInteger(safe)
    ? VND_FORMATTER.format(safe)
    : new Intl.NumberFormat('vi-VN', { maximumFractionDigits: 2 }).format(safe);
  return meta.code === 'VND' ? `${formatted} đ` : `${formatted} ${meta.symbol}`;
}

function computeConvertedVnd(amountOriginal, currencyCode, exchangeRate) {
  const amt = parseDecimalAmount(amountOriginal);
  if (amt <= 0) return 0;
  const code = getCurrencyMeta(currencyCode).code;
  if (code === 'VND') {
    return Math.round(amt);
  }
  const rate = parseDecimalAmount(exchangeRate) || getCurrencyMeta(code).fallbackRate;
  return Math.round(amt * rate);
}

function getTodayIsoDate() {
  const now = new Date();
  const y = now.getFullYear();
  const m = String(now.getMonth() + 1).padStart(2, '0');
  const d = String(now.getDate()).padStart(2, '0');
  return `${y}-${m}-${d}`;
}

const VND_FORMATTER = new Intl.NumberFormat('vi-VN');

function formatVnd(amount) {
  const num = Number(amount);
  const safe = Number.isFinite(num) && num > 0 ? Math.round(num) : 0;
  return `${VND_FORMATTER.format(safe)}đ`;
}

function normalizeCostCategory(raw) {
  const text = String(raw || '').trim();
  if (COST_CATEGORIES.includes(text)) {
    return text;
  }
  const lower = text.toLowerCase();
  if (/máy bay|flight|vé bay|hàng không|chuyến bay/.test(lower)) return 'Vé máy bay';
  if (/lưu trú|khách sạn|hotel|resort|homestay|phòng|nhà nghỉ/.test(lower)) return 'Lưu trú';
  if (/ăn|ẩm thực|food|uống|nhà hàng|cà phê|cafe|bữa/.test(lower)) return 'Ăn uống';
  if (/di chuyển|tàu|xe|metro|grab|taxi|sân bay|bus|transport/.test(lower)) return 'Di chuyển';
  if (/tham quan|vé vào|trải nghiệm|tour|vui chơi|bảo tàng|ticket|hoạt động/.test(lower)) {
    return 'Tham quan & Trải nghiệm';
  }
  return 'Visa, SIM & Khác';
}

function normalizePricingBasis(raw) {
  const lower = String(raw || '').trim().toLowerCase();
  if (
    lower === 'per_group' ||
    lower === 'group' ||
    lower === 'shared' ||
    lower === 'total' ||
    /cả đoàn|dùng chung|theo nhóm|theo phòng|phòng/.test(lower)
  ) {
    return 'per_group';
  }
  return 'per_person';
}

function parseSingleVndToken(token) {
  const s = String(token || '').trim().toLowerCase();
  if (!s || /miễn phí|free|0đ/.test(s)) {
    return 0;
  }
  // Match shorthand like "4,5 triệu", "4.5tr", "350k", "350 nghìn"
  const unitMatch = s.match(/(\d+(?:[.,]\d+)?)\s*(triệu|trieu|tr|tỷ|ty|nghìn|nghin|ngàn|ngan|k)\b/);
  if (unitMatch) {
    const val = Number.parseFloat(unitMatch[1].replace(',', '.'));
    const unit = unitMatch[2];
    if (!Number.isFinite(val)) return 0;
    if (unit === 'tỷ' || unit === 'ty') return Math.round(val * 1_000_000_000);
    if (unit === 'triệu' || unit === 'trieu' || unit === 'tr') return Math.round(val * 1_000_000);
    return Math.round(val * 1_000);
  }
  // Standard integer / thousand-separated number like "4.500.000đ" or "4,500,000 VND"
  const digitsOnly = s.replace(/[^\d]/g, '');
  if (!digitsOnly) return 0;
  const parsed = Number.parseInt(digitsOnly, 10);
  return Number.isFinite(parsed) && parsed > 0 ? parsed : 0;
}

function parseVndAmount(raw) {
  if (typeof raw === 'number') {
    return Number.isFinite(raw) && raw > 0 ? Math.round(raw) : 0;
  }
  const text = String(raw ?? '').trim();
  if (!text || /miễn phí|free/i.test(text)) {
    return 0;
  }
  // Handle ranges like "300.000 - 500.000đ" or "2 - 3 triệu"
  const rangeParts = text.split(/\s*[–—-]\s*/).filter(Boolean);
  if (rangeParts.length === 2) {
    const leftText = rangeParts[0];
    const rightText = rangeParts[1];
    // Propagate unit from right side if left side is bare number (e.g. "2 - 3 triệu")
    const rightUnit = rightText.toLowerCase().match(/(triệu|trieu|tr|nghìn|nghin|ngàn|ngan|k)\b/);
    const leftResolved =
      rightUnit && !/(triệu|trieu|tr|nghìn|nghin|ngàn|ngan|k)\b/i.test(leftText) && /^\d+(?:[.,]\d+)?$/.test(leftText.trim())
        ? `${leftText} ${rightUnit[1]}`
        : leftText;
    const a = parseSingleVndToken(leftResolved);
    const b = parseSingleVndToken(rightText);
    if (a > 0 && b > 0) {
      return Math.round((a + b) / 2);
    }
  }
  return parseSingleVndToken(text);
}

function inferTravelerCount(travelersLabel) {
  const text = String(travelersLabel || '').trim();
  if (text === '1 người') return 1;
  if (text === '2 người') return 2;
  if (text === 'Nhóm 3–4 người') return 4;
  if (text === 'Gia đình có trẻ nhỏ') return 4;
  if (text === 'Nhóm 5+ người') return 5;
  const match = text.match(/(\d+)/);
  if (match) {
    const num = Number.parseInt(match[1], 10);
    if (Number.isFinite(num) && num >= 1) {
      return Math.min(20, num);
    }
  }
  return 2;
}

function getTripYearLabel(item) {
  const extractYear = (dateStr) => {
    const match = String(dateStr || '').trim().match(/^(\d{4})-/);
    return match ? match[1] : '';
  };
  let startYear = extractYear(item?.startDate);
  const endYear = extractYear(item?.endDate);
  if (!startYear && Array.isArray(item?.itinerary)) {
    const firstDated = item.itinerary.find((entry) => extractYear(entry?.date));
    if (firstDated) {
      startYear = extractYear(firstDated.date);
    }
  }
  if (!startYear && endYear) {
    startYear = endYear;
  }
  if (!startYear) {
    return '';
  }
  if (endYear && endYear !== startYear) {
    return `${startYear}–${endYear}`;
  }
  return startYear;
}

function appendTripYear(baseLabel, item) {
  const cleanBase = String(baseLabel || '').trim();
  if (!cleanBase) {
    return '';
  }
  const yearLabel = getTripYearLabel(item);
  if (!yearLabel) {
    return cleanBase;
  }
  const primaryYear = yearLabel.slice(0, 4);
  if (new RegExp(`\\b${primaryYear}\\b`).test(cleanBase)) {
    return cleanBase;
  }
  return `${cleanBase} ${yearLabel}`;
}

function getTripCityDisplayLabel(item) {
  const city = String(item?.city || '').trim();
  if (city) {
    return appendTripYear(city, item);
  }
  const rawTitle = String(item?.title || '').trim();
  if (rawTitle) {
    const stripped = rawTitle
      .replace(/\s+\d+\s*(ngày|n\d+đ|đêm).*$/i, '')
      .replace(/\s*[-–—|:]\s*(lịch trình|kế hoạch|du lịch).*$/i, '')
      .trim();
    if (stripped) {
      return appendTripYear(stripped, item);
    }
    return appendTripYear(rawTitle, item);
  }
  const fallback = String(item?.destinationName || '').trim();
  return fallback ? appendTripYear(fallback, item) : 'Chuyến đi chưa đặt tên';
}

const TRIP_FLAG_SVGS = {
  all: '<svg class="country-flag-svg country-flag-svg-all" viewBox="0 0 24 24" fill="none" aria-hidden="true"><circle cx="12" cy="12" r="9" stroke="currentColor" stroke-width="2"/><path d="M3 12h18M12 3a15 15 0 010 18M12 3a15 15 0 000 18" stroke="currentColor" stroke-width="1.5"/></svg>',
  vn: '<svg class="country-flag-svg" viewBox="0 0 30 20" aria-hidden="true"><rect width="30" height="20" fill="#da251d"/><path d="m15 3 1.7 5.2h5.5l-4.45 3.2 1.7 5.2-4.45-3.2-4.45 3.2 1.7-5.2-4.45-3.2h5.5z" fill="#ffdf00"/></svg>',
  kr: '<svg class="country-flag-svg" viewBox="0 0 30 20" aria-hidden="true"><rect width="30" height="20" fill="#fff"/><path d="M15 5a5 5 0 0 1 0 10 2.5 2.5 0 0 0 0-5 2.5 2.5 0 0 1 0-5" fill="#cd2e3a"/><path d="M15 15a5 5 0 0 1 0-10 2.5 2.5 0 0 0 0 5 2.5 2.5 0 0 1 0 5" fill="#0047a0"/></svg>',
  jp: '<svg class="country-flag-svg" viewBox="0 0 30 20" aria-hidden="true"><rect width="30" height="20" fill="#fff"/><circle cx="15" cy="10" r="5.5" fill="#bc002d"/></svg>',
  tw: '<svg class="country-flag-svg" viewBox="0 0 30 20" aria-hidden="true"><rect width="30" height="20" fill="#fe0000"/><rect width="13" height="10" fill="#000095"/><circle cx="6.5" cy="5" r="2.6" fill="#fff"/><circle cx="6.5" cy="5" r="1.35" fill="#000095"/></svg>',
  th: '<svg class="country-flag-svg" viewBox="0 0 30 20" aria-hidden="true"><rect width="30" height="20" fill="#a51931"/><rect y="4" width="30" height="12" fill="#fff"/><rect y="7" width="30" height="6" fill="#2d2a4a"/></svg>',
  id: '<svg class="country-flag-svg" viewBox="0 0 30 20" aria-hidden="true"><rect width="30" height="10" fill="#ce1126"/><rect y="10" width="30" height="10" fill="#fff"/></svg>',
  cn: '<svg class="country-flag-svg" viewBox="0 0 30 20" aria-hidden="true"><rect width="30" height="20" fill="#de2910"/><path d="m7 3 .9 2.7h2.9L8.5 7.4l.9 2.7L7 8.4l-2.4 1.7.9-2.7-2.3-1.7h2.9z" fill="#ffde00"/></svg>',
  hk: '<svg class="country-flag-svg" viewBox="0 0 30 20" aria-hidden="true"><rect width="30" height="20" fill="#de2910"/><circle cx="15" cy="10" r="4.2" fill="#fff"/><circle cx="15" cy="10" r="1.4" fill="#de2910"/></svg>',
  sg: '<svg class="country-flag-svg" viewBox="0 0 30 20" aria-hidden="true"><rect width="30" height="10" fill="#ef3340"/><rect y="10" width="30" height="10" fill="#fff"/><circle cx="7.2" cy="5" r="3" fill="#fff"/><circle cx="8.5" cy="5" r="2.6" fill="#ef3340"/></svg>',
  my: '<svg class="country-flag-svg" viewBox="0 0 30 20" aria-hidden="true"><rect width="30" height="20" fill="#fff"/><rect y="0" width="30" height="2.8" fill="#cc0001"/><rect y="5.6" width="30" height="2.8" fill="#cc0001"/><rect y="11.2" width="30" height="2.8" fill="#cc0001"/><rect y="16.8" width="30" height="3.2" fill="#cc0001"/><rect width="14" height="11" fill="#010066"/><circle cx="6.2" cy="5.5" r="3.1" fill="#ffcc00"/><circle cx="7.4" cy="5.5" r="2.6" fill="#010066"/></svg>',
  ph: '<svg class="country-flag-svg" viewBox="0 0 30 20" aria-hidden="true"><rect width="30" height="10" fill="#0038a8"/><rect y="10" width="30" height="10" fill="#ce1126"/><polygon points="0,0 13,10 0,20" fill="#fff"/><circle cx="4.5" cy="10" r="2.2" fill="#fcd116"/></svg>',
  kh: '<svg class="country-flag-svg" viewBox="0 0 30 20" aria-hidden="true"><rect width="30" height="20" fill="#032ea1"/><rect y="5" width="30" height="10" fill="#e00025"/><path d="M10 13h10v-2h-1.5V9.5L17 8.5V7h-4v1.5l-1.5 1V11H10z" fill="#fff"/></svg>',
  la: '<svg class="country-flag-svg" viewBox="0 0 30 20" aria-hidden="true"><rect width="30" height="20" fill="#ce1126"/><rect y="5" width="30" height="10" fill="#002868"/><circle cx="15" cy="10" r="3.6" fill="#fff"/></svg>',
  eu: '<svg class="country-flag-svg" viewBox="0 0 30 20" aria-hidden="true"><rect width="30" height="20" fill="#003399"/><g fill="#ffcc00"><circle cx="15" cy="4" r="1"/><circle cx="19.2" cy="5.5" r="1"/><circle cx="21" cy="10" r="1"/><circle cx="19.2" cy="14.5" r="1"/><circle cx="15" cy="16" r="1"/><circle cx="10.8" cy="14.5" r="1"/><circle cx="9" cy="10" r="1"/><circle cx="10.8" cy="5.5" r="1"/></g></svg>',
  de: '<svg class="country-flag-svg" viewBox="0 0 30 20" aria-hidden="true"><rect width="30" height="6.67" fill="#000"/><rect y="6.67" width="30" height="6.66" fill="#dd0000"/><rect y="13.33" width="30" height="6.67" fill="#ffce00"/></svg>',
  fr: '<svg class="country-flag-svg" viewBox="0 0 30 20" aria-hidden="true"><rect width="10" height="20" fill="#0055a4"/><rect x="10" width="10" height="20" fill="#fff"/><rect x="20" width="10" height="20" fill="#ef4135"/></svg>',
  it: '<svg class="country-flag-svg" viewBox="0 0 30 20" aria-hidden="true"><rect width="10" height="20" fill="#009246"/><rect x="10" width="10" height="20" fill="#fff"/><rect x="20" width="10" height="20" fill="#ce2b37"/></svg>',
  ch: '<svg class="country-flag-svg" viewBox="0 0 30 20" aria-hidden="true"><rect width="30" height="20" fill="#d52b1e"/><path d="M12 4h6v4h4v5h-4v4h-6v-4H8V8h4z" fill="#fff"/></svg>',
  nl: '<svg class="country-flag-svg" viewBox="0 0 30 20" aria-hidden="true"><rect width="30" height="6.67" fill="#ae1c28"/><rect y="6.67" width="30" height="6.66" fill="#fff"/><rect y="13.33" width="30" height="6.67" fill="#21468b"/></svg>',
  be: '<svg class="country-flag-svg" viewBox="0 0 30 20" aria-hidden="true"><rect width="10" height="20" fill="#000"/><rect x="10" width="10" height="20" fill="#fae042"/><rect x="20" width="10" height="20" fill="#ed2939"/></svg>',
  es: '<svg class="country-flag-svg" viewBox="0 0 30 20" aria-hidden="true"><rect width="30" height="5" fill="#aa151b"/><rect y="5" width="30" height="10" fill="#f1bf00"/><rect y="15" width="30" height="5" fill="#aa151b"/></svg>',
  gb: '<svg class="country-flag-svg" viewBox="0 0 30 20" aria-hidden="true"><rect width="30" height="20" fill="#012169"/><path d="M0 0l30 20M30 0L0 20" stroke="#fff" stroke-width="3.6"/><path d="M0 0l30 20M30 0L0 20" stroke="#c8102e" stroke-width="1.6"/><path d="M15 0v20M0 10h30" stroke="#fff" stroke-width="5"/><path d="M15 0v20M0 10h30" stroke="#c8102e" stroke-width="3"/></svg>',
  au: '<svg class="country-flag-svg" viewBox="0 0 30 20" aria-hidden="true"><rect width="30" height="20" fill="#00008b"/><rect width="14" height="10" fill="#012169"/><path d="M0 0l14 10M14 0L0 10" stroke="#fff" stroke-width="1.8"/><path d="M7 0v10M0 5h14" stroke="#fff" stroke-width="2.4"/><path d="M7 0v10M0 5h14" stroke="#c8102e" stroke-width="1.3"/><circle cx="22" cy="6" r="1.2" fill="#fff"/><circle cx="25" cy="9.5" r="1" fill="#fff"/><circle cx="21" cy="14" r="1.2" fill="#fff"/><circle cx="7" cy="15" r="1.6" fill="#fff"/></svg>',
  nz: '<svg class="country-flag-svg" viewBox="0 0 30 20" aria-hidden="true"><rect width="30" height="20" fill="#00247d"/><rect width="14" height="10" fill="#012169"/><path d="M7 0v10M0 5h14" stroke="#fff" stroke-width="2.2"/><path d="M7 0v10M0 5h14" stroke="#cc142b" stroke-width="1.2"/><circle cx="22" cy="5.5" r="1.2" fill="#cc142b"/><circle cx="25" cy="9.5" r="1.1" fill="#cc142b"/><circle cx="22" cy="14.5" r="1.3" fill="#cc142b"/><circle cx="19" cy="9.5" r="1.1" fill="#cc142b"/></svg>',
  us: '<svg class="country-flag-svg" viewBox="0 0 30 20" aria-hidden="true"><rect width="30" height="20" fill="#fff"/><rect y="0" width="30" height="2.8" fill="#b22234"/><rect y="5.6" width="30" height="2.8" fill="#b22234"/><rect y="11.2" width="30" height="2.8" fill="#b22234"/><rect y="16.8" width="30" height="3.2" fill="#b22234"/><rect width="14" height="11" fill="#3c3b6e"/></svg>',
  ca: '<svg class="country-flag-svg" viewBox="0 0 30 20" aria-hidden="true"><rect width="8" height="20" fill="#ff0000"/><rect x="8" width="14" height="20" fill="#fff"/><rect x="22" width="8" height="20" fill="#ff0000"/><path d="M15 4.5l1.2 3.2 2.5-.8-1.1 2.7 2 .9-3.6 1.8.4 2.7h-2.8l.4-2.7-3.6-1.8 2-.9-1.1-2.7 2.5.8z" fill="#ff0000"/></svg>',
  tr: '<svg class="country-flag-svg" viewBox="0 0 30 20" aria-hidden="true"><rect width="30" height="20" fill="#e30a17"/><circle cx="12.5" cy="10" r="4.8" fill="#fff"/><circle cx="13.8" cy="10" r="3.8" fill="#e30a17"/><circle cx="18.5" cy="10" r="1.4" fill="#fff"/></svg>',
  ae: '<svg class="country-flag-svg" viewBox="0 0 30 20" aria-hidden="true"><rect width="30" height="6.67" fill="#00732f"/><rect y="6.67" width="30" height="6.66" fill="#fff"/><rect y="13.33" width="30" height="6.67" fill="#000"/><rect width="8" height="20" fill="#ff0000"/></svg>',
  in: '<svg class="country-flag-svg" viewBox="0 0 30 20" aria-hidden="true"><rect width="30" height="6.67" fill="#ff9933"/><rect y="6.67" width="30" height="6.66" fill="#fff"/><rect y="13.33" width="30" height="6.67" fill="#138808"/><circle cx="15" cy="10" r="2.2" fill="none" stroke="#000080" stroke-width="0.9"/></svg>',
};

function normalizeFlagSearchText(value) {
  return String(value || '')
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/đ/gi, 'd')
    .toLowerCase();
}

function matchCountryCodeFromText(text) {
  const norm = normalizeFlagSearchText(text);
  if (!norm) return '';
  const patterns = [
    ['kr', /\b(han quoc|korea|seoul|busan|jeju|incheon|daegu|gyeongju|gangwon|nami)\b/],
    ['jp', /\b(nhat ban|japan|tokyo|osaka|kyoto|hokkaido|sapporo|fukuoka|nagoya|okinawa|nara|fuji|shinjuku|kobe|hiroshima)\b/],
    ['tw', /\b(dai loan|taiwan|dai bac|taipei|taichung|kaohsiung|cao hung|dai trung|tainan|alishan|jiufen)\b/],
    ['th', /\b(thai lan|thailand|bangkok|phuket|chiang mai|pattaya|krabi|samui|ayutthaya)\b/],
    ['id', /\b(indonesia|bali|ubud|seminyak|jakarta|lombok|yogyakarta|komodo|canggu|nusa penida|kuta|uluwatu)\b/],
    ['cn', /\b(trung quoc|china|bac kinh|beijing|thuong hai|shanghai|thanh do|chengdu|trung khanh|chongqing|hang chau|hangzhou|le giang|lijiang|truong gia gioi|zhangjiajie|quang chau|guangzhou|tham quyen|shenzhen|tay an|xian|con minh|kunming|dai ly|dali|phuong hoang)\b/],
    ['hk', /\b(hong kong|hongkong)\b/],
    ['sg', /\b(singapore|sentosa)\b/],
    ['my', /\b(malaysia|kuala lumpur|penang|langkawi|malacca|melaka|kota kinabalu)\b/],
    ['ph', /\b(philippines|manila|cebu|boracay|palawan|el nido)\b/],
    ['kh', /\b(campuchia|cambodia|siem reap|phnom penh|angkor)\b/],
    ['la', /\b(lao|laos|luang prabang|vientiane|vang vieng)\b/],
    ['fr', /\b(phap|france|paris|nice|lyon|marseille|provence|colmar|strasbourg)\b/],
    ['it', /\b(italia|italy|rome|roma|venice|florence|milan|amalfi|dolomites|naples|cinque terre|nuoc y)\b/],
    ['ch', /\b(thuy si|thuy sy|switzerland|zurich|geneva|interlaken|lucerne|zermatt|grindelwald|bern)\b/],
    ['de', /\b(nuoc duc|germany|berlin|munich|frankfurt|hamburg|cologne|heidelberg)\b/],
    ['nl', /\b(ha lan|netherlands|amsterdam|rotterdam|giethoorn)\b/],
    ['be', /\b(nuoc bi|belgium|brussels|bruges|ghent|antwerp)\b/],
    ['es', /\b(tay ban nha|spain|barcelona|madrid|seville|granada|valencia)\b/],
    ['gb', /\b(vuong quoc anh|united kingdom|england|scotland|london|edinburgh|manchester|nuoc anh)\b/],
    ['au', /\b(nuoc uc|australia|sydney|melbourne|brisbane|perth|gold coast|tasmania)\b/],
    ['nz', /\b(new zealand|auckland|queenstown|christchurch)\b/],
    ['us', /\b(hoa ky|nuoc my|usa|united states|new york|los angeles|san francisco|las vegas|hawaii|seattle|chicago|boston)\b/],
    ['ca', /\b(canada|vancouver|toronto|banff|montreal|quebec)\b/],
    ['tr', /\b(tho nhi ky|turkey|istanbul|cappadocia|antalya)\b/],
    ['ae', /\b(dubai|abu dhabi|uae)\b/],
    ['in', /\b(an do|india|delhi|mumbai|jaipur|agra|ladakh|kashmir)\b/],
    ['eu', /\b(chau au|europe|schengen)\b/],
    ['vn', /\b(viet nam|vietnam|ha noi|hanoi|sai gon|saigon|ho chi minh|da nang|danang|phu quoc|nha trang|da lat|dalat|hoi an|hue|sa pa|sapa|ha long|halong|ninh binh|quy nhon|con dao|mui ne|phan thiet|vung tau|can tho|ha giang|moc chau|cao bang|cat ba|tuy hoa|phu yen)\b/],
  ];
  for (const [code, regex] of patterns) {
    if (regex.test(norm)) {
      return code;
    }
  }
  return '';
}

function resolveTripCountryCode(item) {
  if (!item) return 'all';
  const rawId = String(item.destinationId || '').trim().toLowerCase();
  const textCandidates = [item.destinationName, item.city, item.title].filter(Boolean).join(' ');
  const textMatch = matchCountryCodeFromText(textCandidates);

  if (rawId && rawId !== 'all') {
    const mappedId = rawId === 'bali' ? 'id' : rawId;
    if (mappedId === 'eu' && textMatch && textMatch !== 'eu') {
      return textMatch;
    }
    if (TRIP_FLAG_SVGS[mappedId]) {
      return mappedId;
    }
  }

  return textMatch || 'all';
}

function getTripFlagSvg(item) {
  const code = resolveTripCountryCode(item);
  return TRIP_FLAG_SVGS[code] || TRIP_FLAG_SVGS.all;
}

function formatSavedTravelersLabel(travelersValue, fallbackCount = 0) {
  const raw = String(travelersValue || '').trim();
  if (raw) {
    return /^\d+$/.test(raw) ? `${raw} người` : raw;
  }
  const count = Number(fallbackCount);
  if (Number.isFinite(count) && count >= 1) {
    return `${Math.round(count)} người`;
  }
  return '';
}

function getEffectiveTravelerCount() {
  const explicit = Number(plannerState.costHeadcount);
  if (Number.isFinite(explicit) && explicit >= 1) {
    return Math.min(20, Math.max(1, Math.round(explicit)));
  }
  return inferTravelerCount(plannerState.trip.travelers);
}

function computeCostSummary(costs = [], travelerCount = 2) {
  const safeCount = Math.max(1, Math.round(travelerCount || 1));
  const categoryMap = new Map();
  COST_CATEGORIES.forEach((cat) => {
    categoryMap.set(cat, {
      category: cat,
      color: COST_CATEGORY_COLORS[cat] || '#64685e',
      groupTotal: 0,
      perPersonTotal: 0,
      count: 0,
      sharePct: 0,
    });
  });

  let grandTotal = 0;
  const enrichedItems = (costs || []).map((item) => {
    const amountVnd = parseVndAmount(item.amountVnd);
    const basis = normalizePricingBasis(item.pricingBasis);
    const category = normalizeCostCategory(item.category);
    const groupTotal = basis === 'per_group' ? amountVnd : amountVnd * safeCount;
    const perPersonAmount = basis === 'per_group' ? Math.round(amountVnd / safeCount) : amountVnd;

    grandTotal += groupTotal;
    const bucket = categoryMap.get(category);
    if (bucket) {
      bucket.groupTotal += groupTotal;
      bucket.count += 1;
    }

    return {
      ...item,
      category,
      amountVnd,
      pricingBasis: basis,
      groupTotal,
      perPersonAmount,
    };
  });

  const perPersonTotal = Math.round(grandTotal / safeCount);
  const byCategory = Array.from(categoryMap.values())
    .filter((entry) => entry.count > 0 || entry.groupTotal > 0)
    .map((entry) => ({
      ...entry,
      perPersonTotal: Math.round(entry.groupTotal / safeCount),
      sharePct: grandTotal > 0 ? Math.round((entry.groupTotal / grandTotal) * 100) : 0,
    }))
    .sort((a, b) => b.groupTotal - a.groupTotal);

  return {
    travelerCount: safeCount,
    grandTotal,
    perPersonTotal,
    byCategory,
    enrichedItems,
  };
}

// --- Firebase Auth state (strictly in-memory access token) ---
let firebaseAuth = null;
let googleProvider = null;
let firebaseInitPromise = null;
let isSigningIn = false;
let cachedAccessToken = null;

function createId(prefix) {
  const rand = Math.random().toString(36).slice(2, 7);
  return `${prefix}_${Date.now().toString(36)}_${rand}`;
}

function escapeHtml(str) {
  return String(str ?? '')
    .replaceAll('&', '&amp;')
    .replaceAll('<', '&lt;')
    .replaceAll('>', '&gt;')
    .replaceAll('"', '&quot;')
    .replaceAll("'", '&#39;');
}

function sanitizeHttpsUrl(url) {
  try {
    const parsed = new URL(String(url));
    if (parsed.protocol === 'https:') {
      return parsed.href;
    }
  } catch {
    return '#';
  }
  return '#';
}

function formatViDate(iso) {
  if (!ISO_DATE_PATTERN.test(String(iso || ''))) {
    return iso || '';
  }
  const [y, m, d] = iso.split('-');
  return `${d}/${m}/${y}`;
}

function formatShortViDate(iso) {
  if (!ISO_DATE_PATTERN.test(String(iso || ''))) {
    return iso || '';
  }
  const [, m, d] = iso.split('-');
  return `${d}/${m}`;
}

function formatViDateWithWeekday(iso) {
  if (!ISO_DATE_PATTERN.test(String(iso || ''))) {
    return iso || '';
  }
  const dt = new Date(`${iso}T00:00:00Z`);
  if (Number.isNaN(dt.getTime())) {
    return formatViDate(iso);
  }
  const weekdays = ['CN', 'Thứ 2', 'Thứ 3', 'Thứ 4', 'Thứ 5', 'Thứ 6', 'Thứ 7'];
  return `${weekdays[dt.getUTCDay()]}, ${formatViDate(iso)}`;
}

function countDays(startDate, endDate) {
  if (!ISO_DATE_PATTERN.test(startDate)) {
    return 1;
  }
  const effectiveEnd = ISO_DATE_PATTERN.test(endDate) && endDate >= startDate ? endDate : startDate;
  const s = new Date(`${startDate}T00:00:00Z`);
  const e = new Date(`${effectiveEnd}T00:00:00Z`);
  const days = Math.round((e.getTime() - s.getTime()) / 86400000) + 1;
  return Math.max(1, Number.isFinite(days) ? days : 1);
}

function formatTimestamp(iso) {
  if (!iso) {
    return '';
  }
  try {
    const dt = new Date(iso);
    if (Number.isNaN(dt.getTime())) {
      return iso;
    }
    return dt.toLocaleString('vi-VN', {
      hour: '2-digit',
      minute: '2-digit',
      day: '2-digit',
      month: '2-digit',
    });
  } catch {
    return '';
  }
}

function extractSpreadsheetId(input) {
  const trimmed = String(input || '').trim();
  if (!trimmed) {
    return '';
  }
  const match = trimmed.match(/\/spreadsheets\/d\/([a-zA-Z0-9-_]+)/);
  if (match && match[1]) {
    return match[1];
  }
  if (/^[a-zA-Z0-9-_]{20,}$/.test(trimmed)) {
    return trimmed;
  }
  return '';
}

function createEmptyTrip(context = {}) {
  const destinationId = context.destinationId || 'vn';
  const destinationName = context.destinationName || 'Việt Nam';
  const suggestedCity =
    (context.destinationAirport && CITY_BY_AIRPORT[context.destinationAirport]) ||
    DEFAULT_CITY_BY_DESTINATION[destinationId] ||
    destinationName;
  const startDate = context.startDate || '';
  const endDate = context.endDate || startDate;
  const days = startDate ? countDays(startDate, endDate) : 4;
  const title = startDate
    ? `${suggestedCity} (${days} ngày)`
    : `Chuyến đi ${destinationName}`;

  return {
    tripId: createId('trip'),
    title,
    destinationId,
    destinationName,
    city: suggestedCity,
    startDate,
    endDate,
    travelers: context.travelers && TRAVELER_OPTIONS.includes(context.travelers) ? context.travelers : '2 người',
    budgetLevel: 'Cân bằng',
    travelStyle: 'Khám phá & Văn hóa',
    notes: '',
    originAirport: context.originAirport || '',
    destinationAirport: context.destinationAirport || '',
    holidayContext: context.holidayVerdictLabel || '',
    summary: '',
    updatedAt: '',
    wallet: [],
    itinerary: [],
    places: [],
    handbook: [],
    costs: [],
    budgetVnd: 0,
    budgetCurrency: getDefaultCurrencyForDestination(destinationId, destinationName),
    budgetExchangeRate: 0,
    budgetNotes: '',
    actualExpenses: [],
  };
}

function cloneTrip(trip) {
  const defaultCurrency =
    trip.budgetCurrency || getDefaultCurrencyForDestination(trip.destinationId, trip.destinationName);
  return {
    ...trip,
    wallet: (trip.wallet || []).map((item) => ({ ...item })),
    itinerary: (trip.itinerary || []).map((item) => ({ ...item })),
    places: (trip.places || []).map((item) => ({ ...item })),
    handbook: (trip.handbook || []).map((item) => ({ ...item })),
    costs: (trip.costs || []).map((item) => ({ ...item })),
    budgetVnd: parseVndAmount(trip.budgetVnd),
    budgetCurrency: defaultCurrency,
    budgetExchangeRate: parseDecimalAmount(trip.budgetExchangeRate),
    budgetNotes: String(trip.budgetNotes || ''),
    actualExpenses: (trip.actualExpenses || []).map((item) => ({ ...item })),
  };
}

const plannerState = {
  isOpen: false,
  mobileScreen: 'list', // 'list' | 'detail' (used on <= 1024px viewports)
  activeTab: 'wallet', // 'wallet' | 'itinerary' | 'costs' | 'places' | 'handbook'
  itineraryDayFilter: 'all', // 'all' | String(dayNumber)
  placeFilter: 'all',
  costFilter: 'all',
  costHeadcount: null, // null = infer from trip.travelers; number = user override (1..20)
  showSetupForm: true,
  isGeneratingPlan: false,
  isExtractingDoc: false,
  extractInputText: '',
  walletJsonInput: '',
  walletPromptCopied: false,
  planJsonInput: '',
  planPromptCopied: false,
  showPlanPromptPreview: false,
  showManualPlanMode: false,
  showManualWalletMode: false,
  showWalletExtractor: null, // null = auto (open when empty, collapsed when wallet has items)
  walletExtractorTripId: '',
  copiedCodeId: '',

  // Active trip being viewed/edited
  trip: createEmptyTrip(),
  isDirty: false,

  // Inline editor state: { tab, mode: 'add' | 'edit', itemId, draft }
  editor: null,

  // Auth & Google Sheets state
  authLoading: false,
  authInitialized: false,
  authConfigError: '',
  needsAuth: true,
  user: null,

  sheet: {
    id: '',
    title: '',
    url: '',
    existingTabNames: [],
    lastSyncedAt: '',
    isBusy: false,
    busyLabel: '',
    needsCreationPrompt: false,
    isExpanded: false,
    linkInput: '',
    discoveredFiles: [],
  },

  savedTrips: [], // Array of full trip objects loaded from Google Sheet

  // Feedback banner / toast inside drawer
  notice: null, // { type: 'success' | 'error' | 'info', message: string }

  // Custom confirmation dialog (never window.confirm)
  confirmModal: null, // { title, description, details: string[], confirmLabel, danger?: boolean, onConfirm: async () => void }

  // Expense Tracker page state (Tab 3: Chi tiêu)
  expenses: {
    isOpen: false,
    selectedTripId: '',
    activeTab: 'history', // 'history' | 'breakdown' | 'budget'
    categoryFilter: 'all',
    showBudgetEditor: false,
    budgetDraft: {
      budgetVnd: '',
      currency: 'VND',
      exchangeRate: '',
      notes: '',
    },
    modal: null,
    fxCache: {},
  },
};

const NOTICE_AUTO_DISMISS_MS = 5000;
let noticeAutoDismissTimer = null;

function clearNoticeTimer() {
  if (noticeAutoDismissTimer) {
    clearTimeout(noticeAutoDismissTimer);
    noticeAutoDismissTimer = null;
  }
}

function setNotice(type, message) {
  clearNoticeTimer();
  const nextNotice = message ? { type, message } : null;
  plannerState.notice = nextNotice;
  renderPlanner();
  if (message && type === 'error') {
    requestAnimationFrame(() => {
      document.getElementById('tp-notice-banner')?.scrollIntoView({ behavior: 'smooth', block: 'nearest' });
    });
  } else if (nextNotice && type === 'success') {
    noticeAutoDismissTimer = setTimeout(() => {
      noticeAutoDismissTimer = null;
      if (plannerState.notice !== nextNotice) {
        return;
      }
      plannerState.notice = null;
      const banners = document.querySelectorAll('#tp-notice-banner');
      if (banners.length > 0) {
        banners.forEach((banner) => {
          banner.classList.add('is-leaving');
          setTimeout(() => {
            if (!plannerState.notice && banner.isConnected) {
              banner.remove();
            }
          }, 220);
        });
      }
    }, NOTICE_AUTO_DISMISS_MS);
  }
}

let workspaceCacheTimer = null;
let serverDefaultSheetId = '';
let pendingUrlSheetId = '';

function isIOSDevice() {
  return (
    /iP(hone|ad|od)/i.test(navigator.userAgent || '') ||
    (navigator.platform === 'MacIntel' && navigator.maxTouchPoints > 1)
  );
}

function captureSheetIdFromUrl() {
  try {
    const url = new URL(window.location.href);
    const raw = url.searchParams.get('sheetId') || url.searchParams.get('sheet') || '';
    const extracted = extractSpreadsheetId(raw);
    if (!extracted) return;

    pendingUrlSheetId = extracted;
    try {
      localStorage.setItem(LEGACY_SHEET_ID_KEY, extracted);
    } catch {
      // Ignore storage restrictions
    }

    url.searchParams.delete('sheetId');
    url.searchParams.delete('sheet');
    const cleanUrl = `${url.pathname}${url.search}${url.hash}`;
    window.history.replaceState({}, '', cleanUrl);
  } catch {
    // Ignore URL parsing errors
  }
}

function hasTripContent(trip) {
  if (!trip) return false;
  return (
    (trip.wallet || []).length > 0 ||
    (trip.itinerary || []).length > 0 ||
    (trip.places || []).length > 0 ||
    (trip.handbook || []).length > 0 ||
    (trip.costs || []).length > 0
  );
}

function getWorkspaceCacheKey(uid) {
  return uid ? `${WORKSPACE_CACHE_PREFIX}${uid}` : '';
}

function persistWorkspaceCache() {
  const uid = plannerState.user?.uid;
  if (!uid) return;
  try {
    // Store ONLY non-secret synced workspace data (saved Sheet trips + Sheet metadata).
    // Never persist unsaved drafts or OAuth accessToken.
    const payload = {
      savedTrips: (plannerState.savedTrips || []).map((t) => cloneTrip(t)),
      sheet: {
        id: plannerState.sheet.id || '',
        title: plannerState.sheet.title || '',
        url: plannerState.sheet.url || '',
        existingTabNames: Array.isArray(plannerState.sheet.existingTabNames)
          ? [...plannerState.sheet.existingTabNames]
          : [],
        lastSyncedAt: plannerState.sheet.lastSyncedAt || '',
      },
      cachedAt: new Date().toISOString(),
    };
    localStorage.setItem(getWorkspaceCacheKey(uid), JSON.stringify(payload));
  } catch (err) {
    console.warn('Workspace cache write skipped:', err?.message || err);
  }
}

function scheduleWorkspaceCacheSave() {
  if (workspaceCacheTimer) {
    clearTimeout(workspaceCacheTimer);
  }
  workspaceCacheTimer = setTimeout(() => {
    workspaceCacheTimer = null;
    persistWorkspaceCache();
  }, 300);
}

function clearWorkspaceCache(uid) {
  if (!uid) return;
  try {
    localStorage.removeItem(getWorkspaceCacheKey(uid));
  } catch {
    // Ignore storage access errors
  }
}

function restoreWorkspaceCacheForUser(uid) {
  if (!uid) return false;
  let restored = false;
  let hadLegacyDraft = false;
  try {
    const raw = localStorage.getItem(getWorkspaceCacheKey(uid));
    if (raw) {
      const parsed = JSON.parse(raw);
      if (parsed && ('activeTrip' in parsed || 'isDirty' in parsed)) {
        hadLegacyDraft = true;
      }
      if (Array.isArray(parsed.savedTrips)) {
        plannerState.savedTrips = parsed.savedTrips.map((t) => cloneTrip(t));
        restored = true;
      }
      if (parsed.sheet && typeof parsed.sheet === 'object' && parsed.sheet.id) {
        plannerState.sheet.id = String(parsed.sheet.id || '');
        plannerState.sheet.title = String(parsed.sheet.title || DEFAULT_SHEET_TITLE);
        plannerState.sheet.url =
          String(parsed.sheet.url || '') ||
          `https://docs.google.com/spreadsheets/d/${plannerState.sheet.id}/edit`;
        plannerState.sheet.existingTabNames = Array.isArray(parsed.sheet.existingTabNames)
          ? parsed.sheet.existingTabNames
          : [];
        plannerState.sheet.lastSyncedAt = String(parsed.sheet.lastSyncedAt || '');
        plannerState.sheet.needsCreationPrompt = false;
        restored = true;
      }

      // Always open a synced Sheet trip instead of restoring any previous session's unsaved draft
      if (
        plannerState.savedTrips.length > 0 &&
        !plannerState.isDirty &&
        !hasTripContent(plannerState.trip) &&
        !plannerState.trip.startDate
      ) {
        plannerState.trip = cloneTrip(plannerState.savedTrips[0]);
        plannerState.isDirty = false;
        plannerState.showSetupForm = plannerState.trip.itinerary.length === 0;
        restored = true;
      }
    }
  } catch (err) {
    console.warn('Workspace cache read skipped:', err?.message || err);
  }

  // Purge any legacy draft fields stored in localStorage from older versions
  if (hadLegacyDraft) {
    persistWorkspaceCache();
  }

  // Fallback: hydrate remembered Sheet ID (URL param > user localStorage > legacy localStorage > server default)
  if (!plannerState.sheet.id) {
    const rememberedId =
      pendingUrlSheetId ||
      localStorage.getItem(`${LAST_SHEET_ID_PREFIX}${uid}`) ||
      localStorage.getItem(LEGACY_SHEET_ID_KEY) ||
      serverDefaultSheetId ||
      '';
    if (rememberedId) {
      plannerState.sheet.id = rememberedId;
      plannerState.sheet.title = DEFAULT_SHEET_TITLE;
      plannerState.sheet.url = `https://docs.google.com/spreadsheets/d/${rememberedId}/edit`;
      plannerState.sheet.needsCreationPrompt = false;
    }
  }

  return restored;
}

function createGoogleProvider(loginHint = '') {
  const provider = new GoogleAuthProvider();
  SCOPES.forEach((scope) => provider.addScope(scope));
  if (loginHint) {
    provider.setCustomParameters({ login_hint: loginHint });
  }
  return provider;
}

async function initFirebaseAuth() {
  if (firebaseInitPromise) {
    return firebaseInitPromise;
  }
  firebaseInitPromise = (async () => {
    try {
      const res = await fetch('/api/firebase-config');
      if (!res.ok) {
        plannerState.authConfigError = 'Chưa cấu hình đăng nhập Google trên máy chủ.';
        plannerState.authInitialized = true;
        renderPlanner();
        return null;
      }
      const config = await res.json();
      if (config.defaultSheetId) {
        serverDefaultSheetId = extractSpreadsheetId(config.defaultSheetId);
      }
      if (!config.apiKey || !config.projectId) {
        plannerState.authConfigError = 'Thiếu cấu hình Firebase để đăng nhập Google.';
        plannerState.authInitialized = true;
        renderPlanner();
        return null;
      }

      const app = getApps().length > 0 ? getApps()[0] : initializeApp(config);
      firebaseAuth = getAuth(app);
      await setPersistence(firebaseAuth, browserLocalPersistence).catch(() => {});
      googleProvider = createGoogleProvider();

      onAuthStateChanged(firebaseAuth, (user) => {
        if (user) {
          const prevUid = plannerState.user?.uid;
          plannerState.user = {
            uid: user.uid,
            displayName: user.displayName || user.email || 'Tài khoản Google',
            email: user.email || '',
          };
          plannerState.needsAuth = false;

          if (!cachedAccessToken && !isSigningIn && prevUid !== user.uid) {
            restoreWorkspaceCacheForUser(user.uid);
          }
        } else {
          plannerState.user = null;
          cachedAccessToken = null;
          plannerState.needsAuth = true;
        }
        plannerState.authInitialized = true;
        renderPlanner();
      });

      return firebaseAuth;
    } catch (err) {
      console.error('Firebase init error:', err);
      plannerState.authConfigError = 'Không thể khởi tạo kết nối đăng nhập Google.';
      plannerState.authInitialized = true;
      renderPlanner();
      return null;
    }
  })();

  return firebaseInitPromise;
}

async function refreshSheetsTokenInteractive() {
  if (cachedAccessToken) {
    return true;
  }
  if (isSigningIn) {
    return false;
  }

  let auth = firebaseAuth;
  if (!auth) {
    plannerState.authLoading = true;
    plannerState.notice = null;
    renderPlanner();
    auth = await initFirebaseAuth();
    plannerState.authLoading = false;
    if (!auth) {
      setNotice('error', plannerState.authConfigError || 'Chưa sẵn sàng đăng nhập Google.');
      return false;
    }
    // On iOS Safari, calling signInWithPopup after an async await loses the tap gesture and gets blocked.
    if (isIOSDevice()) {
      setNotice('info', 'Đã sẵn sàng kết nối Google. Vui lòng nhấn lại nút một lần nữa.');
      return false;
    }
  }

  const loginHint = plannerState.user?.email || '';
  const provider = createGoogleProvider(loginHint);

  isSigningIn = true;
  plannerState.authLoading = true;
  plannerState.notice = null;

  try {
    // Launch popup synchronously inside the user tap gesture; defer DOM re-render so iOS Safari
    // does not tear down the tapped button in the same event tick.
    const popupPromise = signInWithPopup(auth, provider);
    setTimeout(() => {
      if (isSigningIn) {
        renderPlanner();
      }
    }, 80);

    const result = await popupPromise;
    const credential = GoogleAuthProvider.credentialFromResult(result);
    if (!credential?.accessToken) {
      throw new Error(
        'Không nhận được quyền truy cập Google Sheets từ phiên đăng nhập. Hãy thử đăng xuất rồi nhấn "Sign in with Google" và cấp quyền Google Sheets.'
      );
    }

    cachedAccessToken = credential.accessToken;
    plannerState.user = {
      uid: result.user.uid,
      displayName: result.user.displayName || result.user.email || 'Tài khoản Google',
      email: result.user.email || '',
    };
    plannerState.needsAuth = false;
    plannerState.authLoading = false;
    renderPlanner();
    return true;
  } catch (err) {
    const code = err?.code || '';
    const iosHint = isIOSDevice()
      ? ' Trên iPhone Safari, hãy vào Cài đặt → Safari → tắt "Chặn cửa sổ bật lên" (Block Pop-ups) và "Ngăn chặn theo dõi chéo trang" nếu bị chặn.'
      : '';
    if (code === 'auth/popup-closed-by-user' || code === 'auth/cancelled-popup-request') {
      setNotice(
        'info',
        `Cửa sổ xác nhận Google đã được đóng trước khi hoàn tất.${iosHint}`
      );
    } else if (code === 'auth/popup-blocked') {
      setNotice(
        'error',
        `Trình duyệt đang chặn cửa sổ xác nhận (popup). Hãy chọn "Cho phép" popup cho trang này rồi thử lại.${iosHint}`
      );
    } else if (code === 'auth/unauthorized-domain') {
      const host = window.location.hostname || 'tên miền hiện tại';
      setNotice(
        'error',
        `Tên miền "${host}" chưa được cấp phép đăng nhập Google. Vào Firebase Console → Authentication → Settings → Authorized domains và thêm "${host}".`
      );
    } else {
      console.warn('Google Sign-In failed:', code || err?.message || err);
      setNotice('error', `${err?.message || 'Đăng nhập Google chưa thành công. Vui lòng thử lại.'}${iosHint}`);
    }
    return false;
  } finally {
    isSigningIn = false;
    plannerState.authLoading = false;
    renderPlanner();
  }
}

async function handleGoogleSignIn() {
  const ok = await refreshSheetsTokenInteractive();
  if (!ok) {
    return;
  }
  await discoverAppSpreadsheet();
}

async function handleGoogleSignOut() {
  const prevUid = plannerState.user?.uid;
  try {
    if (firebaseAuth) {
      await signOut(firebaseAuth);
    }
  } catch (err) {
    console.error('Sign out error:', err);
  }
  clearWorkspaceCache(prevUid);
  cachedAccessToken = null;
  plannerState.user = null;
  plannerState.needsAuth = true;
  plannerState.savedTrips = [];
  plannerState.trip = createEmptyTrip();
  plannerState.isDirty = false;
  plannerState.showSetupForm = true;
  plannerState.sheet.id = '';
  plannerState.sheet.title = '';
  plannerState.sheet.url = '';
  plannerState.sheet.existingTabNames = [];
  plannerState.sheet.lastSyncedAt = '';
  plannerState.sheet.needsCreationPrompt = false;
  plannerState.sheet.discoveredFiles = [];
  setNotice('info', 'Đã đăng xuất tài khoản Google và xóa bộ nhớ đệm cục bộ.');
}

async function googleApiFetch(url, options = {}) {
  if (!cachedAccessToken) {
    if (!plannerState.user) {
      plannerState.needsAuth = true;
    }
    renderPlanner();
    throw new Error('Cần xác nhận lại kết nối Google Sheets. Hãy nhấn lại nút đồng bộ để tiếp tục.');
  }

  const response = await fetch(url, {
    ...options,
    headers: {
      Authorization: `Bearer ${cachedAccessToken}`,
      ...(options.body ? { 'Content-Type': 'application/json' } : {}),
      ...(options.headers || {}),
    },
  });

  if (response.status === 401) {
    cachedAccessToken = null;
    if (!plannerState.user) {
      plannerState.needsAuth = true;
    }
    renderPlanner();
    throw new Error('Phiên kết nối Google Sheets đã hết hạn (sau 60 phút). Hãy nhấn lại nút đồng bộ để tự động làm mới.');
  }

  const data = await response.json().catch(() => ({}));
  if (!response.ok) {
    const apiMsg = data?.error?.message || `Lỗi Google API (HTTP ${response.status})`;
    const apiErr = new Error(apiMsg);
    apiErr.status = response.status;
    throw apiErr;
  }
  return data;
}

async function fetchSpreadsheetMetadata(spreadsheetId) {
  const fields = encodeURIComponent('spreadsheetId,spreadsheetUrl,properties.title,sheets.properties(sheetId,title)');
  const meta = await googleApiFetch(
    `https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(spreadsheetId)}?fields=${fields}`
  );
  return {
    id: meta.spreadsheetId,
    title: meta.properties?.title || DEFAULT_SHEET_TITLE,
    url: meta.spreadsheetUrl || `https://docs.google.com/spreadsheets/d/${meta.spreadsheetId}/edit`,
    existingTabNames: (meta.sheets || []).map((s) => s.properties?.title).filter(Boolean),
  };
}

function getRememberedSheetId() {
  if (pendingUrlSheetId) {
    return pendingUrlSheetId;
  }
  const uid = plannerState.user?.uid;
  if (uid) {
    const scoped = localStorage.getItem(`${LAST_SHEET_ID_PREFIX}${uid}`);
    if (scoped) return scoped;
  }
  return localStorage.getItem(LEGACY_SHEET_ID_KEY) || serverDefaultSheetId || '';
}

function saveRememberedSheetId(spreadsheetId) {
  const uid = plannerState.user?.uid;
  if (uid) {
    localStorage.setItem(`${LAST_SHEET_ID_PREFIX}${uid}`, spreadsheetId);
  }
  localStorage.setItem(LEGACY_SHEET_ID_KEY, spreadsheetId);
  if (pendingUrlSheetId === spreadsheetId) {
    pendingUrlSheetId = '';
  }
}

function clearRememberedSheetId() {
  const uid = plannerState.user?.uid;
  if (uid) {
    localStorage.removeItem(`${LAST_SHEET_ID_PREFIX}${uid}`);
  }
  localStorage.removeItem(LEGACY_SHEET_ID_KEY);
  pendingUrlSheetId = '';
}

async function discoverAppSpreadsheet() {
  const rememberedId = getRememberedSheetId();
  if (rememberedId) {
    plannerState.sheet.isBusy = true;
    plannerState.sheet.busyLabel = 'Đang kết nối lại Google Sheet đã lưu...';
    renderPlanner();
    try {
      const meta = await fetchSpreadsheetMetadata(rememberedId);
      if (meta?.id) {
        await connectAndLoadSpreadsheet(meta.id, { silentIfEmpty: true });
        return;
      }
    } catch (err) {
      if (err?.status === 404) {
        clearRememberedSheetId();
      } else {
        plannerState.sheet.isBusy = false;
        plannerState.sheet.busyLabel = '';
        setNotice(
          'error',
          `Không thể mở Google Sheet đã liên kết: ${err?.message || 'Lỗi kết nối'}. Nếu bạn đang dùng tài khoản Google khác, hãy kiểm tra quyền truy cập file Sheet hoặc bấm "Đổi Sheet".`
        );
        return;
      }
    }
  }

  // No linked spreadsheet yet on this device — prompt user to create or link their existing Sheet
  plannerState.sheet.id = '';
  plannerState.sheet.title = '';
  plannerState.sheet.url = '';
  plannerState.sheet.existingTabNames = [];
  plannerState.sheet.needsCreationPrompt = true;
  plannerState.sheet.isBusy = false;
  plannerState.sheet.busyLabel = '';
  setNotice(
    'info',
    'Thiết bị này chưa ghi nhớ file Google Sheet của bạn. Nếu đã tạo Sheet trên máy tính, hãy dán link Google Sheet vào ô "Liên kết" bên trên (hoặc mở bằng link đồng bộ từ máy tính).'
  );
}

function buildCreateSheetPayload() {
  return {
    properties: {
      title: DEFAULT_SHEET_TITLE,
      locale: 'vi_VN',
    },
    sheets: TAB_NAMES.map((tabName, index) => ({
      properties: {
        sheetId: index + 1,
        title: tabName,
        gridProperties: {
          frozenRowCount: 1,
        },
      },
    })),
  };
}

async function createAppSpreadsheetConfirmed() {
  plannerState.sheet.isBusy = true;
  plannerState.sheet.busyLabel = 'Đang tạo Google Sheet gồm 5 tab dữ liệu...';
  renderPlanner();

  try {
    const created = await googleApiFetch('https://sheets.googleapis.com/v4/spreadsheets', {
      method: 'POST',
      body: JSON.stringify(buildCreateSheetPayload()),
    });

    const spreadsheetId = created.spreadsheetId;
    const headerData = TAB_NAMES.map((tabName) => ({
      range: `'${tabName}'!A1`,
      values: [SHEET_TABS[tabName]],
    }));

    await googleApiFetch(
      `https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(spreadsheetId)}/values:batchUpdate`,
      {
        method: 'POST',
        body: JSON.stringify({
          valueInputOption: 'USER_ENTERED',
          data: headerData,
        }),
      }
    );

    // Bold header rows for readability in Google Sheets
    const formatRequests = (created.sheets || []).map((s) => ({
      repeatCell: {
        range: {
          sheetId: s.properties.sheetId,
          startRowIndex: 0,
          endRowIndex: 1,
        },
        cell: {
          userEnteredFormat: {
            backgroundColor: { red: 0.94, green: 0.96, blue: 0.89 },
            textFormat: { bold: true },
          },
        },
        fields: 'userEnteredFormat(backgroundColor,textFormat)',
      },
    }));

    if (formatRequests.length > 0) {
      await googleApiFetch(
        `https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(spreadsheetId)}:batchUpdate`,
        {
          method: 'POST',
          body: JSON.stringify({ requests: formatRequests }),
        }
      ).catch(() => {});
    }

    saveRememberedSheetId(spreadsheetId);
    plannerState.sheet.id = spreadsheetId;
    plannerState.sheet.title = created.properties?.title || DEFAULT_SHEET_TITLE;
    plannerState.sheet.url =
      created.spreadsheetUrl || `https://docs.google.com/spreadsheets/d/${spreadsheetId}/edit`;
    plannerState.sheet.existingTabNames = [...TAB_NAMES];
    plannerState.sheet.needsCreationPrompt = false;
    plannerState.sheet.lastSyncedAt = new Date().toISOString();
    plannerState.savedTrips = [];
    persistWorkspaceCache();
    setNotice(
      'success',
      `Đã tạo file "${plannerState.sheet.title}" gồm ${TAB_NAMES.length} tab trong Google Drive của bạn. Nhấn "Lưu lên Sheet" khi muốn đẩy chuyến đi hiện tại.`
    );
  } catch (err) {
    console.error('Create spreadsheet failed:', err);
    setNotice('error', `Không thể tạo Google Sheet: ${err.message}`);
  } finally {
    plannerState.sheet.isBusy = false;
    plannerState.sheet.busyLabel = '';
    renderPlanner();
  }
}

async function ensureRequiredTabs(spreadsheetId, existingTabNames) {
  const missingTabs = TAB_NAMES.filter((name) => !existingTabNames.includes(name));
  if (missingTabs.length === 0) {
    return existingTabNames;
  }

  await googleApiFetch(
    `https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(spreadsheetId)}:batchUpdate`,
    {
      method: 'POST',
      body: JSON.stringify({
        requests: missingTabs.map((title) => ({
          addSheet: {
            properties: {
              title,
              gridProperties: { frozenRowCount: 1 },
            },
          },
        })),
      }),
    }
  );

  await googleApiFetch(
    `https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(spreadsheetId)}/values:batchUpdate`,
    {
      method: 'POST',
      body: JSON.stringify({
        valueInputOption: 'USER_ENTERED',
        data: missingTabs.map((tabName) => ({
          range: `'${tabName}'!A1`,
          values: [SHEET_TABS[tabName]],
        })),
      }),
    }
  );

  return [...existingTabNames, ...missingTabs];
}

function parseTableRows(values = [], expectedColumns = []) {
  if (!Array.isArray(values) || values.length <= 1) {
    return [];
  }
  const headerRow = values[0].map((cell) => String(cell ?? '').trim().toLowerCase());
  return values
    .slice(1)
    .filter((row) => Array.isArray(row) && row.some((cell) => String(cell ?? '').trim() !== ''))
    .map((row) => {
      const record = {};
      expectedColumns.forEach((col, fallbackIdx) => {
        const headerIdx = headerRow.indexOf(col.toLowerCase());
        const idx = headerIdx >= 0 ? headerIdx : fallbackIdx;
        record[col] = String(row[idx] ?? '').trim();
      });
      return record;
    });
}

function parseSavedTripsFromBatch(valueRangesByTab) {
  const tripRows = parseTableRows(valueRangesByTab.Trips, SHEET_TABS.Trips);
  const walletRows = parseTableRows(valueRangesByTab.Wallet, SHEET_TABS.Wallet);
  const itineraryRows = parseTableRows(valueRangesByTab.Itinerary, SHEET_TABS.Itinerary);
  const placeRows = parseTableRows(valueRangesByTab.Places, SHEET_TABS.Places);
  const handbookRows = parseTableRows(valueRangesByTab.Handbook, SHEET_TABS.Handbook);
  const costRows = parseTableRows(valueRangesByTab.Costs, SHEET_TABS.Costs);
  const budgetRows = parseTableRows(valueRangesByTab.TripBudgets, SHEET_TABS.TripBudgets);
  const actualExpenseRows = parseTableRows(valueRangesByTab.ActualExpenses, SHEET_TABS.ActualExpenses);

  const byTripId = new Map();

  tripRows.forEach((row) => {
    if (!row.trip_id) {
      return;
    }
    const destId = row.destination_id || 'vn';
    const destName = row.destination_name || 'Việt Nam';
    byTripId.set(row.trip_id, {
      tripId: row.trip_id,
      title: row.title || row.city || destName || 'Chuyến đi chưa đặt tên',
      destinationId: destId,
      destinationName: destName,
      city: row.city || '',
      startDate: row.start_date || '',
      endDate: row.end_date || row.start_date || '',
      travelers: row.travelers || '2 người',
      budgetLevel: row.budget_level || 'Cân bằng',
      travelStyle: row.travel_style || 'Khám phá & Văn hóa',
      notes: row.notes || '',
      updatedAt: row.updated_at || '',
      originAirport: '',
      destinationAirport: '',
      holidayContext: '',
      summary: '',
      wallet: [],
      itinerary: [],
      places: [],
      handbook: [],
      costs: [],
      budgetVnd: 0,
      budgetCurrency: getDefaultCurrencyForDestination(destId, destName),
      budgetExchangeRate: 0,
      budgetNotes: '',
      actualExpenses: [],
    });
  });

  walletRows.forEach((row) => {
    const trip = byTripId.get(row.trip_id);
    if (!trip) return;
    trip.wallet.push({
      id: row.item_id || createId('wal'),
      docType: DOC_TYPES.includes(row.doc_type) ? row.doc_type : 'Khác',
      title: row.title || 'Giấy tờ chuyến đi',
      bookingCode: row.booking_code || '',
      provider: row.provider || '',
      dateTime: row.date_time || '',
      locationOrRoute: row.location_or_route || '',
      notes: row.notes || '',
    });
  });

  itineraryRows.forEach((row) => {
    const trip = byTripId.get(row.trip_id);
    if (!trip) return;
    trip.itinerary.push({
      id: row.item_id || createId('itn'),
      dayNumber: Math.max(1, Number.parseInt(row.day_number, 10) || 1),
      date: row.date || '',
      timeSlot: row.time_slot || '',
      activity: row.activity || 'Hoạt động',
      location: row.location || '',
      estimatedCost: row.estimated_cost || '',
      notes: row.notes || '',
    });
  });

  placeRows.forEach((row) => {
    const trip = byTripId.get(row.trip_id);
    if (!trip) return;
    trip.places.push({
      id: row.item_id || createId('plc'),
      name: row.name || 'Địa điểm',
      category: row.category || 'Tham quan',
      area: row.area || '',
      bestTime: row.best_time || '',
      description: row.description || '',
    });
  });

  handbookRows.forEach((row) => {
    const trip = byTripId.get(row.trip_id);
    if (!trip) return;
    trip.handbook.push({
      id: row.item_id || createId('hbk'),
      section: row.section || 'Lưu ý & Khẩn cấp',
      title: row.title || 'Ghi chú',
      content: row.content || '',
    });
  });

  costRows.forEach((row) => {
    const trip = byTripId.get(row.trip_id);
    if (!trip) return;
    trip.costs.push({
      id: row.item_id || createId('cst'),
      category: normalizeCostCategory(row.category),
      title: row.title || 'Khoản chi dự kiến',
      amountVnd: parseVndAmount(row.amount_vnd),
      pricingBasis: normalizePricingBasis(row.pricing_basis),
      notes: row.notes || '',
    });
  });

  budgetRows.forEach((row) => {
    const trip = byTripId.get(row.trip_id);
    if (!trip) return;
    trip.budgetVnd = parseVndAmount(row.budget_vnd);
    if (row.default_currency) {
      trip.budgetCurrency = getCurrencyMeta(row.default_currency).code;
    }
    trip.budgetExchangeRate = parseDecimalAmount(row.exchange_rate);
    trip.budgetNotes = row.notes || '';
  });

  actualExpenseRows.forEach((row) => {
    const trip = byTripId.get(row.trip_id);
    if (!trip) return;
    const currency = getCurrencyMeta(row.currency || trip.budgetCurrency).code;
    const amountOriginal = parseDecimalAmount(row.amount_original);
    const exchangeRate =
      currency === 'VND' ? 1 : parseDecimalAmount(row.exchange_rate) || getCurrencyMeta(currency).fallbackRate;
    const amountVnd = parseVndAmount(row.amount_vnd) || computeConvertedVnd(amountOriginal, currency, exchangeRate);
    trip.actualExpenses.push({
      id: row.expense_id || createId('exp'),
      expenseDate: row.expense_date || '',
      category: normalizeExpenseCategory(row.category),
      title: row.title || 'Khoản chi',
      currency,
      amountOriginal,
      exchangeRate,
      amountVnd,
      paymentMethod: row.payment_method || PAYMENT_METHODS[0],
      notes: row.notes || '',
      createdAt: row.created_at || '',
    });
  });

  byTripId.forEach((trip) => {
    trip.actualExpenses.sort((a, b) => {
      const dateCmp = String(b.expenseDate || '').localeCompare(String(a.expenseDate || ''));
      if (dateCmp !== 0) return dateCmp;
      return String(b.createdAt || '').localeCompare(String(a.createdAt || ''));
    });
  });

  return Array.from(byTripId.values()).sort((a, b) =>
    String(b.updatedAt || b.startDate).localeCompare(String(a.updatedAt || a.startDate))
  );
}

async function readAllTabsFromSheet(spreadsheetId, availableTabNames) {
  const presentTabs = TAB_NAMES.filter((name) => availableTabNames.includes(name));
  const result = {};
  TAB_NAMES.forEach((name) => {
    result[name] = [];
  });
  if (presentTabs.length === 0) {
    return result;
  }

  const queryRanges = presentTabs.map((name) => `ranges=${encodeURIComponent(`'${name}'!A1:Z2000`)}`).join('&');
  const batch = await googleApiFetch(
    `https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(spreadsheetId)}/values:batchGet?${queryRanges}`
  );

  (batch.valueRanges || []).forEach((vr, index) => {
    const tabName = presentTabs[index];
    if (tabName) {
      result[tabName] = Array.isArray(vr.values) ? vr.values : [];
    }
  });
  return result;
}

async function connectAndLoadSpreadsheet(spreadsheetId, options = {}) {
  plannerState.sheet.isBusy = true;
  plannerState.sheet.busyLabel = 'Đang tải dữ liệu từ Google Sheets...';
  renderPlanner();

  try {
    const meta = await fetchSpreadsheetMetadata(spreadsheetId);
    const missingTabs = TAB_NAMES.filter((name) => !meta.existingTabNames.includes(name));

    plannerState.sheet.id = meta.id;
    plannerState.sheet.title = meta.title;
    plannerState.sheet.url = meta.url;
    plannerState.sheet.existingTabNames = meta.existingTabNames;
    plannerState.sheet.needsCreationPrompt = false;
    saveRememberedSheetId(meta.id);

    const valuesByTab = await readAllTabsFromSheet(meta.id, meta.existingTabNames);
    const loadedTrips = parseSavedTripsFromBatch(valuesByTab);
    plannerState.savedTrips = loadedTrips;
    plannerState.sheet.lastSyncedAt = new Date().toISOString();

    const activeId = plannerState.trip.tripId;
    const matchById = loadedTrips.find((t) => t.tripId === activeId);
    const matchByDates =
      !matchById && plannerState.trip.startDate
        ? loadedTrips.find(
            (t) =>
              t.destinationId === plannerState.trip.destinationId &&
              t.startDate === plannerState.trip.startDate &&
              t.endDate === plannerState.trip.endDate
          )
        : null;

    if (matchById || (matchByDates && !plannerState.isDirty)) {
      const matched = matchById || matchByDates;
      plannerState.trip = {
        ...cloneTrip(matched),
        originAirport: plannerState.trip.originAirport || matched.originAirport,
        destinationAirport: plannerState.trip.destinationAirport || matched.destinationAirport,
        holidayContext: plannerState.trip.holidayContext || matched.holidayContext,
      };
      plannerState.isDirty = false;
      plannerState.showSetupForm = plannerState.trip.itinerary.length === 0;
    } else if (loadedTrips.length > 0 && !plannerState.isDirty && !hasTripContent(plannerState.trip)) {
      plannerState.trip = cloneTrip(loadedTrips[0]);
      plannerState.isDirty = false;
      plannerState.showSetupForm = plannerState.trip.itinerary.length === 0;
    }

    persistWorkspaceCache();

    if (missingTabs.length > 0) {
      setNotice(
        'info',
        `Đã liên kết "${meta.title}". File hiện thiếu ${missingTabs.length} tab (${missingTabs.join(', ')}) — ứng dụng sẽ hỏi xác nhận tạo bổ sung khi bạn lưu.`
      );
    } else if (!options.silentIfEmpty || loadedTrips.length > 0) {
      setNotice(
        'success',
        loadedTrips.length > 0
          ? `Đã tải ${loadedTrips.length} chuyến đi từ Google Sheet "${meta.title}".`
          : `Đã kết nối Google Sheet "${meta.title}". Hiện chưa có chuyến đi nào được lưu.`
      );
    }
  } catch (err) {
    console.error('Load spreadsheet error:', err);
    setNotice('error', `Không thể đọc Google Sheet: ${err.message}`);
  } finally {
    plannerState.sheet.isBusy = false;
    plannerState.sheet.busyLabel = '';
    renderPlanner();
  }
}

function serializeTripToTabRows(trip) {
  const updatedAt = new Date().toISOString();
  return {
    Trips: [
      [
        trip.tripId,
        trip.title || '',
        trip.destinationId || '',
        trip.destinationName || '',
        trip.city || '',
        trip.startDate || '',
        trip.endDate || trip.startDate || '',
        trip.travelers || '',
        trip.budgetLevel || '',
        trip.travelStyle || '',
        trip.notes || '',
        updatedAt,
      ],
    ],
    Wallet: (trip.wallet || []).map((item) => [
      trip.tripId,
      item.id || createId('wal'),
      item.docType || 'Khác',
      item.title || '',
      item.bookingCode || '',
      item.provider || '',
      item.dateTime || '',
      item.locationOrRoute || '',
      item.notes || '',
    ]),
    Itinerary: (trip.itinerary || []).map((item) => [
      trip.tripId,
      item.id || createId('itn'),
      String(item.dayNumber || 1),
      item.date || '',
      item.timeSlot || '',
      item.activity || '',
      item.location || '',
      item.estimatedCost || '',
      item.notes || '',
    ]),
    Places: (trip.places || []).map((item) => [
      trip.tripId,
      item.id || createId('plc'),
      item.name || '',
      item.category || 'Tham quan',
      item.area || '',
      item.bestTime || '',
      item.description || '',
    ]),
    Handbook: (trip.handbook || []).map((item) => [
      trip.tripId,
      item.id || createId('hbk'),
      item.section || 'Lưu ý & Khẩn cấp',
      item.title || '',
      item.content || '',
    ]),
    Costs: (trip.costs || []).map((item) => [
      trip.tripId,
      item.id || createId('cst'),
      normalizeCostCategory(item.category),
      item.title || '',
      String(parseVndAmount(item.amountVnd)),
      normalizePricingBasis(item.pricingBasis),
      item.notes || '',
    ]),
    TripBudgets:
      parseVndAmount(trip.budgetVnd) > 0 || trip.budgetNotes || parseDecimalAmount(trip.budgetExchangeRate) > 0
        ? [
            [
              trip.tripId,
              String(parseVndAmount(trip.budgetVnd)),
              getCurrencyMeta(trip.budgetCurrency || getDefaultCurrencyForDestination(trip.destinationId, trip.destinationName)).code,
              String(parseDecimalAmount(trip.budgetExchangeRate) || ''),
              trip.budgetNotes || '',
              updatedAt,
            ],
          ]
        : [],
    ActualExpenses: (trip.actualExpenses || []).map((item) => {
      const code = getCurrencyMeta(item.currency || trip.budgetCurrency).code;
      const orig = parseDecimalAmount(item.amountOriginal);
      const rate = code === 'VND' ? 1 : parseDecimalAmount(item.exchangeRate) || getCurrencyMeta(code).fallbackRate;
      const vnd = parseVndAmount(item.amountVnd) || computeConvertedVnd(orig, code, rate);
      return [
        trip.tripId,
        item.id || createId('exp'),
        item.expenseDate || '',
        normalizeExpenseCategory(item.category),
        item.title || '',
        code,
        String(orig),
        String(rate),
        String(vnd),
        item.paymentMethod || PAYMENT_METHODS[0],
        item.notes || '',
        item.createdAt || updatedAt,
      ];
    }),
  };
}

async function saveTripExpensesToSheetConfirmed(updatedTrip, successMessage) {
  if (!plannerState.sheet.id || !updatedTrip?.tripId) {
    return false;
  }

  plannerState.sheet.isBusy = true;
  plannerState.sheet.busyLabel = 'Đang đồng bộ chi tiêu lên Google Sheets...';
  renderPlanner();

  try {
    if (!cachedAccessToken) {
      const ok = await refreshSheetsTokenInteractive();
      if (!ok) {
        return false;
      }
    }

    const meta = await fetchSpreadsheetMetadata(plannerState.sheet.id);
    const updatedTabNames = await ensureRequiredTabs(meta.id, meta.existingTabNames);
    plannerState.sheet.existingTabNames = updatedTabNames;

    const targetTabs = ['TripBudgets', 'ActualExpenses'];
    const existingValuesByTab = await readAllTabsFromSheet(meta.id, updatedTabNames);
    const serialized = serializeTripToTabRows(updatedTrip);
    const targetTripId = updatedTrip.tripId;

    const nextBatchData = targetTabs.map((tabName) => {
      const cols = SHEET_TABS[tabName];
      const existingRecords = parseTableRows(existingValuesByTab[tabName], cols);
      const preservedOtherRows = existingRecords
        .filter((rec) => rec.trip_id && rec.trip_id !== targetTripId)
        .map((rec) => cols.map((col) => rec[col] ?? ''));
      return {
        range: `'${tabName}'!A1`,
        values: [cols, ...preservedOtherRows, ...serialized[tabName]],
      };
    });

    await googleApiFetch(
      `https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(meta.id)}/values:batchClear`,
      {
        method: 'POST',
        body: JSON.stringify({
          ranges: targetTabs.map((tabName) => `'${tabName}'!A1:Z2000`),
        }),
      }
    );

    await googleApiFetch(
      `https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(meta.id)}/values:batchUpdate`,
      {
        method: 'POST',
        body: JSON.stringify({
          valueInputOption: 'USER_ENTERED',
          data: nextBatchData,
        }),
      }
    );

    // Keep in-memory savedTrips & active planner trip perfectly aligned
    plannerState.savedTrips = plannerState.savedTrips.map((t) =>
      t.tripId === targetTripId ? cloneTrip(updatedTrip) : t
    );
    if (plannerState.trip?.tripId === targetTripId) {
      plannerState.trip.budgetVnd = updatedTrip.budgetVnd;
      plannerState.trip.budgetCurrency = updatedTrip.budgetCurrency;
      plannerState.trip.budgetExchangeRate = updatedTrip.budgetExchangeRate;
      plannerState.trip.budgetNotes = updatedTrip.budgetNotes;
      plannerState.trip.actualExpenses = (updatedTrip.actualExpenses || []).map((item) => ({ ...item }));
    }
    plannerState.sheet.lastSyncedAt = new Date().toISOString();
    persistWorkspaceCache();

    plannerState.expenses.modal = null;
    plannerState.expenses.showBudgetEditor = false;
    setNotice('success', successMessage || `Đã lưu dữ liệu chi tiêu lên Google Sheet "${plannerState.sheet.title}".`);
    return true;
  } catch (err) {
    console.error('Save expenses to sheet failed:', err);
    setNotice('error', `Không thể lưu chi tiêu lên Google Sheets: ${err.message}`);
    return false;
  } finally {
    plannerState.sheet.isBusy = false;
    plannerState.sheet.busyLabel = '';
    renderPlanner();
  }
}

async function saveCurrentTripToSheetConfirmed() {
  if (!plannerState.sheet.id) {
    return;
  }

  plannerState.sheet.isBusy = true;
  plannerState.sheet.busyLabel = 'Đang đồng bộ kế hoạch chuyến đi lên Google Sheets...';
  renderPlanner();

  try {
    const meta = await fetchSpreadsheetMetadata(plannerState.sheet.id);
    const updatedTabNames = await ensureRequiredTabs(meta.id, meta.existingTabNames);
    plannerState.sheet.existingTabNames = updatedTabNames;

    if (Number.isFinite(Number(plannerState.costHeadcount)) && Number(plannerState.costHeadcount) >= 1) {
      const syncedCount = Math.min(20, Math.max(1, Math.round(Number(plannerState.costHeadcount))));
      plannerState.trip.travelers = `${syncedCount} người`;
    }

    const existingValuesByTab = await readAllTabsFromSheet(meta.id, updatedTabNames);
    const currentTripRowsByTab = serializeTripToTabRows(plannerState.trip);
    const activeTripId = plannerState.trip.tripId;

    const nextBatchData = TAB_NAMES.map((tabName) => {
      const cols = SHEET_TABS[tabName];
      const existingRecords = parseTableRows(existingValuesByTab[tabName], cols);
      const preservedOtherRows = existingRecords
        .filter((rec) => rec.trip_id && rec.trip_id !== activeTripId)
        .map((rec) => cols.map((col) => rec[col] ?? ''));
      const combined = [cols, ...preservedOtherRows, ...currentTripRowsByTab[tabName]];
      return {
        range: `'${tabName}'!A1`,
        values: combined,
      };
    });

    await googleApiFetch(
      `https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(meta.id)}/values:batchClear`,
      {
        method: 'POST',
        body: JSON.stringify({
          ranges: TAB_NAMES.map((tabName) => `'${tabName}'!A1:Z2000`),
        }),
      }
    );

    await googleApiFetch(
      `https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(meta.id)}/values:batchUpdate`,
      {
        method: 'POST',
        body: JSON.stringify({
          valueInputOption: 'USER_ENTERED',
          data: nextBatchData,
        }),
      }
    );

    plannerState.trip.updatedAt = new Date().toISOString();
    plannerState.costHeadcount = null;
    plannerState.isDirty = false;
    plannerState.sheet.lastSyncedAt = plannerState.trip.updatedAt;

    const freshValues = {};
    nextBatchData.forEach((entry, idx) => {
      freshValues[TAB_NAMES[idx]] = entry.values;
    });
    plannerState.savedTrips = parseSavedTripsFromBatch(freshValues);
    persistWorkspaceCache();

    setNotice(
      'success',
      `Đã lưu "${plannerState.trip.title}" lên Google Sheet "${plannerState.sheet.title}". Bạn có thể mở Sheet để chỉnh sửa trực tiếp bất cứ lúc nào.`
    );
  } catch (err) {
    console.error('Save to sheet failed:', err);
    setNotice('error', `Không thể lưu lên Google Sheets: ${err.message}`);
  } finally {
    plannerState.sheet.isBusy = false;
    plannerState.sheet.busyLabel = '';
    renderPlanner();
  }
}

async function deleteTripFromSheetConfirmed(tripIdToDelete, tripTitle) {
  if (!plannerState.sheet.id) {
    return;
  }

  plannerState.sheet.isBusy = true;
  plannerState.sheet.busyLabel = 'Đang xóa chuyến đi khỏi Google Sheets...';
  renderPlanner();

  try {
    const meta = await fetchSpreadsheetMetadata(plannerState.sheet.id);
    const existingValuesByTab = await readAllTabsFromSheet(meta.id, meta.existingTabNames);

    const nextBatchData = TAB_NAMES.filter((t) => meta.existingTabNames.includes(t)).map((tabName) => {
      const cols = SHEET_TABS[tabName];
      const existingRecords = parseTableRows(existingValuesByTab[tabName], cols);
      const keptRows = existingRecords
        .filter((rec) => rec.trip_id && rec.trip_id !== tripIdToDelete)
        .map((rec) => cols.map((col) => rec[col] ?? ''));
      return {
        range: `'${tabName}'!A1`,
        values: [cols, ...keptRows],
      };
    });

    await googleApiFetch(
      `https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(meta.id)}/values:batchClear`,
      {
        method: 'POST',
        body: JSON.stringify({
          ranges: nextBatchData.map((item) => `${item.range.split('!')[0]}!A1:Z2000`),
        }),
      }
    );

    await googleApiFetch(
      `https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(meta.id)}/values:batchUpdate`,
      {
        method: 'POST',
        body: JSON.stringify({
          valueInputOption: 'USER_ENTERED',
          data: nextBatchData,
        }),
      }
    );

    const freshValues = {};
    TAB_NAMES.forEach((tab) => {
      freshValues[tab] = [];
    });
    nextBatchData.forEach((entry) => {
      const tabKey = entry.range.split('!')[0].replaceAll("'", '');
      freshValues[tabKey] = entry.values;
    });
    plannerState.savedTrips = parseSavedTripsFromBatch(freshValues);
    plannerState.sheet.lastSyncedAt = new Date().toISOString();

    if (plannerState.trip.tripId === tripIdToDelete) {
      if (plannerState.savedTrips.length > 0) {
        plannerState.trip = cloneTrip(plannerState.savedTrips[0]);
        plannerState.isDirty = false;
        plannerState.showSetupForm = plannerState.trip.itinerary.length === 0;
      } else {
        const bridgeCtx = window.LichNeDongBridge?.getTripContext?.() || {};
        plannerState.trip = createEmptyTrip(bridgeCtx);
        plannerState.isDirty = false;
        plannerState.showSetupForm = true;
      }
      if (isMobilePlansViewport()) {
        setMobileScreen('list', { syncHash: true, replaceHistory: true });
      }
    }

    persistWorkspaceCache();
    setNotice('success', `Đã xóa chuyến đi "${tripTitle}" khỏi Google Sheet.`);
  } catch (err) {
    console.error('Delete trip from sheet failed:', err);
    setNotice('error', `Không thể xóa chuyến đi trên Sheet: ${err.message}`);
  } finally {
    plannerState.sheet.isBusy = false;
    plannerState.sheet.busyLabel = '';
    renderPlanner();
  }
}

// --- Gemini Web Bridge (Prompt Copy + Forgiving JSON Import, no API key needed) ---
async function copyTextWithFallback(text) {
  if (navigator.clipboard && typeof navigator.clipboard.writeText === 'function') {
    try {
      await navigator.clipboard.writeText(text);
      return true;
    } catch {
      // Fall through to execCommand fallback for restricted iframe contexts
    }
  }
  try {
    const textarea = document.createElement('textarea');
    textarea.value = text;
    textarea.setAttribute('readonly', '');
    textarea.style.position = 'fixed';
    textarea.style.top = '-9999px';
    textarea.style.left = '-9999px';
    document.body.appendChild(textarea);
    textarea.select();
    textarea.setSelectionRange(0, textarea.value.length);
    const copied = document.execCommand('copy');
    document.body.removeChild(textarea);
    return Boolean(copied);
  } catch {
    return false;
  }
}

function copyTextSyncForLink(text) {
  let copiedSync = false;
  try {
    const textarea = document.createElement('textarea');
    textarea.value = text;
    textarea.setAttribute('readonly', '');
    textarea.style.position = 'fixed';
    textarea.style.top = '-9999px';
    textarea.style.left = '-9999px';
    document.body.appendChild(textarea);
    textarea.select();
    textarea.setSelectionRange(0, textarea.value.length);
    copiedSync = Boolean(document.execCommand('copy'));
    document.body.removeChild(textarea);
  } catch {
    copiedSync = false;
  }

  let asyncPromise = null;
  if (!copiedSync && navigator.clipboard && typeof navigator.clipboard.writeText === 'function') {
    asyncPromise = navigator.clipboard
      .writeText(text)
      .then(() => true)
      .catch(() => false);
  }

  return { copiedSync, asyncPromise };
}

function parseGeminiJsonResponse(rawText) {
  const trimmed = String(rawText || '').trim();
  if (!trimmed) {
    throw new Error('Vui lòng dán kết quả JSON từ Gemini vào ô trước khi nạp.');
  }

  const candidates = [];

  // 1. Extract from fenced code blocks first (```json ... ``` or ``` ... ```)
  const fenceRegex = /```(?:json)?\s*([\s\S]*?)```/gi;
  let match;
  while ((match = fenceRegex.exec(trimmed)) !== null) {
    if (match[1] && match[1].trim()) {
      candidates.push(match[1].trim());
    }
  }

  // 2. Try raw string directly
  candidates.push(trimmed);

  // 3. Try outermost { ... } or [ ... ] substring in case Gemini added prose around JSON
  const firstBrace = trimmed.indexOf('{');
  const lastBrace = trimmed.lastIndexOf('}');
  if (firstBrace >= 0 && lastBrace > firstBrace) {
    candidates.push(trimmed.slice(firstBrace, lastBrace + 1));
  }
  const firstBracket = trimmed.indexOf('[');
  const lastBracket = trimmed.lastIndexOf(']');
  if (firstBracket >= 0 && lastBracket > firstBracket) {
    candidates.push(trimmed.slice(firstBracket, lastBracket + 1));
  }

  for (const candidate of candidates) {
    const cleaned = candidate
      .replace(/^\uFEFF/, '')
      .replace(/,\s*([}\]])/g, '$1');
    try {
      return JSON.parse(cleaned);
    } catch {
      // Try next candidate
    }
  }

  throw new Error(
    'Chưa nhận diện được khối JSON hợp lệ. Hãy sao chép nguyên khung mã JSON mà Gemini trả về (kể cả trong khung ```json```) rồi dán lại.'
  );
}

function buildTripPlanPrompt(trip) {
  const startDate = trip.startDate || '';
  const endDate = trip.endDate || startDate;
  const totalDays = startDate ? countDays(startDate, endDate) : 4;
  const dayCap = Math.min(totalDays, 10);
  const monthNum = ISO_DATE_PATTERN.test(startDate) ? startDate.slice(5, 7) : '';

  const schemaExample = JSON.stringify(
    {
      tripTitle: `${trip.city || trip.destinationName} ${totalDays} ngày né đông`,
      summary: 'Tóm tắt ngắn gọn 1–2 câu về nhịp độ chuyến đi và cách tránh khung giờ đông.',
      itinerary: [
        {
          dayNumber: 1,
          date: startDate || '2027-05-10',
          timeSlot: '08:30 – 11:00',
          activity: 'Tên hoạt động cụ thể',
          location: 'Khu vực / Địa danh / Ga tàu',
          estimatedCost: '350.000đ',
          notes: 'Mẹo né đông hoặc lưu ý thực tế',
        },
      ],
      places: [
        {
          name: 'Tên địa điểm hoặc quán ăn',
          category: 'Tham quan | Ẩm thực | Mua sắm | Trải nghiệm | Nghỉ dưỡng',
          area: 'Quận / Khu vực',
          bestTime: '07:30 – 09:30 (ít đông)',
          description: 'Lý do nên ghé ngắn gọn 1–2 câu.',
        },
      ],
      handbook: [
        {
          section: 'Nhập cảnh & Visa',
          title: 'Tiêu đề ngắn gọn',
          content: 'Hướng dẫn thực tế 2–3 câu cho du khách Việt Nam.',
        },
      ],
      costs: [
        {
          category: 'Vé máy bay',
          title: 'Vé máy bay khứ hồi',
          amountVnd: 11500000,
          pricingBasis: 'per_person',
          notes: 'Bay thẳng khứ hồi kèm hành lý ký gửi, tính theo 1 người',
        },
        {
          category: 'Lưu trú',
          title: `Khách sạn trung tâm (${Math.max(1, totalDays - 1)} đêm)`,
          amountVnd: 9200000,
          pricingBasis: 'per_group',
          notes: `1 phòng đôi × ${Math.max(1, totalDays - 1)} đêm dùng chung`,
        },
      ],
    },
    null,
    2
  );

  return [
    'Bạn là chuyên gia lập kế hoạch du lịch thực chiến cho du khách Việt Nam.',
    'Hãy lập kế hoạch chi tiết bằng tiếng Việt cho chuyến đi sau:',
    `- Điểm đến: ${trip.destinationName}`,
    `- Thành phố / Khu vực trọng tâm: ${trip.city || trip.destinationName}`,
    startDate ? `- Thời gian: từ ${startDate} đến ${endDate} (${totalDays} ngày)` : '- Thời gian: 4 ngày',
    trip.originAirport && trip.destinationAirport
      ? `- Chặng bay dự kiến: ${trip.originAirport} → ${trip.destinationAirport}`
      : '',
    `- Số người: ${trip.travelers || '2 người'}`,
    `- Mức ngân sách: ${trip.budgetLevel || 'Cân bằng'}`,
    `- Phong cách chuyến đi: ${trip.travelStyle || 'Khám phá & Văn hóa'}`,
    trip.holidayContext ? `- Cảnh báo lễ / cao điểm từ Lịch Né Đông: ${trip.holidayContext}` : '',
    trip.notes ? `- Ghi chú riêng của tôi: ${trip.notes}` : '',
    '',
    'Yêu cầu nội dung:',
    `1. itinerary: Lập lịch chi tiết đủ ${dayCap} ngày${totalDays > dayCap ? ` (tóm lược hợp lý cho tổng ${totalDays} ngày)` : ''}, mỗi ngày 3–4 mốc giờ thực tế sắp xếp gần nhau theo cụm địa lý, kèm chi phí ước tính bằng VND và mẹo né đông.`,
    '2. places: 7–9 địa điểm nổi bật (kết hợp tham quan, ẩm thực địa phương, trải nghiệm), ghi rõ khu vực và khung giờ đẹp ít đông.',
    `3. handbook: Đủ 6 mục thiết yếu cho du khách Việt Nam (Nhập cảnh & Visa, Tiền tệ & Thanh toán, SIM & Kết nối, Di chuyển nội địa, Thời tiết & Hành lý${monthNum ? ` tháng ${monthNum}` : ''}, Lưu ý & Khẩn cấp).`,
    `4. costs: Bảng dự toán chi phí toàn chuyến đi gồm 8–12 khoản chi bằng số nguyên VND (amountVnd) phù hợp mức ngân sách "${trip.budgetLevel || 'Cân bằng'}" và số người "${trip.travelers || '2 người'}", phủ đủ 6 nhóm: "Vé máy bay", "Lưu trú", "Ăn uống", "Di chuyển", "Tham quan & Trải nghiệm", "Visa, SIM & Khác". Đặt pricingBasis là "per_person" (tính cho 1 người: vé bay, ăn uống, vé tham quan, visa/SIM) hoặc "per_group" (dùng chung cả đoàn: phòng khách sạn, thuê xe riêng).`,
    '',
    'QUAN TRỌNG: Chỉ trả về DUY NHẤT 1 khối mã JSON hợp lệ theo đúng cấu trúc dưới đây (không giải thích thêm ngoài khối JSON):',
    '```json',
    schemaExample,
    '```',
  ]
    .filter(Boolean)
    .join('\n');
}

function buildWalletExtractPrompt(rawText, trip) {
  const schemaExample = JSON.stringify(
    {
      documents: [
        {
          docType: 'Vé máy bay',
          title: 'VN300 · SGN → NRT',
          bookingCode: 'ABC123',
          provider: 'Vietnam Airlines',
          dateTime: '10/05/2027 · 00:05 – 08:00 (5h 55m, Bay thẳng)',
          locationOrRoute: 'Tân Sơn Nhất (SGN, Terminal 2) → Narita (NRT, Terminal 1)',
          notes: 'Hành khách: Ông Nguyen Van A (Người lớn), Bà Tran Thi B (Người lớn). Hành lý mỗi khách: 1 × 10kg xách tay, 1 × 23kg ký gửi.',
        },
      ],
    },
    null,
    2
  );

  return [
    'Hãy trích xuất thông tin vé máy bay, đặt phòng khách sạn, bảo hiểm hoặc đặt chỗ từ văn bản dưới đây bằng tiếng Việt.',
    trip?.destinationName
      ? `Bối cảnh chuyến đi: ${trip.destinationName}${trip.startDate ? ` (${trip.startDate} – ${trip.endDate || trip.startDate})` : ''}.`
      : '',
    'Chỉ trích xuất thông tin thực sự có trong văn bản (không tự bịa mã đặt chỗ hay giờ bay). Nếu có nhiều chặng bay hoặc nhiều phòng khách sạn, tách thành từng mục riêng trong mảng documents.',
    'Với vé máy bay: luôn ghi đầy đủ danh sách TẤT CẢ hành khách (Hành khách: ...) và TOÀN BỘ hành lý xách tay + ký gửi của cả đoàn trong trường notes. Nếu các hành khách có mức hành lý giống nhau thì ghi rõ "Hành lý mỗi khách: ..."; nếu từng khách có hành lý khác nhau (VD chỉ 1 số khách mua ký gửi) thì ghi rõ theo từng khách: "Hành lý: Tên khách 1 (xách tay 7kg + ký gửi 20kg); Tên khách 2 (xách tay 7kg)".',
    'Với khách sạn: ghi rõ ngày giờ nhận/trả phòng trong dateTime (VD: "02/04/2026 15:00 – 06/04/2026 11:00 (4 đêm)"), địa chỉ đầy đủ trong locationOrRoute, và ghi khách lưu trú, loại phòng, bữa sáng, chính sách hủy/thanh toán, mã PIN (nếu có) trong notes.',
    'Giá trị docType chỉ dùng một trong 4 loại: "Vé máy bay", "Khách sạn", "Bảo hiểm", "Khác".',
    '',
    'QUAN TRỌNG: Chỉ trả về DUY NHẤT 1 khối mã JSON hợp lệ theo đúng cấu trúc sau:',
    '```json',
    schemaExample,
    '```',
    '',
    '--- NỘI DUNG VÉ / BOOKING ---',
    rawText,
    '--- HẾT NỘI DUNG ---',
  ]
    .filter(Boolean)
    .join('\n');
}

function handleCopyPlanPrompt(event = null) {
  const trip = plannerState.trip;
  if (!ISO_DATE_PATTERN.test(trip.startDate)) {
    event?.preventDefault?.();
    setNotice('error', 'Vui lòng chọn ngày khởi hành hợp lệ trước khi tạo prompt cho Gemini.');
    return;
  }

  const promptText = buildTripPlanPrompt(trip);
  const { copiedSync, asyncPromise } = copyTextSyncForLink(promptText);

  const finalizeFeedback = (copied) => {
    if (copied) {
      plannerState.planPromptCopied = true;
      setNotice(
        'success',
        'Đã sao chép prompt và mở Gemini! Hãy dán (Ctrl+V / Cmd+V) vào khung chat Gemini, sau đó sao chép khối JSON trả về dán vào Bước 2 bên dưới.'
      );
      setTimeout(() => {
        if (plannerState.planPromptCopied) {
          plannerState.planPromptCopied = false;
          renderPlanner();
        }
      }, 2800);
    } else {
      plannerState.showPlanPromptPreview = true;
      setNotice(
        'info',
        'Đã mở Gemini nhưng trình duyệt không cho sao chép tự động. Khung prompt đã được mở bên dưới — hãy bôi đen sao chép rồi dán vào Gemini.'
      );
    }
  };

  // Defer DOM re-render until after the native <a target="_blank"> click finishes bubbling
  if (copiedSync) {
    setTimeout(() => finalizeFeedback(true), 0);
  } else if (asyncPromise) {
    asyncPromise.then((ok) => setTimeout(() => finalizeFeedback(ok), 0));
  } else {
    setTimeout(() => finalizeFeedback(false), 0);
  }
}

function applyGeneratedPlanData(data, sourceLabel = 'Gemini') {
  if (!data || typeof data !== 'object' || Array.isArray(data)) {
    throw new Error('Kết quả kế hoạch cần là đối tượng JSON chứa itinerary, costs, places hoặc handbook.');
  }

  const rawItinerary = Array.isArray(data.itinerary) ? data.itinerary : [];
  const rawPlaces = Array.isArray(data.places) ? data.places : [];
  const rawHandbook = Array.isArray(data.handbook) ? data.handbook : [];
  const rawCosts = Array.isArray(data.costs)
    ? data.costs
    : Array.isArray(data.budget)
    ? data.budget
    : Array.isArray(data.expenses)
    ? data.expenses
    : [];

  if (
    rawItinerary.length === 0 &&
    rawPlaces.length === 0 &&
    rawHandbook.length === 0 &&
    rawCosts.length === 0
  ) {
    throw new Error(
      'Chưa nhận được dữ liệu lịch trình, chi phí, địa điểm hoặc cẩm nang hợp lệ.'
    );
  }

  const trip = plannerState.trip;
  const nextTitle = String(data.tripTitle ?? data.trip_title ?? data.title ?? '').trim();
  if (nextTitle) {
    trip.title = nextTitle;
  }
  const nextSummary = String(data.summary ?? '').trim();
  if (nextSummary) {
    trip.summary = nextSummary;
  }

  if (rawItinerary.length > 0) {
    trip.itinerary = rawItinerary.map((item, idx) => ({
      id: createId('itn'),
      dayNumber: Math.max(1, Number(item.dayNumber ?? item.day_number ?? item.day ?? 1) || 1),
      date: String(item.date ?? trip.startDate ?? '').trim(),
      timeSlot: String(item.timeSlot ?? item.time_slot ?? item.time ?? '').trim(),
      activity: String(item.activity ?? item.title ?? `Hoạt động ${idx + 1}`).trim(),
      location: String(item.location ?? '').trim(),
      estimatedCost: String(item.estimatedCost ?? item.estimated_cost ?? item.cost ?? '').trim(),
      notes: String(item.notes ?? item.note ?? '').trim(),
    }));
    trip.itinerary.sort(
      (a, b) => (a.dayNumber - b.dayNumber) || String(a.timeSlot).localeCompare(String(b.timeSlot))
    );
  }

  if (rawPlaces.length > 0) {
    trip.places = rawPlaces.map((item, idx) => ({
      id: createId('plc'),
      name: String(item.name ?? item.title ?? `Địa điểm ${idx + 1}`).trim(),
      category: String(item.category ?? 'Tham quan').trim(),
      area: String(item.area ?? item.location ?? '').trim(),
      bestTime: String(item.bestTime ?? item.best_time ?? '').trim(),
      description: String(item.description ?? item.notes ?? '').trim(),
    }));
  }

  if (rawHandbook.length > 0) {
    trip.handbook = rawHandbook.map((item, idx) => ({
      id: createId('hbk'),
      section: String(item.section ?? item.category ?? 'Lưu ý & Khẩn cấp').trim(),
      title: String(item.title ?? `Mục ${idx + 1}`).trim(),
      content: String(item.content ?? item.description ?? '').trim(),
    }));
  }

  if (rawCosts.length > 0) {
    trip.costs = rawCosts.map((item, idx) => ({
      id: createId('cst'),
      category: normalizeCostCategory(item.category ?? item.group ?? item.type),
      title: String(item.title ?? item.name ?? item.item ?? `Khoản chi ${idx + 1}`).trim(),
      amountVnd: parseVndAmount(item.amountVnd ?? item.amount_vnd ?? item.amount ?? item.estimatedCost ?? item.cost),
      pricingBasis: normalizePricingBasis(item.pricingBasis ?? item.pricing_basis ?? item.basis ?? item.unit),
      notes: String(item.notes ?? item.note ?? item.description ?? '').trim(),
    }));
  }

  plannerState.planJsonInput = '';
  plannerState.isDirty = true;
  plannerState.showSetupForm = false;
  plannerState.showManualPlanMode = false;
  plannerState.placeFilter = 'all';
  plannerState.costFilter = 'all';
  plannerState.costHeadcount = null;
  if (plannerState.activeTab !== 'costs' || rawCosts.length === 0) {
    plannerState.activeTab =
      rawItinerary.length > 0
        ? 'itinerary'
        : rawCosts.length > 0
        ? 'costs'
        : rawPlaces.length > 0
        ? 'places'
        : 'handbook';
  }

  const costSummaryText =
    rawCosts.length > 0
      ? `, ${rawCosts.length} khoản chi phí (tổng dự kiến ${formatVnd(
          computeCostSummary(trip.costs, getEffectiveTravelerCount()).grandTotal
        )})`
      : '';

  persistWorkspaceCache();
  setNotice(
    'success',
    `Đã tạo ${rawItinerary.length} mốc lịch trình${costSummaryText}, ${rawPlaces.length} địa điểm và ${rawHandbook.length} mục cẩm nang từ ${sourceLabel} (Ví giấy tờ được giữ nguyên). Nhấn "Lưu lên Sheet" để đồng bộ.`
  );
  const bodyEl = document.querySelector('#trip-planner-root .tp-body');
  if (bodyEl) {
    bodyEl.scrollTop = 0;
  }
}

async function handleGeneratePlanViaApi() {
  if (plannerState.isGeneratingPlan) {
    return;
  }

  const trip = plannerState.trip;
  if (!ISO_DATE_PATTERN.test(trip.startDate)) {
    plannerState.showSetupForm = true;
    setNotice('error', 'Vui lòng chọn ngày đi hợp lệ trước khi tạo kế hoạch tự động bằng Gemini.');
    return;
  }

  plannerState.isGeneratingPlan = true;
  plannerState.notice = null;
  if (plannerState.activeTab === 'wallet') {
    plannerState.activeTab = 'itinerary';
  }
  renderPlanner();

  try {
    const response = await fetch('/api/gemini/plan', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        destinationName: trip.destinationName,
        city: trip.city,
        startDate: trip.startDate,
        endDate: trip.endDate || trip.startDate,
        travelers: trip.travelers,
        budgetLevel: trip.budgetLevel,
        travelStyle: trip.travelStyle,
        notes: trip.notes,
        originAirport: trip.originAirport,
        destinationAirport: trip.destinationAirport,
        holidayContext: trip.holidayContext,
      }),
    });

    const payload = await response.json().catch(() => ({}));
    if (!response.ok) {
      throw new Error(
        payload.error || 'Không thể tạo kế hoạch tự động bằng Gemini lúc này.'
      );
    }

    plannerState.isGeneratingPlan = false;
    applyGeneratedPlanData(payload, 'Google Gemini');
  } catch (err) {
    plannerState.isGeneratingPlan = false;
    plannerState.showSetupForm = true;
    plannerState.showManualPlanMode = true;
    setNotice(
      'error',
      `${err.message || 'Không thể tạo kế hoạch tự động bằng Gemini.'} Bạn có thể dùng chế độ thủ công (sao chép prompt sang Gemini Web) đã mở sẵn bên dưới để tiếp tục ngay.`
    );
  }
}

function handleImportPlanJson() {
  try {
    const data = parseGeminiJsonResponse(plannerState.planJsonInput);
    applyGeneratedPlanData(data, 'Gemini Web');
  } catch (err) {
    setNotice('error', err.message || 'Không thể đọc kết quả JSON từ Gemini.');
  }
}

function handleImportCostsFromItinerary() {
  const trip = plannerState.trip;
  const imported = [];
  (trip.itinerary || []).forEach((item) => {
    const amount = parseVndAmount(item.estimatedCost);
    if (amount <= 0) return;
    const textForCat = `${item.activity || ''} ${item.notes || ''}`;
    let category = 'Tham quan & Trải nghiệm';
    if (/ăn|bữa|nhà hàng|quán|ẩm thực|cà phê|cafe|trưa|tối|sáng|buffet|street food/i.test(textForCat)) {
      category = 'Ăn uống';
    } else if (/sân bay|tàu|shinkansen|metro|xe buýt|taxi|grab|di chuyển|chuyển sân bay|vé tàu/i.test(textForCat)) {
      category = 'Di chuyển';
    } else if (/check-in|nhận phòng|khách sạn|resort|homestay/i.test(textForCat)) {
      category = 'Lưu trú';
    }
    imported.push({
      id: createId('cst'),
      category,
      title: `Ngày ${item.dayNumber || 1}: ${item.activity || 'Hoạt động'}`,
      amountVnd: amount,
      pricingBasis: 'per_person',
      notes: [item.location, item.estimatedCost ? `Gốc: ${item.estimatedCost}` : ''].filter(Boolean).join(' · '),
    });
  });

  if (imported.length === 0) {
    setNotice(
      'info',
      'Chưa tìm thấy mốc lịch trình nào có số tiền ước tính cụ thể (VND) để gom tự động. Bạn có thể nhấn "+ Thêm khoản chi" để nhập thủ công.'
    );
    return;
  }

  trip.costs = [...(trip.costs || []), ...imported];
  plannerState.isDirty = true;
  plannerState.costFilter = 'all';
  persistWorkspaceCache();
  const summary = computeCostSummary(trip.costs, getEffectiveTravelerCount());
  setNotice(
    'success',
    `Đã gom ${imported.length} khoản chi từ Lịch trình (tổng dự kiến ${formatVnd(summary.grandTotal)}). Bạn có thể bổ sung thêm vé máy bay và khách sạn ngay bên dưới.`
  );
}

function handleCopyWalletPrompt(event = null) {
  const rawText = plannerState.extractInputText.trim();
  if (rawText.length < 10) {
    event?.preventDefault?.();
    setNotice('error', 'Vui lòng dán nội dung vé máy bay hoặc xác nhận đặt phòng khách sạn (ít nhất 10 ký tự) trước khi tạo prompt.');
    return;
  }

  const promptText = buildWalletExtractPrompt(rawText, plannerState.trip);
  const { copiedSync, asyncPromise } = copyTextSyncForLink(promptText);

  const finalizeFeedback = (copied) => {
    if (copied) {
      plannerState.walletPromptCopied = true;
      setNotice(
        'success',
        'Đã sao chép prompt trích xuất và mở Gemini! Hãy dán (Ctrl+V / Cmd+V) vào Gemini, rồi dán khối JSON trả về vào Bước 2 bên dưới.'
      );
      setTimeout(() => {
        if (plannerState.walletPromptCopied) {
          plannerState.walletPromptCopied = false;
          renderPlanner();
        }
      }, 2800);
    } else {
      setNotice('error', 'Đã mở Gemini nhưng trình duyệt không cho phép sao chép tự động. Vui lòng thử lại hoặc bấm "+ Nhập tay giấy tờ".');
    }
  };

  if (copiedSync) {
    setTimeout(() => finalizeFeedback(true), 0);
  } else if (asyncPromise) {
    asyncPromise.then((ok) => setTimeout(() => finalizeFeedback(ok), 0));
  } else {
    setTimeout(() => finalizeFeedback(false), 0);
  }
}

function formatStructuredBaggageObject(bagObj) {
  if (!bagObj) return '';
  if (typeof bagObj === 'string') return bagObj.trim();
  if (Array.isArray(bagObj)) {
    return bagObj
      .map((entry) => formatStructuredBaggageObject(entry))
      .filter(Boolean)
      .join(', ');
  }
  if (typeof bagObj !== 'object') return '';

  const parts = [];
  const carry =
    bagObj.carryOn ??
    bagObj.carry_on ??
    bagObj.cabin ??
    bagObj.handBaggage ??
    bagObj.hand_baggage ??
    bagObj.xachTay ??
    '';
  const checked =
    bagObj.checked ??
    bagObj.checkedBaggage ??
    bagObj.checked_baggage ??
    bagObj.kyGui ??
    '';
  const detail = bagObj.detail ?? bagObj.allowance ?? bagObj.text ?? bagObj.description ?? '';

  if (carry) {
    const s = String(carry).trim();
    parts.push(/xách tay|carry|cabin/i.test(s) ? s : `xách tay ${s}`);
  }
  if (checked) {
    const s = String(checked).trim();
    parts.push(/ký gửi|kí gửi|checked/i.test(s) ? s : `ký gửi ${s}`);
  }
  if (!parts.length && detail) {
    parts.push(String(detail).trim());
  }
  return parts.join(' + ');
}

function normalizeImportedWalletDoc(doc) {
  const rawType = String(doc?.docType ?? doc?.doc_type ?? 'Khác').trim();
  let dateTime = String(doc?.dateTime ?? doc?.date_time ?? '').trim();
  let locationOrRoute = String(
    doc?.locationOrRoute ?? doc?.location_or_route ?? doc?.address ?? ''
  ).trim();
  let notes = String(doc?.notes ?? doc?.note ?? '').trim();
  const extraSegments = [];

  // Normalize structured hotel check-in / check-out fields if dateTime wasn't populated
  if (!dateTime) {
    const checkIn = String(doc?.checkIn ?? doc?.check_in ?? '').trim();
    const checkOut = String(doc?.checkOut ?? doc?.check_out ?? '').trim();
    const nights = doc?.nights ?? doc?.nightCount ?? doc?.night_count;
    if (checkIn && checkOut) {
      dateTime = `${checkIn} – ${checkOut}${nights ? ` (${nights} đêm)` : ''}`;
    } else if (checkIn) {
      dateTime = checkIn;
    }
  }

  const hasPaxInNotes = /(?:Hành khách|Khách lưu trú|Khách|Người đặt|Passengers?|Guests?)\s*:/i.test(notes);
  const hasBagInNotes = /(?:Hành lý|Baggage|xách tay|ký gửi|kí gửi|carry[\s-]?on|checked)/i.test(notes);

  const rawPassengers =
    doc?.passengers ??
    doc?.passengerList ??
    doc?.passenger_list ??
    doc?.guests ??
    doc?.guestList ??
    doc?.guest_list;
  const paxBagSegments = [];

  if (Array.isArray(rawPassengers) && rawPassengers.length > 0) {
    const paxLabels = [];
    rawPassengers.forEach((p) => {
      if (typeof p === 'string') {
        const clean = p.trim();
        if (clean) paxLabels.push(clean);
        return;
      }
      if (p && typeof p === 'object') {
        const name = String(p.name ?? p.fullName ?? p.full_name ?? p.passenger ?? p.guest ?? '').trim();
        const role = String(p.role ?? p.type ?? p.paxType ?? p.category ?? '').trim();
        if (name) {
          paxLabels.push(role ? `${name} (${role})` : name);
        }
        const bagVal =
          p.baggage ??
          p.luggage ??
          p.baggageAllowance ??
          p.baggage_allowance ??
          (p.carryOn || p.carry_on || p.checked || p.checkedBaggage || p.checked_baggage
            ? {
                carryOn: p.carryOn ?? p.carry_on,
                checked: p.checked ?? p.checkedBaggage ?? p.checked_baggage,
              }
            : null);
        const bagStr = formatStructuredBaggageObject(bagVal);
        if (name && bagStr) {
          paxBagSegments.push(`${name} (${bagStr})`);
        }
      }
    });

    if (paxLabels.length > 0 && !hasPaxInNotes) {
      const paxHeading = rawType === 'Khách sạn' ? 'Khách lưu trú' : 'Hành khách';
      extraSegments.push(`${paxHeading}: ${paxLabels.join(', ')}.`);
    }
  } else if (typeof rawPassengers === 'string' && rawPassengers.trim() && !hasPaxInNotes) {
    const clean = rawPassengers.trim();
    const paxHeading = rawType === 'Khách sạn' ? 'Khách lưu trú' : 'Hành khách';
    extraSegments.push(
      /^(?:Hành khách|Khách lưu trú|Khách)\s*:/i.test(clean) ? clean : `${paxHeading}: ${clean}.`
    );
  }

  // Normalize structured hotel metadata fields if present in JSON
  if (rawType === 'Khách sạn') {
    const roomType = String(doc?.roomType ?? doc?.room_type ?? doc?.room ?? '').trim();
    const roomCount = doc?.roomCount ?? doc?.room_count ?? doc?.rooms;
    if (roomType && !/(?:Loại phòng|Phòng|Room)\s*:/i.test(notes)) {
      const prefix =
        Number.isFinite(Number(roomCount)) && Number(roomCount) > 0 && !/^\d+\s*[×x]/i.test(roomType)
          ? `${Number(roomCount)} × `
          : '';
      extraSegments.push(`Loại phòng: ${prefix}${roomType}.`);
    }
    const meal = String(doc?.meal ?? doc?.breakfast ?? doc?.mealPlan ?? doc?.meal_plan ?? '').trim();
    if (meal && !/(?:bữa sáng|ăn sáng|breakfast|meal)/i.test(notes)) {
      extraSegments.push(`Bữa ăn: ${meal}.`);
    }
    const cancellation = String(
      doc?.cancellation ?? doc?.cancellationPolicy ?? doc?.cancellation_policy ?? ''
    ).trim();
    if (cancellation && !/(?:hủy|cancel|hoàn)/i.test(notes)) {
      extraSegments.push(`Chính sách hủy: ${cancellation}.`);
    }
    const payment = String(doc?.paymentStatus ?? doc?.payment_status ?? doc?.payment ?? '').trim();
    if (payment && !/(?:thanh toán|trả tại|paid|pay at)/i.test(notes)) {
      extraSegments.push(`Thanh toán: ${payment}.`);
    }
    const pin = String(doc?.pin ?? doc?.pinCode ?? doc?.pin_code ?? '').trim();
    if (pin && !/\bPIN\b/i.test(notes)) {
      extraSegments.push(`PIN: ${pin}.`);
    }
    const phone = String(doc?.phone ?? doc?.hotline ?? doc?.tel ?? '').trim();
    if (phone && !/(?:SĐT|Hotline|Tel|Phone)\s*:/i.test(notes)) {
      extraSegments.push(`SĐT: ${phone}.`);
    }
  }

  if (!hasBagInNotes) {
    if (paxBagSegments.length > 0) {
      extraSegments.push(`Hành lý: ${paxBagSegments.join('; ')}.`);
    } else {
      const rawBag =
        doc?.baggage ??
        doc?.luggage ??
        doc?.baggageAllowance ??
        doc?.baggage_allowance ??
        (doc?.carryOn || doc?.carry_on || doc?.checkedBaggage || doc?.checked_baggage
          ? {
              carryOn: doc.carryOn ?? doc.carry_on,
              checked: doc.checkedBaggage ?? doc.checked_baggage,
              perPassenger: doc.baggagePerPassenger ?? doc.perPassenger,
              groupTotal: doc.baggageGroupTotal ?? doc.isGroupTotal,
            }
          : null);

      if (Array.isArray(rawBag) && rawBag.length > 0) {
        const namedBags = [];
        const flatBags = [];
        rawBag.forEach((b) => {
          if (b && typeof b === 'object' && (b.passenger || b.name)) {
            const pName = String(b.passenger ?? b.name).trim();
            const bStr = formatStructuredBaggageObject(b);
            if (pName && bStr) namedBags.push(`${pName} (${bStr})`);
          } else {
            const bStr = formatStructuredBaggageObject(b);
            if (bStr) flatBags.push(bStr);
          }
        });
        if (namedBags.length > 0) {
          extraSegments.push(`Hành lý: ${namedBags.join('; ')}.`);
        } else if (flatBags.length > 0) {
          extraSegments.push(`Hành lý: ${flatBags.join(', ')}.`);
        }
      } else if (rawBag && typeof rawBag === 'object') {
        const bStr = formatStructuredBaggageObject(rawBag);
        if (bStr) {
          const isGroup = Boolean(rawBag.groupTotal || rawBag.isGroupTotal || rawBag.total);
          const isPerPax = Boolean(rawBag.perPassenger || rawBag.per_passenger);
          const prefix = isGroup
            ? 'Hành lý cả đoàn'
            : isPerPax
              ? 'Hành lý mỗi khách'
              : 'Hành lý';
          extraSegments.push(`${prefix}: ${bStr}.`);
        }
      } else if (typeof rawBag === 'string' && rawBag.trim()) {
        const clean = rawBag.trim();
        extraSegments.push(/^Hành lý/i.test(clean) ? clean : `Hành lý: ${clean}.`);
      }
    }
  }

  if (extraSegments.length > 0) {
    notes = notes ? `${notes}${/[.\n]$/.test(notes) ? ' ' : '. '}${extraSegments.join(' ')}` : extraSegments.join(' ');
  }

  return {
    id: createId('wal'),
    docType: DOC_TYPES.includes(rawType) ? rawType : 'Khác',
    title: String(doc?.title ?? doc?.hotelName ?? doc?.hotel_name ?? 'Giấy tờ chuyến đi').trim(),
    bookingCode: String(doc?.bookingCode ?? doc?.booking_code ?? doc?.confirmationCode ?? '').trim(),
    provider: String(doc?.provider ?? doc?.platform ?? '').trim(),
    dateTime,
    locationOrRoute,
    notes,
  };
}

function appendExtractedWalletDocs(docs, sourceLabel = 'Gemini') {
  if (!Array.isArray(docs) || docs.length === 0) {
    throw new Error('Không tìm thấy thông tin vé máy bay hoặc đặt phòng hợp lệ để trích xuất.');
  }

  docs.forEach((doc) => {
    plannerState.trip.wallet.push(normalizeImportedWalletDoc(doc));
  });

  plannerState.extractInputText = '';
  plannerState.walletJsonInput = '';
  plannerState.showManualWalletMode = false;
  plannerState.walletExtractorTripId = String(plannerState.trip.id || '');
  plannerState.showWalletExtractor = false;
  plannerState.isDirty = true;
  persistWorkspaceCache();
  setNotice(
    'success',
    `Đã trích xuất và nạp ${docs.length} mục vào Ví giấy tờ từ ${sourceLabel}. Bạn có thể bấm "Sửa" để tinh chỉnh hoặc "Lưu lên Sheet" để đồng bộ.`
  );
}

async function handleExtractWalletViaApi() {
  if (plannerState.isExtractingDoc) {
    return;
  }

  const rawText = plannerState.extractInputText.trim();
  if (rawText.length < 10) {
    setNotice(
      'error',
      'Vui lòng dán nội dung vé máy bay hoặc xác nhận đặt phòng khách sạn (ít nhất 10 ký tự) trước khi trích xuất.'
    );
    return;
  }

  plannerState.isExtractingDoc = true;
  plannerState.notice = null;
  renderPlanner();

  try {
    const response = await fetch('/api/gemini/extract-document', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        rawText,
        destinationName: plannerState.trip.destinationName,
        startDate: plannerState.trip.startDate,
        endDate: plannerState.trip.endDate || plannerState.trip.startDate,
      }),
    });

    const payload = await response.json().catch(() => ({}));
    if (!response.ok) {
      throw new Error(payload.error || 'Không thể trích xuất giấy tờ tự động lúc này.');
    }

    plannerState.isExtractingDoc = false;
    appendExtractedWalletDocs(payload.documents, 'Google Gemini');
  } catch (err) {
    plannerState.isExtractingDoc = false;
    plannerState.showManualWalletMode = true;
    plannerState.walletExtractorTripId = String(plannerState.trip.id || '');
    plannerState.showWalletExtractor = true;
    setNotice(
      'error',
      `${err.message || 'Không thể trích xuất giấy tờ tự động.'} Bạn có thể dùng chế độ sao chép prompt thủ công đã mở ngay bên dưới.`
    );
  }
}

function handleImportWalletJson() {
  try {
    const parsed = parseGeminiJsonResponse(plannerState.walletJsonInput);
    let docs = [];
    if (Array.isArray(parsed)) {
      docs = parsed;
    } else if (parsed && Array.isArray(parsed.documents)) {
      docs = parsed.documents;
    } else if (parsed && Array.isArray(parsed.wallet)) {
      docs = parsed.wallet;
    } else if (parsed && typeof parsed === 'object' && (parsed.title || parsed.bookingCode || parsed.booking_code)) {
      docs = [parsed];
    }

    if (docs.length === 0) {
      throw new Error('Chưa tìm thấy danh sách documents hợp lệ trong khối JSON bạn dán.');
    }

    appendExtractedWalletDocs(docs, 'Gemini Web');
  } catch (err) {
    setNotice('error', err.message || 'Không thể đọc JSON Ví giấy tờ từ Gemini.');
  }
}

// --- Confirmation Prompts ---
function promptCreateSpreadsheet() {
  plannerState.confirmModal = {
    title: 'Tạo file Google Sheet mới?',
    description:
      'Ứng dụng sẽ tạo một file bảng tính chung trong tài khoản Google của bạn để lưu toàn bộ kế hoạch các chuyến đi.',
    details: [
      `Tên file: ${DEFAULT_SHEET_TITLE}`,
      `Gồm ${TAB_NAMES.length} tab chuẩn hóa: ${TAB_NAMES.join(', ')}`,
      'Bạn có thể mở trực tiếp trên Google Sheets để chỉnh sửa và đồng bộ lại vào ứng dụng bất cứ lúc nào.',
    ],
    confirmLabel: 'Xác nhận tạo Google Sheet',
    danger: false,
    onConfirm: async () => {
      plannerState.confirmModal = null;
      if (!cachedAccessToken) {
        const ok = await refreshSheetsTokenInteractive();
        if (!ok) return;
      }
      await createAppSpreadsheetConfirmed();
    },
  };
  renderPlanner();
}

function promptSaveToSheet() {
  if (!plannerState.sheet.id) {
    promptCreateSpreadsheet();
    return;
  }

  const trip = plannerState.trip;
  if (Number.isFinite(Number(plannerState.costHeadcount)) && Number(plannerState.costHeadcount) >= 1) {
    const syncedCount = Math.min(20, Math.max(1, Math.round(Number(plannerState.costHeadcount))));
    trip.travelers = `${syncedCount} người`;
  }
  const travelersLabel = formatSavedTravelersLabel(trip.travelers, getEffectiveTravelerCount());
  const missingTabs = TAB_NAMES.filter((t) => !plannerState.sheet.existingTabNames.includes(t));
  const details = [
    `File đích: ${plannerState.sheet.title}`,
    `Chuyến đi: ${trip.title}${travelersLabel ? ` · ${travelersLabel}` : ''} (Mã: ${trip.tripId})`,
    `Dữ liệu cập nhật: Ví giấy tờ (${trip.wallet.length} mục) · Lịch trình (${trip.itinerary.length} mốc) · Chi phí (${(trip.costs || []).length} khoản) · Địa điểm (${trip.places.length} điểm) · Cẩm nang (${trip.handbook.length} mục)`,
    'Các chuyến đi khác đã lưu trong cùng file Sheet sẽ được giữ nguyên.',
  ];
  if (missingTabs.length > 0) {
    details.push(`Tự động tạo thêm các tab còn thiếu: ${missingTabs.join(', ')}`);
  }

  plannerState.confirmModal = {
    title: 'Lưu thay đổi lên Google Sheets?',
    description:
      'Thao tác này sẽ cập nhật dữ liệu của chuyến đi hiện tại trong file Google Sheet liên kết.',
    details,
    confirmLabel: 'Xác nhận lưu lên Sheet',
    danger: false,
    onConfirm: async () => {
      plannerState.confirmModal = null;
      if (!cachedAccessToken) {
        const ok = await refreshSheetsTokenInteractive();
        if (!ok) return;
      }
      await saveCurrentTripToSheetConfirmed();
    },
  };
  renderPlanner();
}

async function promptReloadFromSheet() {
  if (!plannerState.sheet.id) {
    return;
  }

  if (!plannerState.isDirty) {
    if (!cachedAccessToken) {
      const ok = await refreshSheetsTokenInteractive();
      if (!ok) return;
    }
    await connectAndLoadSpreadsheet(plannerState.sheet.id);
    return;
  }

  plannerState.confirmModal = {
    title: 'Tải dữ liệu mới từ Google Sheets?',
    description:
      'Bạn đang có chỉnh sửa chưa lưu trên ứng dụng. Tải từ Sheet sẽ thay thế bản nháp hiện tại bằng dữ liệu mới nhất trên Google Sheets.',
    details: [
      `File nguồn: ${plannerState.sheet.title}`,
      `Chuyến đi đang mở: ${plannerState.trip.title}`,
    ],
    confirmLabel: 'Tải và ghi đè bản nháp',
    danger: true,
    onConfirm: async () => {
      plannerState.confirmModal = null;
      if (!cachedAccessToken) {
        const ok = await refreshSheetsTokenInteractive();
        if (!ok) return;
      }
      await connectAndLoadSpreadsheet(plannerState.sheet.id);
    },
  };
  renderPlanner();
}

function promptDeleteCurrentTripFromSheet() {
  const existing = plannerState.savedTrips.find((t) => t.tripId === plannerState.trip.tripId);
  if (!existing || !plannerState.sheet.id) {
    return;
  }

  const trip = plannerState.trip;
  plannerState.confirmModal = {
    title: 'Xóa chuyến đi này khỏi Google Sheet?',
    description:
      `Toàn bộ dòng dữ liệu thuộc chuyến đi này trên cả ${TAB_NAMES.length} tab của file Google Sheet sẽ bị xóa vĩnh viễn.`,
    details: [
      `Chuyến đi: ${trip.title} (Mã: ${trip.tripId})`,
      `Phạm vi xóa: ${trip.wallet.length} giấy tờ · ${trip.itinerary.length} mốc lịch trình · ${(trip.costs || []).length} khoản chi · ${trip.places.length} địa điểm · ${trip.handbook.length} mục cẩm nang`,
    ],
    confirmLabel: 'Xác nhận xóa khỏi Sheet',
    danger: true,
    onConfirm: async () => {
      plannerState.confirmModal = null;
      if (!cachedAccessToken) {
        const ok = await refreshSheetsTokenInteractive();
        if (!ok) return;
      }
      await deleteTripFromSheetConfirmed(trip.tripId, trip.title);
    },
  };
  renderPlanner();
}

// --- Inline CRUD Editor Helpers ---
function openItemEditor(tab, itemId = null) {
  let draft;
  if (tab === 'wallet') {
    const existing = itemId ? plannerState.trip.wallet.find((x) => x.id === itemId) : null;
    draft = existing
      ? { ...existing }
      : {
          id: createId('wal'),
          docType: 'Vé máy bay',
          title: '',
          bookingCode: '',
          provider: '',
          dateTime: plannerState.trip.startDate ? formatViDate(plannerState.trip.startDate) : '',
          locationOrRoute:
            plannerState.trip.originAirport && plannerState.trip.destinationAirport
              ? `${plannerState.trip.originAirport} → ${plannerState.trip.destinationAirport}`
              : '',
          notes: '',
        };
  } else if (tab === 'itinerary') {
    const existing = itemId ? plannerState.trip.itinerary.find((x) => x.id === itemId) : null;
    const maxDay = plannerState.trip.itinerary.reduce((acc, item) => Math.max(acc, item.dayNumber || 1), 1);
    draft = existing
      ? { ...existing }
      : {
          id: createId('itn'),
          dayNumber: maxDay,
          date: plannerState.trip.startDate || '',
          timeSlot: '09:00 – 11:30',
          activity: '',
          location: '',
          estimatedCost: '',
          notes: '',
        };
  } else if (tab === 'places') {
    const existing = itemId ? plannerState.trip.places.find((x) => x.id === itemId) : null;
    draft = existing
      ? { ...existing }
      : {
          id: createId('plc'),
          name: '',
          category: 'Tham quan',
          area: plannerState.trip.city || '',
          bestTime: '08:00 – 10:00 (ít đông)',
          description: '',
        };
  } else if (tab === 'costs') {
    const existing = itemId ? (plannerState.trip.costs || []).find((x) => x.id === itemId) : null;
    draft = existing
      ? {
          ...existing,
          amountInput: existing.amountVnd > 0 ? VND_FORMATTER.format(existing.amountVnd) : '',
        }
      : {
          id: createId('cst'),
          category:
            plannerState.costFilter !== 'all' && COST_CATEGORIES.includes(plannerState.costFilter)
              ? plannerState.costFilter
              : 'Vé máy bay',
          title: '',
          amountVnd: 0,
          amountInput: '',
          pricingBasis: 'per_person',
          notes: '',
        };
  } else {
    const existing = itemId ? plannerState.trip.handbook.find((x) => x.id === itemId) : null;
    draft = existing
      ? { ...existing }
      : {
          id: createId('hbk'),
          section: 'Lưu ý & Khẩn cấp',
          title: '',
          content: '',
        };
  }

  plannerState.editor = {
    tab,
    mode: itemId ? 'edit' : 'add',
    itemId: itemId || draft.id,
    draft,
  };
  renderPlanner();
}

function saveItemEditor() {
  const ed = plannerState.editor;
  if (!ed) return;

  if (ed.tab === 'costs' && !Array.isArray(plannerState.trip.costs)) {
    plannerState.trip.costs = [];
  }
  const list = plannerState.trip[ed.tab];
  if (!Array.isArray(list)) return;

  if (ed.tab === 'wallet' && !ed.draft.title.trim()) {
    setNotice('error', 'Vui lòng nhập tiêu đề cho mục Ví giấy tờ.');
    return;
  }
  if (ed.tab === 'itinerary' && !ed.draft.activity.trim()) {
    setNotice('error', 'Vui lòng nhập tên hoạt động cho mốc lịch trình.');
    return;
  }
  if (ed.tab === 'places' && !ed.draft.name.trim()) {
    setNotice('error', 'Vui lòng nhập tên địa điểm.');
    return;
  }
  if (ed.tab === 'handbook' && !ed.draft.title.trim()) {
    setNotice('error', 'Vui lòng nhập tiêu đề mục cẩm nang.');
    return;
  }
  if (ed.tab === 'costs' && !ed.draft.title.trim()) {
    setNotice('error', 'Vui lòng nhập tên khoản chi phí.');
    return;
  }

  const normalized = { ...ed.draft };
  if (ed.tab === 'itinerary') {
    normalized.dayNumber = Math.max(1, Number.parseInt(normalized.dayNumber, 10) || 1);
  }
  if (ed.tab === 'costs') {
    const rawAmt = normalized.amountInput !== undefined ? normalized.amountInput : normalized.amountVnd;
    normalized.amountVnd = parseVndAmount(rawAmt);
    normalized.category = normalizeCostCategory(normalized.category);
    normalized.pricingBasis = normalizePricingBasis(normalized.pricingBasis);
    normalized.title = String(normalized.title || '').trim();
    normalized.notes = String(normalized.notes || '').trim();
    delete normalized.amountInput;
  }

  if (ed.mode === 'edit') {
    const idx = list.findIndex((item) => item.id === ed.itemId);
    if (idx >= 0) {
      list[idx] = normalized;
    } else {
      list.push(normalized);
    }
  } else {
    list.push(normalized);
  }

  if (ed.tab === 'itinerary') {
    list.sort((a, b) => (a.dayNumber - b.dayNumber) || String(a.timeSlot).localeCompare(String(b.timeSlot)));
  }

  plannerState.editor = null;
  plannerState.isDirty = true;
  plannerState.notice = null;
  persistWorkspaceCache();
  renderPlanner();
}

function deleteItem(tab, itemId) {
  const list = plannerState.trip[tab];
  if (!Array.isArray(list)) return;
  plannerState.trip[tab] = list.filter((item) => item.id !== itemId);
  if (plannerState.editor && plannerState.editor.itemId === itemId) {
    plannerState.editor = null;
  }
  plannerState.isDirty = true;
  persistWorkspaceCache();
  renderPlanner();
}

// --- Rendering ---
function renderGoogleSignInButtonHtml() {
  const isNotReady = !plannerState.authInitialized && !plannerState.authConfigError;
  return `
    <button
      type="button"
      data-planner-action="google-signin"
      class="gsi-material-button"
      ${plannerState.authLoading || isNotReady ? 'disabled' : ''}
    >
      <div class="gsi-material-button-state"></div>
      <div class="gsi-material-button-content-wrapper">
        <div class="gsi-material-button-icon">
          <svg version="1.1" xmlns="http://www.w3.org/2000/svg" viewBox="0 0 48 48" style="display: block;">
            <path fill="#EA4335" d="M24 9.5c3.54 0 6.71 1.22 9.21 3.6l6.85-6.85C35.9 2.38 30.47 0 24 0 14.62 0 6.51 5.38 2.56 13.22l7.98 6.19C12.43 13.72 17.74 9.5 24 9.5z"></path>
            <path fill="#4285F4" d="M46.98 24.55c0-1.57-.15-3.09-.38-4.55H24v9.02h12.94c-.58 2.96-2.26 5.48-4.78 7.18l7.73 6c4.51-4.18 7.09-10.36 7.09-17.65z"></path>
            <path fill="#FBBC05" d="M10.53 28.59c-.48-1.45-.76-2.99-.76-4.59s.27-3.14.76-4.59l-7.98-6.19C.92 16.46 0 20.12 0 24c0 3.88.92 7.54 2.56 10.78l7.97-6.19z"></path>
            <path fill="#34A853" d="M24 48c6.48 0 11.93-2.13 15.89-5.81l-7.73-6c-2.15 1.45-4.92 2.3-8.16 2.3-6.26 0-11.57-4.22-13.47-9.91l-7.98 6.19C6.51 42.62 14.62 48 24 48z"></path>
            <path fill="none" d="M0 0h48v48H0z"></path>
          </svg>
        </div>
        <span class="gsi-material-button-contents">${
          plannerState.authLoading
            ? 'Đang kết nối Google...'
            : isNotReady
            ? 'Đang khởi tạo...'
            : 'Sign in with Google'
        }</span>
      </div>
    </button>
  `;
}

function renderSheetBarHtml(options = {}) {
  const { hideSaveTripBtn = false } = options;
  const { sheet, user, isDirty, savedTrips, trip } = plannerState;
  const isCurrentSavedOnSheet = savedTrips.some((t) => t.tripId === trip.tripId);

  if (!user) {
    return `
      <section class="tp-sheet-bar" aria-label="Kết nối Google Sheets">
        <div class="tp-sheet-bar-row">
          <div class="tp-sheet-bar-info">
            <span class="tp-sheet-dot is-idle" aria-hidden="true"></span>
            <div class="min-w-0">
              <p class="tp-sheet-bar-title truncate">Google Sheets · Chưa kết nối</p>
              ${
                plannerState.authConfigError
                  ? `<p class="tp-sheet-bar-meta">${escapeHtml(plannerState.authConfigError)}</p>`
                  : ''
              }
            </div>
          </div>
          <div class="tp-sheet-bar-actions">
            ${renderGoogleSignInButtonHtml()}
          </div>
        </div>
      </section>
    `;
  }

  if (!sheet.id) {
    return `
      <section class="tp-sheet-bar tp-sheet-bar-setup" aria-label="Khởi tạo Google Sheet">
        <div class="tp-sheet-bar-top">
          <div class="tp-sheet-bar-info">
            <span class="tp-sheet-dot is-idle" aria-hidden="true"></span>
            <span class="tp-sheet-bar-title truncate">${escapeHtml(user.email || user.displayName || 'Đã đăng nhập Google')}</span>
          </div>
          <button type="button" data-planner-action="google-signout" class="tp-text-btn">Đăng xuất</button>
        </div>

        <div class="tp-sheet-setup-actions">
          <button
            type="button"
            data-planner-action="prompt-create-sheet"
            class="tp-sheet-chip-btn is-primary"
            ${sheet.isBusy || plannerState.authLoading ? 'disabled' : ''}
          >
            ${
              sheet.isBusy
                ? escapeHtml(sheet.busyLabel || 'Đang xử lý...')
                : plannerState.authLoading
                ? 'Đang xác nhận...'
                : 'Tạo Sheet mới'
            }
          </button>

          <div class="tp-link-existing-row">
            <input
              type="text"
              value="${escapeHtml(sheet.linkInput)}"
              data-planner-input="sheet-link"
              placeholder="Hoặc dán link / ID Google Sheet có sẵn..."
              aria-label="Link hoặc ID Google Sheet có sẵn"
              class="tp-input"
              style="min-height:1.95rem;padding:0.25rem 0.6rem;font-size:0.78rem;"
            />
            <button
              type="button"
              data-planner-action="link-existing-sheet"
              class="tp-sheet-chip-btn"
              ${sheet.isBusy || plannerState.authLoading ? 'disabled' : ''}
            >
              Liên kết
            </button>
          </div>
        </div>
      </section>
    `;
  }

  const showDirtyDot = !hideSaveTripBtn && isDirty;
  const syncSummaryParts = [
    user.email || user.displayName || '',
    sheet.lastSyncedAt ? `Đồng bộ ${formatTimestamp(sheet.lastSyncedAt)}` : '',
    hideSaveTripBtn
      ? `${savedTrips.length} chuyến đi`
      : isDirty
      ? 'Có thay đổi chưa lưu'
      : isCurrentSavedOnSheet
      ? 'Đã khớp Sheet'
      : 'Chưa lưu chuyến này',
  ].filter(Boolean);

  return `
    <section class="tp-sheet-bar" aria-label="Quản lý đồng bộ Google Sheets">
      <div class="tp-sheet-bar-row">
        <div class="tp-sheet-bar-info">
          <span class="tp-sheet-dot ${showDirtyDot ? 'is-dirty' : ''}" aria-hidden="true"></span>
          <button
            type="button"
            data-planner-action="toggle-sheet-bar"
            class="tp-sheet-title-btn"
            aria-expanded="${sheet.isExpanded ? 'true' : 'false'}"
            title="Nhấn để xem chi tiết liên kết Google Sheet"
          >
            <span class="truncate">${escapeHtml(sheet.title || DEFAULT_SHEET_TITLE)}</span>
          </button>
        </div>

        <div class="tp-sheet-bar-actions">
          <button
            type="button"
            data-planner-action="prompt-reload-sheet"
            class="tp-sheet-chip-btn"
            ${sheet.isBusy || plannerState.authLoading ? 'disabled' : ''}
            title="Tải lại dữ liệu mới nhất từ Google Sheets"
          >
            ${sheet.isBusy ? 'Đang tải...' : 'Tải lại'}
          </button>
          ${
            hideSaveTripBtn
              ? ''
              : `<button
                  type="button"
                  data-planner-action="prompt-save-sheet"
                  class="tp-sheet-chip-btn is-primary"
                  ${sheet.isBusy || plannerState.authLoading ? 'disabled' : ''}
                >
                  ${
                    sheet.isBusy
                      ? 'Đang lưu...'
                      : plannerState.authLoading
                      ? 'Đang xác nhận...'
                      : isDirty
                      ? 'Lưu *'
                      : 'Lưu'
                  }
                </button>`
          }
          <button
            type="button"
            data-planner-action="toggle-sheet-bar"
            class="tp-sheet-expand-btn"
            aria-expanded="${sheet.isExpanded ? 'true' : 'false'}"
            aria-label="${sheet.isExpanded ? 'Thu gọn thông tin Google Sheet' : 'Mở rộng tùy chọn Google Sheet'}"
            title="${sheet.isExpanded ? 'Thu gọn' : 'Tùy chọn Sheet'}"
          >
            <svg fill="none" viewBox="0 0 24 24" stroke="currentColor" stroke-width="2.2" aria-hidden="true">
              <path stroke-linecap="round" stroke-linejoin="round" d="M19.5 8.25l-7.5 7.5-7.5-7.5" />
            </svg>
          </button>
        </div>
      </div>

      ${
        sheet.isExpanded
          ? `
            <div class="tp-sheet-drawer">
              <p class="tp-sheet-bar-meta" style="margin-top:0;">${escapeHtml(syncSummaryParts.join(' · '))}</p>
              <div class="tp-sheet-drawer-links">
                ${
                  sheet.url
                    ? `<a
                        href="${escapeHtml(sanitizeHttpsUrl(sheet.url))}"
                        target="_blank"
                        rel="noopener noreferrer"
                        class="tp-sheet-open-link"
                      >Mở Sheet ↗</a>`
                    : ''
                }
                <button
                  type="button"
                  data-planner-action="copy-sync-link"
                  class="tp-text-btn"
                  title="Sao chép đường dẫn mở sẵn đúng file Google Sheet này trên thiết bị khác"
                >Link máy khác</button>
                <button type="button" data-planner-action="open-sheet-setup" class="tp-text-btn">Đổi Sheet</button>
                <button type="button" data-planner-action="google-signout" class="tp-text-btn">Đăng xuất</button>
              </div>
            </div>
          `
          : ''
      }
    </section>
  `;
}

function renderTripSidebarHtml() {
  const { savedTrips, trip, isDirty } = plannerState;

  const renderTripCard = (item) => {
    const isActive = item.tripId === trip.tripId;
    const cityLabel = getTripCityDisplayLabel(item);
    const days = item.startDate ? countDays(item.startDate, item.endDate || item.startDate) : 0;
    const dateLabel = item.startDate
      ? `${formatShortViDate(item.startDate)}${item.endDate && item.endDate !== item.startDate ? `–${formatShortViDate(item.endDate)}` : ''}${days > 0 ? ` · ${days} ngày` : ''}`
      : 'Chưa chọn ngày';
    const metaText = [item.destinationName || '', dateLabel].filter(Boolean).join(' · ');

    const costsList = Array.isArray(item.costs) ? item.costs : [];
    const costSummary = costsList.length > 0 ? computeCostSummary(costsList, inferTravelerCount(item.travelers)) : null;
    const travelersLabel = formatSavedTravelersLabel(item.travelers, costSummary?.travelerCount);
    const secondaryLine =
      costSummary && costSummary.grandTotal > 0
        ? [formatVnd(costSummary.grandTotal), travelersLabel].filter(Boolean).join(' · ')
        : [
            travelersLabel,
            (item.wallet || []).length > 0 ? `${item.wallet.length} giấy tờ` : '',
            (item.itinerary || []).length > 0 ? `${item.itinerary.length} lịch trình` : '',
            (item.places || []).length > 0 ? `${item.places.length} địa điểm` : '',
          ]
            .filter(Boolean)
            .join(' · ') || 'Chưa có lịch trình';

    const statusTag = isActive && isDirty ? 'Chưa lưu *' : '';

    return `
      <button
        type="button"
        data-planner-action="select-saved-trip"
        data-trip-id="${escapeHtml(item.tripId)}"
        class="tp-trip-card ${isActive ? 'is-active' : ''}"
        aria-pressed="${isActive ? 'true' : 'false'}"
      >
        <div class="tp-trip-card-body">
          <div class="tp-trip-card-title">
            <span class="tp-trip-card-name">
              <span class="tp-trip-flag" aria-hidden="true">${getTripFlagSvg(item)}</span>
              <span class="truncate">${escapeHtml(cityLabel)}</span>
            </span>
            ${statusTag ? `<span class="tp-trip-card-dirty">${escapeHtml(statusTag)}</span>` : ''}
          </div>
          <p class="tp-trip-card-meta truncate">${escapeHtml(metaText)}</p>
          <p class="tp-trip-card-cost truncate">${escapeHtml(secondaryLine)}</p>
        </div>
        <span class="tp-trip-card-chevron" aria-hidden="true">
          <svg class="w-4 h-4" fill="none" viewBox="0 0 24 24" stroke="currentColor" stroke-width="2.2">
            <path stroke-linecap="round" stroke-linejoin="round" d="M8.25 4.5l7.5 7.5-7.5 7.5" />
          </svg>
        </span>
      </button>
    `;
  };

  // Only show trips synced from Google Sheets (never render unsaved drafts in the list)
  const cardsHtml = savedTrips.map((item) => renderTripCard(item));

  return `
    <aside class="tp-sidebar" aria-label="Danh sách chuyến đi">
      <div class="tp-sidebar-head">
        <h2 class="tp-sidebar-title">Chuyến đi của tôi</h2>
        <span class="tp-sidebar-count">${savedTrips.length > 0 ? `${savedTrips.length} từ Sheet` : '0 chuyến đi'}</span>
      </div>

      ${
        cardsHtml.length > 0
          ? `<div class="tp-trip-list">${cardsHtml.join('')}</div>`
          : `<p class="tp-sidebar-empty">Chưa có chuyến đi nào được đồng bộ từ Google Sheet. Hãy kết nối Sheet hoặc bấm "+ Tạo chuyến đi mới" rồi lưu lên Sheet.</p>`
      }

      <div class="tp-sidebar-footer">
        <button type="button" data-planner-action="new-trip" class="tp-btn-primary w-full justify-center">
          + Tạo chuyến đi mới
        </button>
        <button type="button" data-planner-action="go-calendar" class="tp-text-btn text-center">
          ← Chọn ngày trên Lịch né đông
        </button>
      </div>
    </aside>
  `;
}

function renderMobileBackBarHtml(isCurrentSavedOnSheet = false, compactInfo = null) {
  const { sheet, user, isDirty, authLoading, showSetupForm, trip } = plannerState;
  const saveActionHtml = sheet.id
    ? `
      <button
        type="button"
        data-planner-action="prompt-save-sheet"
        class="${isDirty ? 'tp-btn-primary' : 'tp-btn-secondary'} shrink-0"
        ${sheet.isBusy || authLoading ? 'disabled' : ''}
        title="Lưu kế hoạch lên Google Sheets"
      >
        ${sheet.isBusy ? 'Lưu...' : isDirty ? 'Lưu *' : 'Lưu'}
      </button>
    `
    : !user && !plannerState.authConfigError
    ? `
      <button
        type="button"
        data-planner-action="google-signin"
        class="tp-btn-secondary shrink-0"
        ${authLoading ? 'disabled' : ''}
      >
        ${authLoading ? '...' : 'Đăng nhập'}
      </button>
    `
    : '';

  const deleteActionHtml = isCurrentSavedOnSheet
    ? `
      <button
        type="button"
        data-planner-action="prompt-delete-trip"
        class="tp-btn-danger-ghost tp-mobile-icon-btn shrink-0"
        aria-label="Xóa chuyến đi này"
        title="Xóa chuyến đi"
        ${sheet.isBusy || authLoading ? 'disabled' : ''}
      >
        <svg class="w-4 h-4" fill="none" viewBox="0 0 24 24" stroke="currentColor" stroke-width="2" aria-hidden="true">
          <path stroke-linecap="round" stroke-linejoin="round" d="M14.74 9l-.346 9m-4.788 0L9.26 9m9.968-3.21c.342.052.682.107 1.022.166m-1.022-.165L18.16 19.673a2.25 2.25 0 01-2.244 2.077H8.084a2.25 2.25 0 01-2.244-2.077L4.772 5.79m14.456 0a48.108 48.108 0 00-3.478-.397m-12 .562c.34-.059.68-.114 1.022-.165m0 0a48.11 48.11 0 013.478-.397m7.5 0v-.916c0-1.18-.91-2.164-2.09-2.201a51.964 51.964 0 00-3.32 0c-1.18.037-2.09 1.022-2.09 2.201v.916m7.5 0a48.667 48.667 0 00-7.5 0" />
        </svg>
      </button>
    `
    : '';

  const titleText = compactInfo?.title || trip.title || 'Lập kế hoạch chuyến đi';
  const metaText = compactInfo?.metaText || '';
  const costText = compactInfo?.costText || '';

  return `
    <div class="tp-mobile-back-bar">
      <button
        type="button"
        data-planner-action="mobile-back-to-list"
        class="tp-mobile-back-btn tp-mobile-icon-btn"
        aria-label="Quay lại danh sách chuyến đi"
        title="Danh sách chuyến đi"
      >
        <svg class="w-4 h-4 shrink-0" fill="none" viewBox="0 0 24 24" stroke="currentColor" stroke-width="2.4" aria-hidden="true">
          <path stroke-linecap="round" stroke-linejoin="round" d="M15.75 19.5L8.25 12l7.5-7.5" />
        </svg>
      </button>

      <div class="tp-mobile-title-block">
        <p class="tp-mobile-bar-title">
          <span class="tp-trip-flag tp-trip-flag-sm" aria-hidden="true">${getTripFlagSvg(trip)}</span>
          <span class="tp-mobile-bar-title-text">${escapeHtml(titleText)}</span>
        </p>
        <p class="tp-mobile-bar-meta">${escapeHtml(metaText)}${
          metaText && costText ? ' · ' : ''
        }${costText ? `<span class="tp-meta-cost">${escapeHtml(costText)}</span>` : ''}</p>
      </div>

      <div class="tp-mobile-top-actions">
        <button
          type="button"
          data-planner-action="toggle-setup-form"
          class="${showSetupForm ? 'tp-btn-dark' : 'tp-btn-secondary'} tp-mobile-icon-btn shrink-0"
          aria-expanded="${showSetupForm ? 'true' : 'false'}"
          aria-label="${showSetupForm ? 'Ẩn tùy chỉnh Gemini' : 'Tùy chỉnh & Tạo bằng Gemini'}"
          title="${showSetupForm ? 'Ẩn tùy chỉnh Gemini' : 'Tùy chỉnh & Tạo bằng Gemini'}"
        >
          <svg class="w-4 h-4" fill="none" viewBox="0 0 24 24" stroke="currentColor" stroke-width="2" aria-hidden="true">
            <path stroke-linecap="round" stroke-linejoin="round" d="M9.813 15.904L9 18.75l-.813-2.846a4.5 4.5 0 00-3.09-3.09L2.25 12l2.846-.813a4.5 4.5 0 003.09-3.09L9 5.25l.813 2.846a4.5 4.5 0 003.09 3.09L15.75 12l-2.846.813a4.5 4.5 0 00-3.09 3.09zM18.259 8.715L18 9.75l-.259-1.035a3.375 3.375 0 00-2.455-2.456L14.25 6l1.036-.259a3.375 3.375 0 002.455-2.456L18 2.25l.259 1.035a3.375 3.375 0 002.456 2.456L21.75 6l-1.035.259a3.375 3.375 0 00-2.456 2.456z" />
          </svg>
        </button>
        ${deleteActionHtml}
        ${saveActionHtml}
      </div>
    </div>
  `;
}

function renderSetupFormHtml() {
  if (!plannerState.showSetupForm) {
    return '';
  }

  const trip = plannerState.trip;
  const days = trip.startDate ? countDays(trip.startDate, trip.endDate) : 1;

  return `
    <section class="tp-panel" aria-label="Thiết lập tạo kế hoạch với Google Gemini">
      <div class="tp-panel-head">
        <div>
          <h3 class="tp-panel-title">Tạo kế hoạch chi tiết bằng Google Gemini</h3>
          <p class="tp-panel-sub">
            ${escapeHtml(
              [
                trip.destinationName,
                trip.startDate ? `${formatViDate(trip.startDate)} – ${formatViDate(trip.endDate || trip.startDate)} (${days} ngày)` : 'Chọn ngày đi và ngày về',
                trip.holidayContext || '',
              ]
                .filter(Boolean)
                .join(' · ')
            )}
          </p>
        </div>
      </div>

      <div class="tp-form-grid">
        <div class="tp-field tp-field-span-2">
          <label for="tp-title" class="tp-label">Tên chuyến đi</label>
          <input
            id="tp-title"
            type="text"
            value="${escapeHtml(trip.title)}"
            data-trip-field="title"
            placeholder="VD: Tokyo – Kyoto 6 ngày né đông"
            class="tp-input"
          />
        </div>

        <div class="tp-field tp-field-span-2">
          <label for="tp-city" class="tp-label">Thành phố / Khu vực trọng tâm</label>
          <input
            id="tp-city"
            type="text"
            value="${escapeHtml(trip.city)}"
            data-trip-field="city"
            placeholder="VD: Tokyo – Kyoto, Đà Nẵng – Hội An..."
            class="tp-input"
          />
        </div>

        <div class="tp-field">
          <label for="tp-start-date" class="tp-label">Ngày đi</label>
          <input
            id="tp-start-date"
            type="date"
            value="${escapeHtml(trip.startDate)}"
            data-trip-field="startDate"
            class="tp-input"
          />
        </div>

        <div class="tp-field">
          <label for="tp-end-date" class="tp-label">Ngày về</label>
          <input
            id="tp-end-date"
            type="date"
            value="${escapeHtml(trip.endDate || trip.startDate)}"
            min="${escapeHtml(trip.startDate)}"
            data-trip-field="endDate"
            class="tp-input"
          />
        </div>

        <div class="tp-field">
          <label for="tp-travelers" class="tp-label">Số người</label>
          <select id="tp-travelers" data-trip-field="travelers" class="tp-select">
            ${(
              trip.travelers && !TRAVELER_OPTIONS.includes(trip.travelers)
                ? [trip.travelers, ...TRAVELER_OPTIONS]
                : TRAVELER_OPTIONS
            )
              .map(
                (opt) => `<option value="${escapeHtml(opt)}" ${trip.travelers === opt ? 'selected' : ''}>${escapeHtml(opt)}</option>`
              )
              .join('')}
          </select>
        </div>

        <div class="tp-field">
          <label for="tp-budget" class="tp-label">Mức ngân sách</label>
          <select id="tp-budget" data-trip-field="budgetLevel" class="tp-select">
            ${BUDGET_OPTIONS.map(
              (opt) => `<option value="${escapeHtml(opt)}" ${trip.budgetLevel === opt ? 'selected' : ''}>${escapeHtml(opt)}</option>`
            ).join('')}
          </select>
        </div>

        <div class="tp-field tp-field-span-2">
          <label for="tp-style" class="tp-label">Phong cách du lịch</label>
          <select id="tp-style" data-trip-field="travelStyle" class="tp-select">
            ${STYLE_OPTIONS.map(
              (opt) => `<option value="${escapeHtml(opt)}" ${trip.travelStyle === opt ? 'selected' : ''}>${escapeHtml(opt)}</option>`
            ).join('')}
          </select>
        </div>

        <div class="tp-field tp-field-span-2">
          <label for="tp-notes" class="tp-label">Ghi chú thêm cho Gemini (không bắt buộc)</label>
          <input
            id="tp-notes"
            type="text"
            value="${escapeHtml(trip.notes)}"
            data-trip-field="notes"
            placeholder="VD: Ưu tiên tàu điện, hạn chế đi bộ nhiều, thích cà phê địa phương..."
            class="tp-input"
          />
        </div>
      </div>

      <div class="tp-hybrid-actions">
        <div class="tp-hybrid-primary-row">
          <button
            type="button"
            data-planner-action="generate-plan-api"
            class="tp-btn-dark"
            ${plannerState.isGeneratingPlan ? 'disabled' : ''}
          >
            ${plannerState.isGeneratingPlan ? 'Đang tạo kế hoạch với Gemini...' : 'Tạo tự động bằng Gemini'}
          </button>
          <button
            type="button"
            data-planner-action="toggle-manual-plan-mode"
            class="tp-btn-secondary"
            aria-expanded="${plannerState.showManualPlanMode ? 'true' : 'false'}"
          >
            ${plannerState.showManualPlanMode ? 'Ẩn chế độ thủ công ▴' : 'Dùng Gemini Web thủ công ▾'}
          </button>
        </div>
        <p class="tp-hybrid-hint">
          Tự động điền Lịch trình, Chi phí dự kiến, Địa điểm & Cẩm nang ngay trong ứng dụng (Ví giấy tờ được giữ nguyên). Nếu hết hạn mức miễn phí, bạn có thể mở chế độ sao chép prompt thủ công dự phòng.
        </p>
      </div>

      ${
        plannerState.showManualPlanMode
          ? `
            <div class="tp-gemini-steps">
              <div class="tp-step-block">
                <div class="tp-step-head">
                  <span class="tp-step-title">Bước 1. Sao chép prompt chuẩn & gửi sang Google Gemini Web</span>
                  <button type="button" data-planner-action="toggle-plan-prompt-preview" class="tp-text-btn">
                    ${plannerState.showPlanPromptPreview ? 'Ẩn prompt' : 'Xem trước prompt'}
                  </button>
                </div>
                <div class="tp-step-actions">
                  <a
                    href="https://gemini.google.com/app"
                    target="_blank"
                    rel="noopener noreferrer"
                    data-planner-action="copy-plan-prompt"
                    class="tp-btn-primary"
                  >
                    ${plannerState.planPromptCopied ? 'Đã sao chép & mở Gemini ✓' : 'Sao chép prompt & Mở Gemini ↗'}
                  </a>
                </div>
                ${
                  plannerState.showPlanPromptPreview
                    ? `<textarea readonly rows="5" class="tp-textarea tp-prompt-preview" aria-label="Xem trước prompt cho Gemini">${escapeHtml(
                        buildTripPlanPrompt(trip)
                      )}</textarea>`
                    : ''
                }
              </div>

              <div class="tp-step-block">
                <label for="tp-plan-json-input" class="tp-step-title">Bước 2. Dán kết quả JSON từ Gemini vào đây để tự động điền kế hoạch</label>
                <textarea
                  id="tp-plan-json-input"
                  rows="4"
                  data-planner-input="plan-json"
                  placeholder="Dán nguyên câu trả lời (khối JSON) từ Gemini vào đây — Ví giấy tờ hiện có sẽ luôn được giữ nguyên..."
                  class="tp-textarea tp-mono"
                >${escapeHtml(plannerState.planJsonInput)}</textarea>
                <div class="tp-step-actions">
                  <button type="button" data-planner-action="import-plan-json" class="tp-btn-dark">
                    Nạp Lịch trình, Chi phí, Địa điểm & Cẩm nang
                  </button>
                  ${
                    plannerState.planJsonInput
                      ? `<button type="button" data-planner-action="clear-plan-json" class="tp-text-btn">Xóa ô dán</button>`
                      : ''
                  }
                </div>
              </div>
            </div>
          `
          : ''
      }
    </section>
  `;
}

function renderLoadingSkeletonHtml(label) {
  return `
    <div class="tp-skeleton-wrap" role="status" aria-live="polite">
      <p class="tp-skeleton-label">${escapeHtml(label)}</p>
      <div class="tp-skeleton-line tp-skeleton-w-60"></div>
      <div class="tp-skeleton-line tp-skeleton-w-100"></div>
      <div class="tp-skeleton-line tp-skeleton-w-85"></div>
      <div class="tp-skeleton-line tp-skeleton-w-92"></div>
    </div>
  `;
}

function renderItemEditorHtml(tab) {
  const ed = plannerState.editor;
  if (!ed || ed.tab !== tab) {
    return '';
  }

  const d = ed.draft;
  const heading = ed.mode === 'edit' ? 'Chỉnh sửa mục' : 'Thêm mục mới';

  if (tab === 'wallet') {
    return `
      <div class="tp-inline-editor">
        <p class="tp-editor-title">${heading} · Ví giấy tờ</p>
        <div class="tp-form-grid">
          <div class="tp-field">
            <label class="tp-label">Loại giấy tờ</label>
            <select data-editor-field="docType" class="tp-select">
              ${DOC_TYPES.map((t) => `<option value="${escapeHtml(t)}" ${d.docType === t ? 'selected' : ''}>${escapeHtml(t)}</option>`).join('')}
            </select>
          </div>
          <div class="tp-field">
            <label class="tp-label">Mã đặt chỗ / PNR</label>
            <input type="text" value="${escapeHtml(d.bookingCode)}" data-editor-field="bookingCode" placeholder="VD: ABC123" class="tp-input tp-mono" />
          </div>
          <div class="tp-field tp-field-span-2">
            <label class="tp-label">Tiêu đề (chặng bay hoặc tên khách sạn)</label>
            <input type="text" value="${escapeHtml(d.title)}" data-editor-field="title" placeholder="VD: VN300 · SGN → NRT hoặc Hotel Gracery Shinjuku" class="tp-input" />
          </div>
          <div class="tp-field">
            <label class="tp-label">Hãng / Nhà cung cấp</label>
            <input type="text" value="${escapeHtml(d.provider)}" data-editor-field="provider" placeholder="VD: Vietnam Airlines, Agoda..." class="tp-input" />
          </div>
          <div class="tp-field">
            <label class="tp-label">Ngày giờ / Nhận–Trả phòng</label>
            <input type="text" value="${escapeHtml(d.dateTime)}" data-editor-field="dateTime" placeholder="VD: 10/05 00:05 – 08:00" class="tp-input" />
          </div>
          <div class="tp-field tp-field-span-2">
            <label class="tp-label">Chặng bay / Địa chỉ</label>
            <input type="text" value="${escapeHtml(d.locationOrRoute)}" data-editor-field="locationOrRoute" placeholder="VD: TSN Terminal 2 → Narita T1 hoặc địa chỉ khách sạn" class="tp-input" />
          </div>
          <div class="tp-field tp-field-span-2">
            <label class="tp-label">Ghi chú (hành lý, chính sách hủy, tên khách...)</label>
            <input type="text" value="${escapeHtml(d.notes)}" data-editor-field="notes" placeholder="VD: Hành lý ký gửi 23kg, hủy miễn phí trước 05/05" class="tp-input" />
          </div>
        </div>
        <div class="tp-editor-actions">
          <button type="button" data-planner-action="cancel-editor" class="tp-btn-secondary">Hủy</button>
          <button type="button" data-planner-action="save-editor" class="tp-btn-primary">Lưu vào Ví giấy tờ</button>
        </div>
      </div>
    `;
  }

  if (tab === 'itinerary') {
    return `
      <div class="tp-inline-editor">
        <p class="tp-editor-title">${heading} · Lịch trình</p>
        <div class="tp-form-grid">
          <div class="tp-field">
            <label class="tp-label">Ngày thứ</label>
            <input type="number" min="1" max="30" value="${escapeHtml(d.dayNumber)}" data-editor-field="dayNumber" class="tp-input" />
          </div>
          <div class="tp-field">
            <label class="tp-label">Ngày (YYYY-MM-DD)</label>
            <input type="date" value="${escapeHtml(d.date)}" data-editor-field="date" class="tp-input" />
          </div>
          <div class="tp-field">
            <label class="tp-label">Khung giờ</label>
            <input type="text" value="${escapeHtml(d.timeSlot)}" data-editor-field="timeSlot" placeholder="VD: 08:30 – 11:00" class="tp-input" />
          </div>
          <div class="tp-field">
            <label class="tp-label">Chi phí dự kiến</label>
            <input type="text" value="${escapeHtml(d.estimatedCost)}" data-editor-field="estimatedCost" placeholder="VD: 350.000đ hoặc Miễn phí" class="tp-input" />
          </div>
          <div class="tp-field tp-field-span-2">
            <label class="tp-label">Hoạt động</label>
            <input type="text" value="${escapeHtml(d.activity)}" data-editor-field="activity" placeholder="VD: Tham quan đền Senso-ji sớm để né đoàn khách" class="tp-input" />
          </div>
          <div class="tp-field tp-field-span-2">
            <label class="tp-label">Địa điểm / Ga tàu</label>
            <input type="text" value="${escapeHtml(d.location)}" data-editor-field="location" placeholder="VD: Asakusa, Tokyo" class="tp-input" />
          </div>
          <div class="tp-field tp-field-span-2">
            <label class="tp-label">Ghi chú & mẹo né đông</label>
            <input type="text" value="${escapeHtml(d.notes)}" data-editor-field="notes" placeholder="VD: Nên đi trước 08:30, mua vé trước online" class="tp-input" />
          </div>
        </div>
        <div class="tp-editor-actions">
          <button type="button" data-planner-action="cancel-editor" class="tp-btn-secondary">Hủy</button>
          <button type="button" data-planner-action="save-editor" class="tp-btn-primary">Lưu mốc lịch trình</button>
        </div>
      </div>
    `;
  }

  if (tab === 'places') {
    return `
      <div class="tp-inline-editor">
        <p class="tp-editor-title">${heading} · Địa điểm nên đến</p>
        <div class="tp-form-grid">
          <div class="tp-field tp-field-span-2">
            <label class="tp-label">Tên địa điểm</label>
            <input type="text" value="${escapeHtml(d.name)}" data-editor-field="name" placeholder="VD: Chợ cá Nishiki, Bảo tàng TeamLab..." class="tp-input" />
          </div>
          <div class="tp-field">
            <label class="tp-label">Phân loại</label>
            <select data-editor-field="category" class="tp-select">
              ${PLACE_CATEGORY_OPTIONS.map((c) => `<option value="${escapeHtml(c)}" ${d.category === c ? 'selected' : ''}>${escapeHtml(c)}</option>`).join('')}
            </select>
          </div>
          <div class="tp-field">
            <label class="tp-label">Khu vực</label>
            <input type="text" value="${escapeHtml(d.area)}" data-editor-field="area" placeholder="VD: Shibuya, Quận 1..." class="tp-input" />
          </div>
          <div class="tp-field tp-field-span-2">
            <label class="tp-label">Khung giờ đẹp / né đông</label>
            <input type="text" value="${escapeHtml(d.bestTime)}" data-editor-field="bestTime" placeholder="VD: Sáng sớm 07:30–09:00 hoặc sau 17:00" class="tp-input" />
          </div>
          <div class="tp-field tp-field-span-2">
            <label class="tp-label">Mô tả ngắn</label>
            <textarea rows="2" data-editor-field="description" placeholder="Lý do nên ghé hoặc món nên thử..." class="tp-textarea">${escapeHtml(d.description)}</textarea>
          </div>
        </div>
        <div class="tp-editor-actions">
          <button type="button" data-planner-action="cancel-editor" class="tp-btn-secondary">Hủy</button>
          <button type="button" data-planner-action="save-editor" class="tp-btn-primary">Lưu địa điểm</button>
        </div>
      </div>
    `;
  }

  if (tab === 'costs') {
    return `
      <div class="tp-inline-editor">
        <p class="tp-editor-title">${heading} · Chi phí dự kiến</p>
        <div class="tp-form-grid">
          <div class="tp-field">
            <label class="tp-label">Nhóm chi phí</label>
            <select data-editor-field="category" class="tp-select">
              ${COST_CATEGORIES.map((c) => `<option value="${escapeHtml(c)}" ${d.category === c ? 'selected' : ''}>${escapeHtml(c)}</option>`).join('')}
            </select>
          </div>
          <div class="tp-field">
            <label class="tp-label">Đơn vị tính</label>
            <select data-editor-field="pricingBasis" class="tp-select">
              ${COST_BASIS_OPTIONS.map((opt) => `<option value="${opt.value}" ${d.pricingBasis === opt.value ? 'selected' : ''}>${escapeHtml(opt.label)}</option>`).join('')}
            </select>
          </div>
          <div class="tp-field tp-field-span-2">
            <label class="tp-label">Tên khoản chi</label>
            <input type="text" value="${escapeHtml(d.title)}" data-editor-field="title" placeholder="VD: Vé máy bay khứ hồi SGN – NRT, Khách sạn 4 đêm..." class="tp-input" />
          </div>
          <div class="tp-field">
            <label class="tp-label">Số tiền dự kiến (VND)</label>
            <input type="text" inputmode="numeric" value="${escapeHtml(d.amountInput ?? (d.amountVnd || ''))}" data-editor-field="amountInput" placeholder="VD: 4.500.000 hoặc 4,5 triệu" class="tp-input tp-mono" />
          </div>
          <div class="tp-field">
            <label class="tp-label">Ghi chú tính toán</label>
            <input type="text" value="${escapeHtml(d.notes)}" data-editor-field="notes" placeholder="VD: 1 phòng đôi × 4 đêm, gồm ăn sáng" class="tp-input" />
          </div>
        </div>
        <div class="tp-editor-actions">
          <button type="button" data-planner-action="cancel-editor" class="tp-btn-secondary">Hủy</button>
          <button type="button" data-planner-action="save-editor" class="tp-btn-primary">Lưu khoản chi</button>
        </div>
      </div>
    `;
  }

  return `
    <div class="tp-inline-editor">
      <p class="tp-editor-title">${heading} · Cẩm nang điểm đến</p>
      <div class="tp-form-grid">
        <div class="tp-field">
          <label class="tp-label">Hạng mục</label>
          <select data-editor-field="section" class="tp-select">
            ${HANDBOOK_SECTIONS.map((s) => `<option value="${escapeHtml(s)}" ${d.section === s ? 'selected' : ''}>${escapeHtml(s)}</option>`).join('')}
          </select>
        </div>
        <div class="tp-field">
          <label class="tp-label">Tiêu đề ngắn</label>
          <input type="text" value="${escapeHtml(d.title)}" data-editor-field="title" placeholder="VD: Thẻ IC Suica / Pasmo trên Apple Wallet" class="tp-input" />
        </div>
        <div class="tp-field tp-field-span-2">
          <label class="tp-label">Nội dung chi tiết</label>
          <textarea rows="3" data-editor-field="content" placeholder="Ghi chú cụ thể cần chuẩn bị khi đến nơi..." class="tp-textarea">${escapeHtml(d.content)}</textarea>
        </div>
      </div>
      <div class="tp-editor-actions">
        <button type="button" data-planner-action="cancel-editor" class="tp-btn-secondary">Hủy</button>
        <button type="button" data-planner-action="save-editor" class="tp-btn-primary">Lưu mục cẩm nang</button>
      </div>
    </div>
  `;
}

const WALLET_ICON_SVGS = {
  flight:
    '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M17.8 19.2 16 11l3.5-3.5C21 6 21.5 4 21 3c-1-.5-3 0-4.5 1.5L13 8 4.8 6.2c-.5-.1-.9.1-1.1.5l-.3.5c-.2.5-.1 1 .3 1.3L9 12l-2 3H4l-1 1 3 2 2 3 1-1v-3l3-2 3.5 5.3c.3.4.8.5 1.3.3l.5-.2c.4-.3.6-.7.5-1.2z"/></svg>',
  hotel:
    '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M3 21h18"/><path d="M5 21V7l8-4v18"/><path d="M19 21V11l-6-4"/><path d="M9 9v.01"/><path d="M9 12v.01"/><path d="M9 15v.01"/><path d="M9 18v.01"/></svg>',
  insurance:
    '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M12 22s8-4 8-10V5l-8-3-8 3v7c0 6 8 10 8 10z"/><path d="m9 12 2 2 4-4"/></svg>',
  other:
    '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/><polyline points="14 2 14 8 20 8"/><line x1="8" y1="13" x2="16" y2="13"/><line x1="8" y1="17" x2="13" y2="17"/></svg>',
  calendar:
    '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><rect x="3" y="4" width="18" height="18" rx="2"/><line x1="16" y1="2" x2="16" y2="6"/><line x1="8" y1="2" x2="8" y2="6"/><line x1="3" y1="10" x2="21" y2="10"/></svg>',
  pin:
    '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M20 10c0 6-8 12-8 12s-8-6-8-12a8 8 0 0 1 16 0Z"/><circle cx="12" cy="10" r="3"/></svg>',
  luggage:
    '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><rect x="6" y="7" width="12" height="13" rx="2"/><path d="M9 7V5a2 2 0 0 1 2-2h2a2 2 0 0 1 2 2v2"/><line x1="9" y1="11" x2="9" y2="16"/><line x1="15" y1="11" x2="15" y2="16"/></svg>',
  user:
    '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M19 21v-2a4 4 0 0 0-4-4H9a4 4 0 0 0-4 4v2"/><circle cx="12" cy="7" r="4"/></svg>',
  bed:
    '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M2 4v16"/><path d="M2 8h18a2 2 0 0 1 2 2v10"/><path d="M2 17h20"/><path d="M6 8v9"/></svg>',
  moon:
    '<svg viewBox="0 0 24 24" fill="currentColor" aria-hidden="true"><path d="M21 12.79A9 9 0 1 1 11.21 3a7 7 0 0 0 9.79 9.79Z"/></svg>',
  copy:
    '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><rect x="9" y="9" width="13" height="13" rx="2"/><path d="M5 15H4a2 2 0 0 1-2-2V4a2 2 0 0 1 2-2h9a2 2 0 0 1 2 2v1"/></svg>',
  check:
    '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.4" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><polyline points="20 6 9 17 4 12"/></svg>',
  planeSmall:
    '<svg viewBox="0 0 24 24" fill="currentColor" aria-hidden="true"><path d="M21 16v-2l-8-5V3.5a1.5 1.5 0 0 0-3 0V9l-8 5v2l8-2.5V19l-2 1.5V22l3.5-1 3.5 1v-1.5L13 19v-5.5l8 2.5z" transform="rotate(90 12 12)"/></svg>',
  chevron:
    '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.1" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><polyline points="6 9 12 15 18 9"/></svg>',
};

function getWalletDocMeta(docType) {
  if (docType === 'Vé máy bay') {
    return {
      iconSvg: WALLET_ICON_SVGS.flight,
      label: 'Vé máy bay',
      codeLabel: 'Mã đặt chỗ',
      typeKey: 'flight',
    };
  }
  if (docType === 'Khách sạn') {
    return {
      iconSvg: WALLET_ICON_SVGS.hotel,
      label: 'Khách sạn',
      codeLabel: 'Mã đặt phòng',
      typeKey: 'hotel',
    };
  }
  if (docType === 'Bảo hiểm') {
    return {
      iconSvg: WALLET_ICON_SVGS.insurance,
      label: 'Bảo hiểm',
      codeLabel: 'Số hợp đồng',
      typeKey: 'insurance',
    };
  }
  return {
    iconSvg: WALLET_ICON_SVGS.other,
    label: docType || 'Giấy tờ',
    codeLabel: 'Mã đặt chỗ',
    typeKey: 'other',
  };
}

function escapeRegExpText(str) {
  return String(str || '').replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

function deduplicateWalletTitleAndProvider(rawTitle, rawProvider) {
  const title = String(rawTitle || '').trim();
  const provider = String(rawProvider || '').trim();
  if (!provider) {
    return { cleanTitle: title, headerProvider: '' };
  }
  if (!title) {
    return { cleanTitle: provider, headerProvider: '' };
  }

  const lowerTitle = title.toLowerCase();
  const lowerProvider = provider.toLowerCase();
  if (lowerTitle === lowerProvider) {
    return { cleanTitle: title, headerProvider: '' };
  }

  const prefixRe = new RegExp(`^${escapeRegExpText(provider)}\\s*[·\\-–—:|/]\\s*`, 'i');
  if (prefixRe.test(title)) {
    const stripped = title.replace(prefixRe, '').trim();
    return { cleanTitle: stripped || title, headerProvider: provider };
  }

  if (lowerTitle.includes(lowerProvider)) {
    return { cleanTitle: title, headerProvider: '' };
  }

  return { cleanTitle: title, headerProvider: provider };
}

function extractTerminalLabel(segment) {
  const text = String(segment || '').trim();
  if (!text) return '';

  const explicit = text.match(/\b(?:Terminal|Term\.?|Nhà ga|Ga)\s*([A-Za-z0-9]{1,3})\b/i);
  if (explicit) {
    return `Terminal ${explicit[1].toUpperCase()}`;
  }
  const domesticIntl = text.match(/\b(Ga quốc tế|Ga nội địa)\b/i);
  if (domesticIntl) {
    return domesticIntl[1];
  }
  const shortT = text.match(/\bT([1-9][A-Za-z]?)\b/);
  if (shortT) {
    return `Terminal ${shortT[1].toUpperCase()}`;
  }
  return '';
}

function extractShortAirportCity(segment, iataCode) {
  const text = String(segment || '').trim();
  if (!text) return '';
  let cleaned = text
    .replace(/\([^)]*\)/g, '')
    .replace(/\b(?:Terminal|Term\.?|Nhà ga|Ga)\s*[A-Za-z0-9]{1,3}\b/gi, '')
    .replace(/\bT[1-9][A-Za-z]?\b/g, '')
    .replace(iataCode ? new RegExp(`\\b${escapeRegExpText(iataCode)}\\b`, 'g') : /$^/, '')
    .replace(/^[\s·,\-–—]+|[\s·,\-–—]+$/g, '')
    .trim();
  if (cleaned.length > 26) {
    cleaned = `${cleaned.slice(0, 24).trim()}…`;
  }
  return cleaned;
}

function extractFlightDurationAndType(rawText) {
  const source = String(rawText || '').trim();
  if (!source) {
    return { duration: '', flightType: '', remainder: '' };
  }

  let working = source;
  let duration = '';
  let flightType = '';

  const hmMatch = working.match(
    /(\d{1,2})\s*(?:giờ|g|h)\s*(?:(\d{1,2})\s*(?:phút|p|m))?\b/i
  );
  if (hmMatch) {
    const hrs = Number(hmMatch[1]);
    const mins = hmMatch[2] !== undefined ? Number(hmMatch[2]) : null;
    duration = mins !== null && mins > 0 ? `${hrs}h ${mins}m` : `${hrs}h`;
    working = working.replace(hmMatch[0], ' ');
  } else {
    const mOnlyMatch = working.match(/(\d{1,3})\s*(?:phút|p|m)\b/i);
    if (mOnlyMatch) {
      duration = `${Number(mOnlyMatch[1])}m`;
      working = working.replace(mOnlyMatch[0], ' ');
    }
  }

  const directMatch = working.match(
    /\b(?:chuyến\s+bay\s+thẳng|bay\s+thẳng|thẳng|direct(?:\s+flight)?|non[\s-]?stop)\b/i
  );
  if (directMatch) {
    flightType = 'Bay thẳng';
    working = working.replace(directMatch[0], ' ');
  } else {
    const stopsMatch = working.match(
      /(\d+)\s*(?:điểm\s+dừng|chặng\s+dừng|trạm\s+dừng|lần\s+(?:trung\s+chuyển|quá\s+cảnh)|stops?)\b/i
    );
    const transitMatch = working.match(
      /\b(?:chuyến\s+bay\s+trung\s+chuyển|bay\s+trung\s+chuyển|trung\s+chuyển|quá\s+cảnh|transit|layover|connecting)\b/i
    );
    if (stopsMatch) {
      flightType = `${stopsMatch[1]} điểm dừng`;
      working = working.replace(stopsMatch[0], ' ');
      if (transitMatch) {
        working = working.replace(transitMatch[0], ' ');
      }
    } else if (transitMatch) {
      flightType = /quá\s+cảnh|layover/i.test(transitMatch[0]) ? 'Quá cảnh' : 'Trung chuyển';
      working = working.replace(transitMatch[0], ' ');
    }
  }

  const remainder = working
    .replace(
      /\b(?:tổng\s+thời\s+gian\s+bay|thời\s+gian\s+bay|hình\s+thức\s+bay|loại\s+chuyến\s+bay|loại\s+bay|flight\s+duration|duration)\s*[:\-]?\s*/gi,
      ''
    )
    .replace(/[()[\]{}.,;·|/\-–—+]+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();

  return { duration, flightType, remainder };
}

function formatKgValue(num) {
  const rounded = Math.round(Number(num) * 100) / 100;
  return Number.isInteger(rounded) ? String(rounded) : String(rounded);
}

function splitTopLevelByDelimiters(text, delimiters = [',', ';']) {
  const str = String(text || '');
  const delimSet = new Set(delimiters);
  const parts = [];
  let current = '';
  let depth = 0;

  for (let i = 0; i < str.length; i += 1) {
    const ch = str[i];
    if (ch === '(' || ch === '[' || ch === '{') {
      depth += 1;
      current += ch;
    } else if (ch === ')' || ch === ']' || ch === '}') {
      depth = Math.max(0, depth - 1);
      current += ch;
    } else if (depth === 0 && delimSet.has(ch)) {
      if (current.trim()) parts.push(current.trim());
      current = '';
    } else {
      current += ch;
    }
  }
  if (current.trim()) parts.push(current.trim());
  return parts;
}

const BAGGAGE_SIGNAL_REGEX =
  /(?:xách tay|ký gửi|kí gửi|carry[\s-]?on|checked|baggage|luggage|\d+(?:[.,]\d+)?\s*kg|\d+\s*(?:kiện|túi|pcs?))/i;

const BAGGAGE_PER_PAX_HINT_REGEX =
  /(?:mỗi\s*(?:khách|người)|từng\s*(?:khách|người)|\/\s*(?:khách|người|pax|person)|per\s*(?:passenger|pax|person)|\beach\b)/i;

const BAGGAGE_GROUP_TOTAL_HINT_REGEX =
  /(?:cả\s*đoàn|toàn\s*đoàn|của\s*đoàn|tổng\s*(?:đoàn|cộng|hành\s*lý)?|chung|cho\s+\d+\s*(?:khách|người)|\btotal\b|\bgroup\b)/i;

function parseWalletBaggageEntry(rawEntry, seenCarryOn = false) {
  const entry = String(rawEntry || '').trim();
  if (!entry) return null;

  const isCarry = /(?:xách tay|carry[\s-]?on|cabin)/i.test(entry);
  const isChecked =
    !isCarry && /(?:ký gửi|kí gửi|checked|hành lý|baggage|luggage)/i.test(entry);

  const perEntryPerPax = BAGGAGE_PER_PAX_HINT_REGEX.test(entry);
  const perEntryGroup = !perEntryPerPax && BAGGAGE_GROUP_TOTAL_HINT_REGEX.test(entry);
  const isZero =
    /(?:không\s*(?:gồm|bao gồm|có)?\s*(?:hành lý\s*)?(?:ký gửi|kí gửi|xách tay|checked)?|no\s*(?:checked|baggage)|\b0\s*kg\b|\b0\s*(?:kiện|pcs?)\b)/i.test(
      entry
    );

  const weightMatch = entry.match(
    /(?:(\d+)\s*(?:[×x]|kiện|túi|pcs?)\s*)?(\d+(?:[.,]\d+)?)\s*kg/i
  );
  const pieceMatch = !weightMatch ? entry.match(/(\d+)\s*(?:kiện|túi|pcs?)/i) : null;

  const weightKg = weightMatch ? Number(String(weightMatch[2]).replace(',', '.')) : null;
  const hasExplicitQty = Boolean((weightMatch && weightMatch[1]) || pieceMatch);
  const qty = weightMatch
    ? weightMatch[1]
      ? Number(weightMatch[1])
      : 1
    : pieceMatch
      ? Number(pieceMatch[1])
      : null;

  const zeroOrEmptyWeight = isZero || (weightKg !== null && weightKg <= 0) || (qty !== null && qty <= 0);

  const formatDetailVal = () => {
    if (zeroOrEmptyWeight) return 'Không gồm';
    if (weightKg !== null) {
      const q = hasExplicitQty && qty ? `${qty} × ` : '';
      return `${q}${formatKgValue(weightKg)} kg`;
    }
    if (qty !== null) {
      return `${qty} kiện`;
    }
    return 'Bao gồm';
  };

  const formatSummaryVal = () => {
    if (zeroOrEmptyWeight) return '';
    if (weightKg !== null) {
      const q = qty && qty > 1 ? `${qty}×` : '';
      return `${q}${formatKgValue(weightKg)}kg`;
    }
    if (qty !== null) {
      return `${qty} kiện`;
    }
    return '';
  };

  if (isCarry) {
    const shortVal = formatSummaryVal();
    return {
      type: 'carry',
      label: 'Hành lý xách tay',
      qty,
      hasExplicitQty,
      weightKg,
      isZero: zeroOrEmptyWeight,
      perEntryPerPax,
      perEntryGroup,
      value: formatDetailVal(),
      subValue: '',
      summary: zeroOrEmptyWeight ? '' : shortVal ? `Xách tay ${shortVal}` : 'Xách tay',
    };
  }

  if (isChecked || (seenCarryOn && (weightMatch || pieceMatch || zeroOrEmptyWeight))) {
    const shortVal = formatSummaryVal();
    return {
      type: 'checked',
      label: 'Hành lý ký gửi',
      qty,
      hasExplicitQty,
      weightKg,
      isZero: zeroOrEmptyWeight,
      perEntryPerPax,
      perEntryGroup,
      value: formatDetailVal(),
      subValue: '',
      summary: zeroOrEmptyWeight ? '' : shortVal ? `Ký gửi ${shortVal}` : 'Ký gửi',
    };
  }

  return {
    type: 'other',
    label: entry,
    qty,
    hasExplicitQty,
    weightKg,
    isZero: zeroOrEmptyWeight,
    perEntryPerPax,
    perEntryGroup,
    value: '',
    subValue: '',
    summary: entry,
  };
}

function parseWalletBaggageClause(rawClause) {
  const parts = String(rawClause || '')
    .split(/\s*(?:[,;+&|•·]|\bvà\b)\s*/i)
    .map((s) => s.trim())
    .filter(Boolean);

  const items = [];
  let seenCarryOn = false;
  parts.forEach((part) => {
    const parsed = parseWalletBaggageEntry(part, seenCarryOn);
    if (parsed) {
      if (parsed.type === 'carry') seenCarryOn = true;
      items.push(parsed);
    }
  });
  return items;
}

function aggregateWalletBaggageEntries(entries) {
  const buckets = {
    carry: [],
    checked: [],
    other: [],
  };

  (entries || []).forEach((item) => {
    if (!item || item.isZero) return;
    if (item.type === 'carry') buckets.carry.push(item);
    else if (item.type === 'checked') buckets.checked.push(item);
    else buckets.other.push(item);
  });

  const buildStandardAggregate = (type, list) => {
    if (!list.length) return null;
    const isCarry = type === 'carry';
    const label = isCarry ? 'Hành lý xách tay' : 'Hành lý ký gửi';
    const shortPrefix = isCarry ? 'Xách tay' : 'Ký gửi';

    const withWeight = list.filter((e) => typeof e.weightKg === 'number' && e.weightKg > 0);
    const withPiecesOnly = list.filter((e) => !e.weightKg && typeof e.qty === 'number' && e.qty > 0);

    if (withWeight.length === list.length) {
      let totalPieces = 0;
      let totalKg = 0;
      const unitMap = new Map();
      const perPersonNotes = new Set();

      withWeight.forEach((e) => {
        const q = e.qty && e.qty > 0 ? e.qty : 1;
        totalPieces += q;
        totalKg += q * e.weightKg;
        const k = formatKgValue(e.weightKg);
        unitMap.set(k, (unitMap.get(k) || 0) + q);
        if (e.perPersonNote) perPersonNotes.add(e.perPersonNote);
      });

      const totalKgText = formatKgValue(totalKg);
      if (unitMap.size === 1) {
        const [unitKgText] = Array.from(unitMap.keys());
        if (totalPieces > 1) {
          const subValue =
            perPersonNotes.size === 1 ? Array.from(perPersonNotes)[0] : '';
          return {
            type,
            label,
            value: `${totalPieces} × ${unitKgText} kg (${totalKgText} kg)`,
            subValue,
            summary: `${shortPrefix} ${totalKgText}kg`,
          };
        }
        const singleHasQty = withWeight[0].hasExplicitQty;
        return {
          type,
          label,
          value: `${singleHasQty ? '1 × ' : ''}${unitKgText} kg`,
          subValue: perPersonNotes.size === 1 ? Array.from(perPersonNotes)[0] : '',
          summary: `${shortPrefix} ${unitKgText}kg`,
        };
      }

      // Mixed weights across passengers (e.g. 20 kg + 23 kg)
      const breakdownParts = Array.from(unitMap.entries()).map(([kgStr, count]) =>
        count > 1 ? `${count} × ${kgStr} kg` : `${kgStr} kg`
      );
      return {
        type,
        label,
        value: `${totalKgText} kg (${totalPieces} kiện)`,
        subValue: breakdownParts.join(' + '),
        summary: `${shortPrefix} ${totalKgText}kg`,
      };
    }

    if (withPiecesOnly.length === list.length) {
      const totalPieces = withPiecesOnly.reduce((sum, e) => sum + (e.qty || 1), 0);
      const perPersonNotes = new Set(list.map((e) => e.perPersonNote).filter(Boolean));
      return {
        type,
        label,
        value: `${totalPieces} kiện`,
        subValue: perPersonNotes.size === 1 ? Array.from(perPersonNotes)[0] : '',
        summary: `${shortPrefix} ${totalPieces} kiện`,
      };
    }

    // Qualitative baggage (e.g., "xách tay + ký gửi" without weights)
    const count = list.reduce((sum, e) => sum + (e.qty && e.qty > 0 ? e.qty : 1), 0);
    if (count > 1) {
      return {
        type,
        label,
        value: `Bao gồm (${count} khách)`,
        subValue: '',
        summary: `${shortPrefix} (${count} khách)`,
      };
    }
    return {
      type,
      label,
      value: 'Bao gồm',
      subValue: '',
      summary: shortPrefix,
    };
  };

  const result = [];
  const carryAgg = buildStandardAggregate('carry', buckets.carry);
  const checkedAgg = buildStandardAggregate('checked', buckets.checked);
  if (carryAgg) result.push(carryAgg);
  if (checkedAgg) result.push(checkedAgg);

  buckets.other.forEach((o) => {
    result.push({
      type: 'other',
      label: o.label,
      value: o.value || '',
      subValue: o.subValue || '',
      summary: o.summary || o.label,
    });
  });

  return result;
}

function tryParsePerPassengerBaggageSegments(rawClause) {
  // Detects patterns like:
  // "Minh (7kg xách tay + 20kg ký gửi); Nhu (7kg xách tay + 23kg ký gửi)"
  // "Minh: 7kg xách tay + 20kg ký gửi; Nhu: 7kg xách tay"
  // "Minh - 7kg xách tay, 20kg ký gửi; Nhu - 7kg xách tay"
  const rawSegments = splitTopLevelByDelimiters(rawClause, [';', '|']);
  const candidateSegments =
    rawSegments.length >= 2
      ? rawSegments
      : splitTopLevelByDelimiters(rawClause, [',']);

  if (candidateSegments.length < 2) {
    return null;
  }

  const parsedRecords = [];
  for (const seg of candidateSegments) {
    let name = '';
    let bagPart = '';

    const parenMatch = seg.match(/^([^():\-–—]{2,48}?)\s*\(([^)]+)\)\s*$/);
    if (parenMatch && BAGGAGE_SIGNAL_REGEX.test(parenMatch[2])) {
      name = parenMatch[1].trim();
      bagPart = parenMatch[2].trim();
    } else {
      const colonMatch = seg.match(/^([^:]{2,48}?)\s*[:–—-]\s*(.+)$/);
      if (
        colonMatch &&
        BAGGAGE_SIGNAL_REGEX.test(colonMatch[2]) &&
        !/^(?:hành lý|baggage|xách tay|ký gửi|kí gửi|carry[\s-]?on|checked|\d)/i.test(
          colonMatch[1].trim()
        )
      ) {
        name = colonMatch[1].trim();
        bagPart = colonMatch[2].trim();
      }
    }

    if (!name || !bagPart) {
      return null;
    }

    const items = parseWalletBaggageClause(bagPart);
    if (items.length === 0) {
      return null;
    }
    parsedRecords.push({ name, items });
  }

  return parsedRecords.length >= 2 ? parsedRecords : null;
}

function attachBaggageToPassenger(passengers, paxName, bagItems) {
  const cleanName = String(paxName || '').trim();
  if (!cleanName || !Array.isArray(bagItems) || bagItems.length === 0) return;

  const norm = (s) =>
    String(s || '')
      .toLowerCase()
      .normalize('NFD')
      .replace(/[\u0300-\u036f]/g, '')
      .replace(/^(?:ông|bà|anh|chị|em|bé|mr\.?|mrs\.?|ms\.?|miss)\s+/i, '')
      .replace(/\s+/g, ' ')
      .trim();

  const targetNorm = norm(cleanName);
  const existing = passengers.find((p) => {
    const pNorm = norm(p.name);
    return pNorm === targetNorm || pNorm.includes(targetNorm) || targetNorm.includes(pNorm);
  });

  if (existing) {
    existing.baggageItems = [...(existing.baggageItems || []), ...bagItems];
  } else {
    passengers.push({
      name: cleanName,
      role: '',
      baggageItems: [...bagItems],
    });
  }
}

function formatShortPassengerName(rawName) {
  let clean = String(rawName || '')
    .replace(/\s+/g, ' ')
    .trim();
  if (!clean) return '';

  // Strip common honorifics / salutations at start or end
  clean = clean
    .replace(/^(?:ông|bà|anh|chị|em|bé|cô|chú|bác|mr\.?|mrs\.?|ms\.?|miss|mstr\.?|master|dr\.?)\s+/i, '')
    .replace(/\s+(?:mr\.?|mrs\.?|ms\.?|miss|mstr\.?|master|adt|chd|inf)$/i, '')
    .trim();

  if (!clean) return '';

  const normalizeCase = (word) => {
    if (!word) return '';
    // Only title-case when the entire source name is ALL CAPS or all lowercase
    if (clean === clean.toUpperCase() || clean === clean.toLowerCase()) {
      return word.charAt(0).toUpperCase() + word.slice(1).toLowerCase();
    }
    return word;
  };

  // Support standard airline PNR slash format: "SURNAME/GIVEN NAME" (e.g. "HO/NGOC KHANG MINH")
  if (clean.includes('/')) {
    const [rawSurname, ...rest] = clean.split('/');
    const surnameTokens = rawSurname.trim().split(/\s+/).filter(Boolean);
    const givenTokens = rest.join(' ').trim().split(/\s+/).filter(Boolean);
    const surname = surnameTokens[0] || '';
    const givenName = givenTokens.length > 0 ? givenTokens[givenTokens.length - 1] : '';
    if (surname && givenName) {
      return `${normalizeCase(surname)} ${normalizeCase(givenName)}`;
    }
    clean = [...surnameTokens, ...givenTokens].join(' ');
  }

  const tokens = clean.split(/\s+/).filter(Boolean);
  if (tokens.length === 0) return '';
  if (tokens.length === 1) return normalizeCase(tokens[0]);
  return `${normalizeCase(tokens[0])} ${normalizeCase(tokens[tokens.length - 1])}`;
}

function buildPassengerShortNamesList(passengers) {
  if (!Array.isArray(passengers) || passengers.length === 0) return [];
  const shortNames = passengers
    .map((p) => formatShortPassengerName(p?.name))
    .filter(Boolean);
  if (shortNames.length === 0) return [];
  if (shortNames.length <= 4) {
    return shortNames;
  }
  return [...shortNames.slice(0, 3), `+${shortNames.length - 3}`];
}

function parseWalletNotesData(rawNotes, isFlight, fallbackGroupSize = 1, isHotel = false) {
  const notes = String(rawNotes || '').trim();
  if (!notes) {
    return {
      passengers: [],
      passengerCount: 0,
      passengerCountLabel: '',
      passengerShortNames: [],
      passengerShortNamesLabel: '',
      hasPassengerList: false,
      baggageHeading: 'Hành lý',
      baggageItems: [],
      baggageLabel: '',
      hotelMeta: null,
      flightDuration: '',
      flightType: '',
      otherItems: [],
      inlineNote: '',
      hasHiddenNotes: false,
    };
  }

  let remaining = notes;
  const passengers = [];
  const paxRegex =
    /(?:Hành khách|Khách lưu trú|Khách đặt phòng|Người đặt|Khách|Passengers?|Guests?)\s*:\s*([^\n]+?)(?:\.(?=\s|$)|\n|$)/i;
  const paxMatch = remaining.match(paxRegex);
  if (paxMatch) {
    const rawList = splitTopLevelByDelimiters(paxMatch[1], [',', ';']);
    rawList.forEach((entry) => {
      const roleMatch = entry.match(/^(.*?)\s*\(([^)]+)\)\s*$/);
      if (roleMatch && roleMatch[1].trim()) {
        const paxName = roleMatch[1].trim();
        const parenContent = roleMatch[2].trim();
        if (BAGGAGE_SIGNAL_REGEX.test(parenContent)) {
          // e.g. "Minh (Người lớn - 7kg xách tay + 20kg ký gửi)" or "Minh (7kg xách tay + 20kg ký gửi)"
          const roleSplit = parenContent.match(
            /^(Người lớn|Trẻ em|Em bé|Adult|Child|Infant)\s*[:\-–—,·]\s*(.+)$/i
          );
          const paxRole = roleSplit ? roleSplit[1].trim() : '';
          const bagText = roleSplit ? roleSplit[2].trim() : parenContent;
          passengers.push({
            name: paxName,
            role: paxRole,
            baggageItems: parseWalletBaggageClause(bagText),
          });
        } else {
          passengers.push({
            name: paxName,
            role: parenContent,
            baggageItems: [],
          });
        }
      } else {
        passengers.push({
          name: entry,
          role: '',
          baggageItems: [],
        });
      }
    });
    remaining = remaining.replace(paxMatch[0], '\n');
  }

  // Also detect explicit passenger count when individual names aren't listed (e.g. "2 hành khách", "2 người lớn, 1 trẻ em")
  let explicitPaxCount = 0;
  if (passengers.length === 0) {
    const adultChildMatches = remaining.match(
      /(\d+)\s*(?:người lớn|trẻ em|em bé|adults?|children|infants?)/gi
    );
    if (adultChildMatches && adultChildMatches.length > 0) {
      explicitPaxCount = adultChildMatches.reduce((sum, token) => {
        const m = token.match(/^(\d+)/);
        return sum + (m ? Number(m[1]) : 0);
      }, 0);
    } else {
      const genericCountMatch = remaining.match(
        /(?:^|[\n.;|]\s*)((?:đoàn\s*)?(\d+)\s*(?:hành khách|khách|người|pax|passengers?))(?=\.(?:\s|$)|[;|\n]|$)/i
      );
      if (genericCountMatch) {
        explicitPaxCount = Number(genericCountMatch[2]) || 0;
        remaining = remaining.replace(genericCountMatch[1], '');
      } else {
        const inlineCountMatch = remaining.match(
          /(?:đoàn\s*)?(\d+)\s*(?:hành khách|khách|người|pax|passengers?)/i
        );
        if (inlineCountMatch) {
          explicitPaxCount = Number(inlineCountMatch[1]) || 0;
        }
      }
    }
  }

  // Pass 1: Extract repeated per-passenger named baggage clauses (e.g. "Hành lý Ông Minh: 7kg xách tay + 20kg ký gửi. Hành lý Bà Nhu: ...")
  const namedBagRegex =
    /(?:^|[\n.;|]\s*)Hành lý\s+(?:của\s+)?([^\n:;|]{2,48}?)\s*:\s*((?:[^\n.;|]|\.(?=\d))+)(?=\.(?:\s|$)|[;|\n]|$)/gi;
  const genericScopeWords =
    /^(?:mỗi\s*(?:khách|người)|từng\s*(?:khách|người)|cả\s*đoàn|toàn\s*đoàn|tổng(?:\s*đoàn|\s*cộng)?|đoàn|chung|xách\s*tay|ký\s*gửi|kí\s*gửi|cho\s+\d+\s*khách)$/i;

  const namedMatches = [];
  let nm;
  while ((nm = namedBagRegex.exec(remaining)) !== null) {
    const labelPart = nm[1].trim();
    const valPart = nm[2].trim();
    if (!genericScopeWords.test(labelPart) && BAGGAGE_SIGNAL_REGEX.test(valPart)) {
      const items = parseWalletBaggageClause(valPart);
      if (items.length > 0) {
        namedMatches.push({ full: nm[0], name: labelPart, items });
      }
    }
  }
  namedMatches.forEach((m) => {
    attachBaggageToPassenger(passengers, m.name, m.items);
    remaining = remaining.replace(m.full, '\n');
  });

  // Pass 2: Extract general "Hành lý ...:" / "Baggage ...:" clauses (including semicolon-separated per-passenger lists)
  let rawUniformBaggageItems = [];
  let isExplicitPerPassenger = false;
  let isExplicitGroupTotal = false;

  const bagExplicitRegex =
    /(Hành lý(?:\s+(?:mỗi\s*(?:khách|người)|cả\s*đoàn|toàn\s*đoàn|của\s*đoàn|tổng(?:\s*đoàn|\s*cộng)?|đoàn|chung|cho\s+\d+\s*(?:khách|người)))?|Baggage(?:\s+allowance)?)\s*[:\-]\s*([^\n]+?)(?:\.(?=\s|$)|\n|$)/i;
  const bagExplicitMatch = remaining.match(bagExplicitRegex);
  if (bagExplicitMatch) {
    const headingText = bagExplicitMatch[1];
    let clauseText = bagExplicitMatch[2].trim();

    // If semicolon/pipe separates baggage from trailing non-baggage notes, keep only baggage segments
    const semiParts = splitTopLevelByDelimiters(clauseText, [';', '|']);
    const keptParts = [];
    const leftoverParts = [];
    let stoppedBaggage = false;
    semiParts.forEach((part) => {
      if (!stoppedBaggage && BAGGAGE_SIGNAL_REGEX.test(part)) {
        keptParts.push(part);
      } else {
        stoppedBaggage = true;
        leftoverParts.push(part);
      }
    });
    if (keptParts.length > 0) {
      clauseText = keptParts.join('; ');
    }

    const perPaxParsed = tryParsePerPassengerBaggageSegments(clauseText);
    if (perPaxParsed) {
      perPaxParsed.forEach((rec) => {
        attachBaggageToPassenger(passengers, rec.name, rec.items);
      });
    } else {
      if (BAGGAGE_PER_PAX_HINT_REGEX.test(headingText) || BAGGAGE_PER_PAX_HINT_REGEX.test(clauseText)) {
        isExplicitPerPassenger = true;
      }
      if (BAGGAGE_GROUP_TOTAL_HINT_REGEX.test(headingText) || BAGGAGE_GROUP_TOTAL_HINT_REGEX.test(clauseText)) {
        isExplicitGroupTotal = true;
      }
      rawUniformBaggageItems = parseWalletBaggageClause(clauseText);
    }

    remaining = remaining.replace(
      bagExplicitMatch[0],
      leftoverParts.length > 0 ? `\n${leftoverParts.join('; ')}\n` : '\n'
    );
  } else if (!passengers.some((p) => p.baggageItems && p.baggageItems.length > 0)) {
    const bagImplicitRegex =
      /(Hành lý(?:\s+(?:mỗi\s*(?:khách|người)|cả\s*đoàn|toàn\s*đoàn|tổng))?\s+(?:xách tay|ký gửi|kí gửi|\d+)(?:[^\n.;|]|\.(?=\d))*)(?:\.(?=\s|$)|[;|\n]|$)/i;
    const bagImplicitMatch = remaining.match(bagImplicitRegex);
    if (bagImplicitMatch) {
      if (BAGGAGE_PER_PAX_HINT_REGEX.test(bagImplicitMatch[1])) {
        isExplicitPerPassenger = true;
      }
      if (BAGGAGE_GROUP_TOTAL_HINT_REGEX.test(bagImplicitMatch[1])) {
        isExplicitGroupTotal = true;
      }
      rawUniformBaggageItems = parseWalletBaggageClause(
        bagImplicitMatch[1].replace(
          /^Hành lý(?:\s+(?:mỗi\s*(?:khách|người)|cả\s*đoàn|toàn\s*đoàn|tổng))?\s+/i,
          ''
        )
      );
      remaining = remaining.replace(bagImplicitMatch[0], '\n');
    } else if (isFlight) {
      const bagStandaloneRegex =
        /((?:(?:xách tay|ký gửi|kí gửi|carry[\s-]?on|checked)(?:[^\n.;|]|\.(?=\d))*|\d+(?:[.,]\d+)?\s*kg\s*(?:xách tay|ký gửi|kí gửi)(?:[^\n.;|]|\.(?=\d))*))(?:\.(?=\s|$)|[;|\n]|$)/i;
      const bagStandaloneMatch = remaining.match(bagStandaloneRegex);
      if (bagStandaloneMatch) {
        if (BAGGAGE_PER_PAX_HINT_REGEX.test(bagStandaloneMatch[1])) {
          isExplicitPerPassenger = true;
        }
        if (BAGGAGE_GROUP_TOTAL_HINT_REGEX.test(bagStandaloneMatch[1])) {
          isExplicitGroupTotal = true;
        }
        rawUniformBaggageItems = parseWalletBaggageClause(bagStandaloneMatch[1]);
        remaining = remaining.replace(bagStandaloneMatch[0], '\n');
      }
    }
  }

  const hasPassengerList = passengers.length > 0;
  const passengerCount = hasPassengerList ? passengers.length : explicitPaxCount;
  const passengerCountLabel =
    passengerCount >= 1 && passengerCount <= 50
      ? `${passengerCount} ${isHotel ? 'khách' : 'hành khách'}`
      : '';

  // Compute group baggage items (flights only or when explicitly present)
  const passengersWithOwnBaggage = passengers.filter(
    (p) => Array.isArray(p.baggageItems) && p.baggageItems.length > 0
  );

  let baggageHeading = 'Hành lý';
  let baggageItems = [];

  if (!isHotel) {
    if (passengersWithOwnBaggage.length > 0) {
      const allEntries = [];
      passengers.forEach((pax) => {
        if (pax.baggageItems && pax.baggageItems.length > 0) {
          const paxAgg = aggregateWalletBaggageEntries(pax.baggageItems);
          pax.baggageSummary = paxAgg.map((b) => b.summary).filter(Boolean).join(' · ');
          pax.baggageItems.forEach((entry) => allEntries.push(entry));
        } else {
          pax.baggageSummary = '';
        }
      });
      baggageItems = aggregateWalletBaggageEntries(allEntries);
      baggageHeading =
        passengerCount > 1 ? `Hành lý cả đoàn (${passengerCount} khách)` : 'Hành lý';
    } else if (rawUniformBaggageItems.length > 0) {
      const safeFallbackGroup =
        Number.isFinite(Number(fallbackGroupSize)) && Number(fallbackGroupSize) > 1
          ? Math.round(Number(fallbackGroupSize))
          : 1;
      const effectiveGroupSize =
        passengerCount > 0
          ? passengerCount
          : isExplicitPerPassenger
            ? safeFallbackGroup
            : 1;

      if (effectiveGroupSize > 1 && !isExplicitGroupTotal) {
        const scaledEntries = rawUniformBaggageItems.map((entry) => {
          if (entry.isZero || entry.perEntryGroup) {
            return entry;
          }
          const shouldScale =
            isExplicitPerPassenger ||
            entry.perEntryPerPax ||
            entry.qty === null ||
            entry.qty <= 1;

          if (!shouldScale) {
            return entry;
          }

          const perPaxQty = entry.qty && entry.qty > 0 ? entry.qty : 1;
          const perPersonNote =
            entry.weightKg !== null
              ? `${entry.hasExplicitQty ? `${perPaxQty} × ` : ''}${formatKgValue(entry.weightKg)} kg / khách`
              : entry.qty !== null
                ? `${perPaxQty} kiện / khách`
                : '';

          return {
            ...entry,
            qty: perPaxQty * effectiveGroupSize,
            hasExplicitQty: true,
            perPersonNote,
          };
        });

        baggageItems = aggregateWalletBaggageEntries(scaledEntries);
        baggageHeading = `Hành lý cả đoàn (${effectiveGroupSize} khách)`;
      } else {
        baggageItems = aggregateWalletBaggageEntries(rawUniformBaggageItems);
        baggageHeading = isExplicitGroupTotal
          ? effectiveGroupSize > 1
            ? `Hành lý cả đoàn (${effectiveGroupSize} khách)`
            : 'Hành lý cả đoàn'
          : 'Hành lý';
      }
    }
  }

  const baggageLabel = baggageItems
    .map((b) => b.summary)
    .filter(Boolean)
    .join(' · ');

  let flightDuration = '';
  let flightType = '';
  const hotelMeta = isHotel
    ? {
        roomLabel: '',
        roomCountLabel: '',
        mealLabel: '',
        mealShort: '',
        cancellationLabel: '',
        cancellationShort: '',
        paymentLabel: '',
        paymentShort: '',
        pinCode: '',
        phone: '',
        checkInTime: '',
        checkOutTime: '',
        nightsLabel: '',
        detailItems: [],
      }
    : null;
  const otherItems = [];

  const cleanedRemaining = remaining
    .split(/\n+/)
    .flatMap((line) => line.split(/\s*;\s*|\.\s+(?=[A-ZÀ-Ỹ0-9])/))
    .map((s) => s.replace(/^[\s.,;·\-–—]+|[\s.,;·\-–—]+$/g, '').trim())
    .filter(Boolean);

  const normalizeHotelTimeToken = (raw) => {
    const t = String(raw || '').trim();
    const ampm = t.match(/(\d{1,2})(?::(\d{2}))?\s*(AM|PM)/i);
    if (ampm) {
      let h = Number(ampm[1]);
      const m = ampm[2] || '00';
      const mer = ampm[3].toUpperCase();
      if (mer === 'PM' && h < 12) h += 12;
      if (mer === 'AM' && h === 12) h = 0;
      return `${String(h).padStart(2, '0')}:${m}`;
    }
    const hm = t.match(/(\d{1,2})\s*(?:[:hH])\s*(\d{2})?/);
    if (hm) {
      return `${String(Number(hm[1])).padStart(2, '0')}:${hm[2] || '00'}`;
    }
    return '';
  };

  cleanedRemaining.forEach((segment) => {
    const kvMatch = segment.match(/^([A-Za-zÀ-ỹ0-9\s/&-]{2,34})\s*:\s*(.+)$/);
    const isClockTimeColon = Boolean(
      kvMatch && /\b\d{1,2}$/.test(kvMatch[1].trim()) && /^\d{2}(?:\b|$)/.test(kvMatch[2].trim())
    );
    if (kvMatch && !isClockTimeColon && !/^\d{1,2}$/.test(kvMatch[1].trim())) {
      const key = kvMatch[1].trim();
      const val = kvMatch[2].trim();
      if (
        isFlight &&
        /^(?:tổng\s+thời\s+gian\s+bay|thời\s+gian\s+bay|hình\s+thức\s+bay|loại\s+chuyến\s+bay|loại\s+bay|duration|flight\s+type)$/i.test(
          key
        )
      ) {
        const extracted = extractFlightDurationAndType(val);
        if (extracted.duration && !flightDuration) flightDuration = extracted.duration;
        if (extracted.flightType && !flightType) flightType = extracted.flightType;
        if (extracted.remainder) {
          otherItems.push({ label: key, value: extracted.remainder });
        }
        return;
      }

      if (isHotel && hotelMeta) {
        if (/^(?:loại\s*phòng|phòng|room(?:\s*type)?|hạng\s*phòng)$/i.test(key)) {
          if (!hotelMeta.roomLabel) hotelMeta.roomLabel = val;
          hotelMeta.detailItems.push({ label: 'Loại phòng', value: val });
          return;
        }
        if (/^(?:bữa\s*(?:ăn|sáng)|ăn\s*sáng|breakfast|meal(?:\s*plan)?)$/i.test(key)) {
          if (!hotelMeta.mealLabel) hotelMeta.mealLabel = val;
          hotelMeta.mealShort = /không\s*(?:gồm|bao\s*gồm)|room\s*only/i.test(val)
            ? 'Không gồm ăn sáng'
            : /sáng|breakfast|buffet/i.test(val)
              ? 'Gồm bữa sáng'
              : val.length <= 22
                ? val
                : '';
          hotelMeta.detailItems.push({ label: 'Bữa ăn', value: val });
          return;
        }
        if (/^(?:chính\s*sách\s*hủy|hủy\s*phòng|hủy|cancellation(?:\s*policy)?)$/i.test(key)) {
          if (!hotelMeta.cancellationLabel) hotelMeta.cancellationLabel = val;
          hotelMeta.cancellationShort = /không\s*hoàn|non[\s-]?refund/i.test(val)
            ? 'Không hoàn hủy'
            : /miễn\s*phí\s*hủy|hủy\s*miễn\s*phí|free\s*cancel/i.test(val)
              ? 'Miễn phí hủy'
              : '';
          hotelMeta.detailItems.push({ label: 'Chính sách hủy', value: val });
          return;
        }
        if (/^(?:thanh\s*toán|tình\s*trạng\s*thanh\s*toán|payment(?:\s*status)?)$/i.test(key)) {
          if (!hotelMeta.paymentLabel) hotelMeta.paymentLabel = val;
          hotelMeta.paymentShort = /đã\s*thanh\s*toán|paid|trả\s*trước/i.test(val)
            ? 'Đã thanh toán'
            : /tại\s*(?:khách\s*sạn|nơi\s*nghỉ|chỗ\s*nghỉ)|pay\s*at/i.test(val)
              ? 'Trả tại nơi nghỉ'
              : '';
          hotelMeta.detailItems.push({ label: 'Thanh toán', value: val });
          return;
        }
        if (/^(?:mã\s*pin|pin(?:\s*code)?)$/i.test(key)) {
          if (!hotelMeta.pinCode) hotelMeta.pinCode = val;
          hotelMeta.detailItems.push({ label: 'Mã PIN', value: val });
          return;
        }
        if (/^(?:sđt|điện\s*thoại|hotline|tel|phone|liên\s*hệ)$/i.test(key)) {
          if (!hotelMeta.phone) hotelMeta.phone = val;
          hotelMeta.detailItems.push({ label: 'Liên hệ', value: val });
          return;
        }
        if (/^(?:nhận\s*phòng|giờ\s*nhận\s*phòng|check[\s-]?in)$/i.test(key)) {
          const t = normalizeHotelTimeToken(val);
          if (t && !hotelMeta.checkInTime) {
            hotelMeta.checkInTime = t;
            return;
          }
        }
        if (/^(?:trả\s*phòng|giờ\s*trả\s*phòng|check[\s-]?out)$/i.test(key)) {
          const t = normalizeHotelTimeToken(val);
          if (t && !hotelMeta.checkOutTime) {
            hotelMeta.checkOutTime = t;
            return;
          }
        }
      }

      otherItems.push({ label: key, value: val });
      return;
    }

    if (isFlight) {
      const extracted = extractFlightDurationAndType(segment);
      if (extracted.duration || extracted.flightType) {
        if (extracted.duration && !flightDuration) flightDuration = extracted.duration;
        if (extracted.flightType && !flightType) flightType = extracted.flightType;
        if (!extracted.remainder) {
          return;
        }
      }
    }

    if (isHotel && hotelMeta) {
      const pinInline = segment.match(/\b(?:mã\s*)?PIN\s*[:#-]?\s*([A-Z0-9]{3,10})\b/i);
      if (pinInline && !hotelMeta.pinCode) {
        hotelMeta.pinCode = pinInline[1];
        hotelMeta.detailItems.push({ label: 'Mã PIN', value: pinInline[1] });
        if (segment.length <= 20) return;
      }

      const nightsInline = segment.match(/^(\d+)\s*(?:đêm|nights?)$/i);
      if (nightsInline && !hotelMeta.nightsLabel) {
        hotelMeta.nightsLabel = `${nightsInline[1]} đêm`;
        return;
      }

      if (/(?:hủy\s*miễn\s*phí|miễn\s*phí\s*hủy|free\s*cancel|không\s*hoàn\s*hủy|non[\s-]?refund)/i.test(segment)) {
        if (!hotelMeta.cancellationLabel) hotelMeta.cancellationLabel = segment;
        hotelMeta.cancellationShort = /không\s*hoàn|non[\s-]?refund/i.test(segment)
          ? 'Không hoàn hủy'
          : 'Miễn phí hủy';
        hotelMeta.detailItems.push({ label: 'Chính sách hủy', value: segment });
        return;
      }

      if (/(?:bao\s*gồm\s*bữa\s*sáng|gồm\s*(?:bữa|ăn)\s*sáng|bữa\s*sáng\s*miễn\s*phí|không\s*(?:gồm|bao\s*gồm)\s*(?:bữa|ăn)\s*sáng|breakfast\s*included|room\s*only)/i.test(segment)) {
        if (!hotelMeta.mealLabel) hotelMeta.mealLabel = segment;
        hotelMeta.mealShort = /không\s*(?:gồm|bao\s*gồm)|room\s*only/i.test(segment)
          ? 'Không gồm ăn sáng'
          : 'Gồm bữa sáng';
        hotelMeta.detailItems.push({ label: 'Bữa ăn', value: segment });
        return;
      }

      if (/(?:đã\s*thanh\s*toán|thanh\s*toán\s*tại|trả\s*tại\s*(?:khách\s*sạn|nơi\s*nghỉ)|pay\s*at\s*property|\bpaid\b)/i.test(segment)) {
        if (!hotelMeta.paymentLabel) hotelMeta.paymentLabel = segment;
        hotelMeta.paymentShort = /đã\s*thanh\s*toán|paid/i.test(segment)
          ? 'Đã thanh toán'
          : 'Trả tại nơi nghỉ';
        hotelMeta.detailItems.push({ label: 'Thanh toán', value: segment });
        return;
      }

      const ciInline = segment.match(/(?:nhận\s*phòng|check[\s-]?in)\s*(?:từ|sau|from)?\s*(\d{1,2}(?::\d{2}|h\d{0,2}|\s*(?:AM|PM)))/i);
      if (ciInline && !hotelMeta.checkInTime) {
        const t = normalizeHotelTimeToken(ciInline[1]);
        if (t) {
          hotelMeta.checkInTime = t;
          return;
        }
      }

      const coInline = segment.match(/(?:trả\s*phòng|check[\s-]?out)\s*(?:trước|before|by)?\s*(\d{1,2}(?::\d{2}|h\d{0,2}|\s*(?:AM|PM)))/i);
      if (coInline && !hotelMeta.checkOutTime) {
        const t = normalizeHotelTimeToken(coInline[1]);
        if (t) {
          hotelMeta.checkOutTime = t;
          return;
        }
      }

      if (
        !hotelMeta.roomLabel &&
        !/(?:nhận\s*phòng|trả\s*phòng|check[\s-]?in|check[\s-]?out)/i.test(segment) &&
        /(?:phòng|room|suite|deluxe|standard|superior|twin|double|king|queen|studio|villa|bungalow)/i.test(
          segment
        )
      ) {
        hotelMeta.roomLabel = segment;
        hotelMeta.detailItems.push({ label: 'Loại phòng', value: segment });
        return;
      }
    }

    otherItems.push({ label: '', value: segment });
  });

  if (isHotel && hotelMeta) {
    const roomQtyMatch = `${hotelMeta.roomLabel} ${notes}`.match(/(\d+)\s*(?:[×x]\s*)?(?:phòng|rooms?)\b/i);
    if (roomQtyMatch) {
      hotelMeta.roomCountLabel = `${roomQtyMatch[1]} phòng`;
    }
  }

  const hasBaggageBreakdown = baggageItems.some((b) => Boolean(b.subValue));
  const hasHotelDetails = Boolean(
    isHotel && hotelMeta && (hotelMeta.detailItems.length > 0 || otherItems.length > 0)
  );
  const hasStructuredOnly =
    (isFlight && (baggageItems.length > 0 || Boolean(flightDuration) || Boolean(flightType))) ||
    (isHotel && Boolean(hotelMeta && (hotelMeta.roomLabel || hotelMeta.mealShort || hotelMeta.cancellationShort || hotelMeta.paymentShort)));
  const hasHiddenNotes = hasPassengerList || hasBaggageBreakdown || hasHotelDetails
    ? true
    : hasStructuredOnly
      ? otherItems.length > 0
      : !(notes.length <= 92 && !notes.includes('\n'));

  const inlineNote =
    !hasPassengerList && !hasStructuredOnly && !hasHotelDetails && notes.length <= 92 && !notes.includes('\n')
      ? notes
      : '';

  const passengerShortNames = buildPassengerShortNamesList(passengers);
  const passengerShortNamesLabel = passengerShortNames.join(', ').replace(/, (\+\d+)$/, ' $1');

  return {
    passengers,
    passengerCount,
    passengerCountLabel,
    passengerShortNames,
    passengerShortNamesLabel,
    hasPassengerList,
    baggageHeading,
    baggageItems,
    baggageLabel,
    hotelMeta,
    flightDuration,
    flightType,
    otherItems,
    inlineNote,
    hasHiddenNotes,
  };
}

function parseFlightWalletInfo(item, cleanTitle, notesData) {
  const title = String(cleanTitle || item.title || '').trim();
  const routeRaw = String(item.locationOrRoute || '').trim();
  const dateRaw = String(item.dateTime || '').trim();

  // Flight number (e.g. VN300, OZ732, JX712), excluding units like KG/LB
  let flightNumber = '';
  const fnMatch = `${title} ${routeRaw}`.match(/\b([A-Z]{2}\s?\d{2,4})\b/);
  if (fnMatch) {
    const candidate = fnMatch[1].replace(/\s+/g, '');
    if (!/^(?:KG|LB|AM|PM)/i.test(candidate)) {
      flightNumber = candidate;
    }
  }

  // Extract IATA origin & destination codes
  let fromCode = '';
  let toCode = '';
  const directPair = `${title} ${routeRaw}`.match(/\b([A-Z]{3})\b\s*(?:→|->|=>|–|—|-)\s*\b([A-Z]{3})\b/);
  if (directPair) {
    fromCode = directPair[1];
    toCode = directPair[2];
  }

  const routeSegments = routeRaw ? routeRaw.split(/\s*(?:→|->|=>)\s*/) : [];
  const leftSeg = routeSegments.length >= 2 ? routeSegments[0].trim() : '';
  const rightSeg = routeSegments.length >= 2 ? routeSegments[routeSegments.length - 1].trim() : '';

  if ((!fromCode || !toCode) && leftSeg && rightSeg) {
    const leftCode = leftSeg.match(/\(([A-Z]{3})\b/) || leftSeg.match(/\b([A-Z]{3})\b/);
    const rightCode = rightSeg.match(/\(([A-Z]{3})\b/) || rightSeg.match(/\b([A-Z]{3})\b/);
    if (leftCode && rightCode) {
      fromCode = leftCode[1];
      toCode = rightCode[1];
    }
  }

  const fromTerminal = extractTerminalLabel(leftSeg);
  const toTerminal = extractTerminalLabel(rightSeg);
  const fromSub = fromTerminal || extractShortAirportCity(leftSeg, fromCode);
  const toSub = toTerminal || extractShortAirportCity(rightSeg, toCode);

  // Extract time range, next-day offset, duration, flight type, and clean date
  let depTime = '';
  let arrTime = '';
  let nextDayBadge = '';
  let duration = '';
  let flightType = '';
  let dateLabel = dateRaw;

  const timeRangeMatch = dateRaw.match(
    /(\d{1,2}:\d{2})\s*(?:[-–—~→]|->)\s*(\d{1,2}:\d{2})(?:\s*\(?(\+\d+)\s*(?:ngày|d)?\)?)?/i
  );
  if (timeRangeMatch) {
    depTime = timeRangeMatch[1].padStart(5, '0');
    arrTime = timeRangeMatch[2].padStart(5, '0');
    if (timeRangeMatch[3]) {
      nextDayBadge = timeRangeMatch[3];
    }
    dateLabel = dateLabel.replace(timeRangeMatch[0], ' ');
  }

  const parenMatch = dateLabel.match(
    /\(([^)]*(?:\d+\s*(?:h|g|giờ|m|p|phút)|bay thẳng|trung chuyển|quá cảnh|điểm dừng|direct|non[\s-]?stop|stop|\+\d)[^)]*)\)/i
  );
  if (parenMatch) {
    const rawMeta = parenMatch[1].trim();
    const plusMatch = rawMeta.match(/(\+\d+)\s*(?:ngày|d)?/i);
    if (plusMatch && !nextDayBadge) {
      nextDayBadge = plusMatch[1];
    }
    const parsedMeta = extractFlightDurationAndType(rawMeta);
    if (parsedMeta.duration) duration = parsedMeta.duration;
    if (parsedMeta.flightType) flightType = parsedMeta.flightType;
    dateLabel = dateLabel.replace(parenMatch[0], ' ');
  }

  if (!duration && notesData?.flightDuration) {
    duration = notesData.flightDuration;
  }
  if (!flightType && notesData?.flightType) {
    flightType = notesData.flightType;
  }

  dateLabel = dateLabel
    .replace(/\s*[·|]\s*[·|]\s*/g, ' · ')
    .replace(/^[\s·,|,\-–—]+|[\s·,|,\-–—]+$/g, '')
    .replace(/\s{2,}/g, ' ')
    .trim();

  const isStructured = Boolean(fromCode && toCode);
  const hasVerboseLocation = Boolean(
    isStructured &&
      routeRaw &&
      (routeRaw.length > 42 || /\([^)]{6,}\)/.test(routeRaw))
  );

  return {
    isStructured,
    flightNumber,
    fromCode,
    toCode,
    fromSub,
    toSub,
    depTime,
    arrTime,
    nextDayBadge,
    dateLabel,
    duration,
    flightType,
    hasVerboseLocation,
  };
}

const HOTEL_MONTH_MAP = {
  jan: 1, january: 1,
  feb: 2, february: 2,
  mar: 3, march: 3,
  apr: 4, april: 4,
  may: 5,
  jun: 6, june: 6,
  jul: 7, july: 7,
  aug: 8, august: 8,
  sep: 9, sept: 9, september: 9,
  oct: 10, october: 10,
  nov: 11, november: 11,
  dec: 12, december: 12,
};

function parseHotelDateEndpoint(rawSegment, fallbackYear = null) {
  const seg = String(rawSegment || '').trim();
  if (!seg) return null;

  let day = null;
  let month = null;
  let year = null;

  const isoMatch = seg.match(/\b(20\d{2})[-/](\d{1,2})[-/](\d{1,2})\b/);
  if (isoMatch) {
    year = Number(isoMatch[1]);
    month = Number(isoMatch[2]);
    day = Number(isoMatch[3]);
  }

  if (!day) {
    const dmyMatch = seg.match(/\b(\d{1,2})[/.-](\d{1,2})(?:[/.-](20\d{2}|\d{2}))?\b/);
    if (dmyMatch) {
      day = Number(dmyMatch[1]);
      month = Number(dmyMatch[2]);
      if (dmyMatch[3]) {
        year = dmyMatch[3].length === 2 ? 2000 + Number(dmyMatch[3]) : Number(dmyMatch[3]);
      }
    }
  }

  if (!day) {
    const viMatch = seg.match(
      /\b(\d{1,2})\s*(?:thg|tháng|th)\s*(\d{1,2})(?:[\s,]*(?:năm\s*)?(20\d{2}))?\b/i
    );
    if (viMatch) {
      day = Number(viMatch[1]);
      month = Number(viMatch[2]);
      if (viMatch[3]) year = Number(viMatch[3]);
    }
  }

  if (!day) {
    const enDmy = seg.match(
      /\b(\d{1,2})\s+(Jan(?:uary)?|Feb(?:ruary)?|Mar(?:ch)?|Apr(?:il)?|May|Jun(?:e)?|Jul(?:y)?|Aug(?:ust)?|Sep(?:t|tember)?|Oct(?:ober)?|Nov(?:ember)?|Dec(?:ember)?)(?:[\s,]+(20\d{2}))?\b/i
    );
    if (enDmy) {
      day = Number(enDmy[1]);
      month = HOTEL_MONTH_MAP[enDmy[2].toLowerCase()] || null;
      if (enDmy[3]) year = Number(enDmy[3]);
    }
  }

  if (!day) {
    const enMdy = seg.match(
      /\b(Jan(?:uary)?|Feb(?:ruary)?|Mar(?:ch)?|Apr(?:il)?|May|Jun(?:e)?|Jul(?:y)?|Aug(?:ust)?|Sep(?:t|tember)?|Oct(?:ober)?|Nov(?:ember)?|Dec(?:ember)?)\s+(\d{1,2})(?:[\s,]+(20\d{2}))?\b/i
    );
    if (enMdy) {
      month = HOTEL_MONTH_MAP[enMdy[1].toLowerCase()] || null;
      day = Number(enMdy[2]);
      if (enMdy[3]) year = Number(enMdy[3]);
    }
  }

  if (!day || !month || day < 1 || day > 31 || month < 1 || month > 12) {
    return null;
  }

  const effectiveYear = year || fallbackYear || null;

  let time = '';
  const ampmMatch = seg.match(/\b(\d{1,2})(?::(\d{2}))?\s*(AM|PM)\b/i);
  if (ampmMatch) {
    let h = Number(ampmMatch[1]);
    const m = ampmMatch[2] || '00';
    const mer = ampmMatch[3].toUpperCase();
    if (mer === 'PM' && h < 12) h += 12;
    if (mer === 'AM' && h === 12) h = 0;
    time = `${String(h).padStart(2, '0')}:${m}`;
  } else {
    const hmMatch = seg.match(/\b([01]?\d|2[0-3])\s*(?:[:hH])\s*([0-5]\d)\b/);
    if (hmMatch) {
      time = `${String(Number(hmMatch[1])).padStart(2, '0')}:${hmMatch[2]}`;
    } else {
      const hOnly = seg.match(/\b([01]?\d|2[0-3])h\b/i);
      if (hOnly) {
        time = `${String(Number(hOnly[1])).padStart(2, '0')}:00`;
      }
    }
  }

  const dd = String(day).padStart(2, '0');
  const mm = String(month).padStart(2, '0');
  const jsDate = effectiveYear ? new Date(Date.UTC(effectiveYear, month - 1, day)) : null;
  const weekdayLabels = ['CN', 'Th 2', 'Th 3', 'Th 4', 'Th 5', 'Th 6', 'Th 7'];
  const weekday = jsDate ? weekdayLabels[jsDate.getUTCDay()] : '';

  return {
    day,
    month,
    year: effectiveYear,
    explicitYear: year,
    dateShort: `${dd}/${mm}`,
    weekday,
    time,
    jsDate,
  };
}

function parseHotelWalletInfo(item, notesData, tripStartDate = '') {
  const dateRaw = String(item?.dateTime || '').trim();
  const hotelMeta = notesData?.hotelMeta || {};
  const tripYearMatch = String(tripStartDate || '').match(/^(20\d{2})/);
  const tripFallbackYear = tripYearMatch ? Number(tripYearMatch[1]) : null;

  let nightsLabel = hotelMeta.nightsLabel || '';
  const explicitNights = dateRaw.match(/(\d+)\s*(?:đêm|nights?)/i);
  if (explicitNights) {
    nightsLabel = `${explicitNights[1]} đêm`;
  }

  const cleanedDateRaw = dateRaw.replace(/\([^)]*(?:đêm|nights?)[^)]*\)/gi, '').trim();

  // Split check-in and check-out halves
  let leftRaw = '';
  let rightRaw = '';
  const labeledSplit = cleanedDateRaw.match(
    /(?:nhận\s*phòng|check[\s-]?in)\s*[:\-]?\s*(.+?)\s*(?:[·|•\n]|–|—|→|->|\s+-\s+|\s+đến\s+|\s+to\s+)\s*(?:trả\s*phòng|check[\s-]?out)\s*[:\-]?\s*(.+)$/i
  );
  if (labeledSplit) {
    leftRaw = labeledSplit[1].trim();
    rightRaw = labeledSplit[2].trim();
  } else {
    const rangeSplit = cleanedDateRaw.split(/\s*(?:→|->|=>|–|—|~|\s-\s|\sđến\s|\sto\s)\s*/i);
    if (rangeSplit.length >= 2) {
      leftRaw = rangeSplit[0].trim();
      rightRaw = rangeSplit.slice(1).join(' ').trim();
    }
  }

  let checkIn = null;
  let checkOut = null;

  if (leftRaw && rightRaw) {
    const rightFirst = parseHotelDateEndpoint(rightRaw, tripFallbackYear);
    const inferredYear = rightFirst?.explicitYear || tripFallbackYear;
    checkIn = parseHotelDateEndpoint(leftRaw, inferredYear);
    checkOut = parseHotelDateEndpoint(rightRaw, checkIn?.explicitYear || inferredYear);
  }

  if (checkIn && checkOut) {
    if (!checkIn.time && hotelMeta.checkInTime) {
      checkIn.time = hotelMeta.checkInTime;
    }
    if (!checkOut.time && hotelMeta.checkOutTime) {
      checkOut.time = hotelMeta.checkOutTime;
    }
    if (!nightsLabel && checkIn.jsDate && checkOut.jsDate) {
      const diffDays = Math.round((checkOut.jsDate - checkIn.jsDate) / 86400000);
      if (diffDays > 0 && diffDays <= 90) {
        nightsLabel = `${diffDays} đêm`;
      }
    }
  }

  const formatDateFull = (ep) => {
    if (!ep) return '';
    return ep.year ? `${ep.dateShort}/${ep.year}` : ep.dateShort;
  };

  const formatFolioMeta = (ep, timePrefix) => {
    if (!ep) return '';
    const parts = [];
    if (ep.time) {
      parts.push(`${timePrefix} ${ep.time}`);
    }
    if (ep.weekday) {
      parts.push(ep.weekday);
    }
    return parts.join(' · ');
  };

  // Build concise room + meal fact line
  const roomParts = [];
  if (hotelMeta.roomLabel) {
    roomParts.push(hotelMeta.roomLabel);
  }
  if (hotelMeta.mealShort && !roomParts.some((p) => /sáng|breakfast/i.test(p))) {
    roomParts.push(hotelMeta.mealShort);
  }
  const roomSummary = roomParts.join(' · ');

  // Concise cancellation / payment status kicker for hotel hero
  const policyLabel = hotelMeta.cancellationShort || hotelMeta.paymentShort || '';

  // Right-side summary count (used for details if needed)
  const guestRightParts = [];
  if (hotelMeta.roomCountLabel && !roomSummary.toLowerCase().includes(hotelMeta.roomCountLabel)) {
    guestRightParts.push(hotelMeta.roomCountLabel);
  }
  if (notesData?.passengerCountLabel) {
    guestRightParts.push(notesData.passengerCountLabel);
  }
  const guestRightLabel = guestRightParts.join(' · ');

  const address = String(item?.locationOrRoute || '').trim();
  const mapsUrl = address
    ? `https://www.google.com/maps/search/?api=1&query=${encodeURIComponent(address)}`
    : '';

  return {
    isStructured: Boolean(checkIn && checkOut),
    checkIn,
    checkOut,
    checkInDateFull: formatDateFull(checkIn),
    checkOutDateFull: formatDateFull(checkOut),
    checkInMeta: formatFolioMeta(checkIn, 'Từ'),
    checkOutMeta: formatFolioMeta(checkOut, 'Trước'),
    nightsLabel,
    policyLabel,
    roomSummary,
    guestRightLabel,
    pinCode: hotelMeta.pinCode || '',
    address,
    mapsUrl,
  };
}

function renderWalletMoreDetailsHtml(showHiddenNotes, notesData, isHotel = false) {
  const sections = [];

  if (showHiddenNotes && notesData) {
    if (notesData.passengers.length > 0) {
      const paxHeading = isHotel
        ? `Khách lưu trú (${notesData.passengers.length})`
        : `Hành khách (${notesData.passengers.length})`;
      sections.push(`
        <div class="tp-wallet-more-section">
          <div class="tp-wallet-more-section-head">
            <span class="tp-wallet-more-label">${escapeHtml(paxHeading)}</span>
          </div>
          <div class="tp-wallet-more-list">
            ${notesData.passengers
              .map(
                (pax) => `
                  <div class="tp-wallet-more-kv-row">
                    <div class="tp-wallet-more-kv-left">
                      <span class="tp-wallet-more-primary">${escapeHtml(pax.name)}</span>
                      ${
                        pax.baggageSummary
                          ? `<span class="tp-wallet-more-sub">${escapeHtml(pax.baggageSummary)}</span>`
                          : ''
                      }
                    </div>
                    ${
                      pax.role
                        ? `<span class="tp-wallet-more-meta">${escapeHtml(pax.role)}</span>`
                        : ''
                    }
                  </div>
                `
              )
              .join('')}
          </div>
        </div>
      `);
    }

    if (isHotel && notesData.hotelMeta && notesData.hotelMeta.detailItems.length > 0) {
      sections.push(`
        <div class="tp-wallet-more-section">
          <div class="tp-wallet-more-section-head">
            <span class="tp-wallet-more-label">Thông tin lưu trú</span>
          </div>
          <div class="tp-wallet-more-list">
            ${notesData.hotelMeta.detailItems
              .map(
                (entry) => `
                  <div class="tp-wallet-more-note-kv">
                    <span class="tp-wallet-more-key">${escapeHtml(entry.label)}</span>
                    <span class="tp-wallet-more-text">${escapeHtml(entry.value)}</span>
                  </div>
                `
              )
              .join('')}
          </div>
        </div>
      `);
    }

    if (notesData.baggageItems.length > 0) {
      sections.push(`
        <div class="tp-wallet-more-section">
          <div class="tp-wallet-more-section-head">
            <span class="tp-wallet-more-label">${escapeHtml(notesData.baggageHeading)}</span>
          </div>
          <div class="tp-wallet-more-list">
            ${notesData.baggageItems
              .map(
                (bag) => `
                  <div class="tp-wallet-more-kv-row">
                    <div class="tp-wallet-more-kv-left">
                      <span class="tp-wallet-more-key">${escapeHtml(bag.label)}</span>
                      ${
                        bag.subValue
                          ? `<span class="tp-wallet-more-sub">${escapeHtml(bag.subValue)}</span>`
                          : ''
                      }
                    </div>
                    ${
                      bag.value
                        ? `<span class="tp-wallet-more-val">${escapeHtml(bag.value)}</span>`
                        : ''
                    }
                  </div>
                `
              )
              .join('')}
          </div>
        </div>
      `);
    }

    if (notesData.otherItems.length > 0) {
      const hasPrevSection =
        notesData.passengers.length > 0 ||
        notesData.baggageItems.length > 0 ||
        Boolean(isHotel && notesData.hotelMeta?.detailItems?.length > 0);
      const otherHeading = hasPrevSection ? 'Ghi chú khác' : 'Ghi chú';
      sections.push(`
        <div class="tp-wallet-more-section">
          <div class="tp-wallet-more-section-head">
            <span class="tp-wallet-more-label">${escapeHtml(otherHeading)}</span>
          </div>
          <div class="tp-wallet-more-list">
            ${notesData.otherItems
              .map((entry) =>
                entry.label
                  ? `
                    <div class="tp-wallet-more-note-kv">
                      <span class="tp-wallet-more-key">${escapeHtml(entry.label)}</span>
                      <span class="tp-wallet-more-text">${escapeHtml(entry.value)}</span>
                    </div>
                  `
                  : `<p class="tp-wallet-more-text">${escapeHtml(entry.value)}</p>`
              )
              .join('')}
          </div>
        </div>
      `);
    }
  }

  return sections.join('');
}

function renderWalletCardHtml(item) {
  const meta = getWalletDocMeta(item.docType);
  const isFlight = meta.typeKey === 'flight';
  const isHotel = meta.typeKey === 'hotel';
  const isCopied = plannerState.copiedCodeId === item.id;
  const { cleanTitle, headerProvider } = deduplicateWalletTitleAndProvider(item.title, item.provider);
  const notesData = parseWalletNotesData(
    item.notes,
    isFlight,
    getEffectiveTravelerCount(),
    isHotel
  );
  const flight = isFlight ? parseFlightWalletInfo(item, cleanTitle, notesData) : null;
  const isStructuredFlight = Boolean(isFlight && flight?.isStructured);
  const hotel = isHotel ? parseHotelWalletInfo(item, notesData, plannerState.trip?.startDate) : null;

  const headerPrimary = isStructuredFlight
    ? headerProvider || flight.flightNumber || meta.label
    : meta.label;
  const headerSecondaryParts = [];
  if (isStructuredFlight) {
    if (flight.flightNumber && !headerPrimary.includes(flight.flightNumber)) {
      headerSecondaryParts.push(flight.flightNumber);
    }
  } else {
    if (headerProvider) headerSecondaryParts.push(headerProvider);
    if (flight?.flightNumber && !headerSecondaryParts.some((p) => p.includes(flight.flightNumber))) {
      headerSecondaryParts.push(flight.flightNumber);
    }
  }

  const showHiddenNotes = Boolean(notesData.hasHiddenNotes && item.notes);
  const moreDetailsHtml = renderWalletMoreDetailsHtml(showHiddenNotes, notesData, isHotel);
  const hasMoreDetails = Boolean(moreDetailsHtml);

  let moreSummaryLabel = 'Xem chi tiết';
  if (isHotel) {
    if (notesData.hasPassengerList && (notesData.hotelMeta?.detailItems?.length > 0 || notesData.otherItems.length > 0)) {
      moreSummaryLabel = 'Chi tiết phòng & khách lưu trú';
    } else if (notesData.hasPassengerList) {
      moreSummaryLabel = 'Chi tiết khách lưu trú';
    } else if (notesData.hotelMeta?.detailItems?.length > 0) {
      moreSummaryLabel = 'Chi tiết phòng & lưu ý';
    } else if (showHiddenNotes) {
      moreSummaryLabel = 'Xem ghi chú chi tiết';
    }
  } else if (notesData.hasPassengerList && notesData.baggageItems.length > 0) {
    moreSummaryLabel = 'Chi tiết hành khách & hành lý';
  } else if (notesData.hasPassengerList) {
    moreSummaryLabel = 'Chi tiết hành khách';
  } else if (notesData.baggageItems.length > 0) {
    moreSummaryLabel = 'Chi tiết hành lý';
  } else if (showHiddenNotes) {
    moreSummaryLabel = 'Xem ghi chú chi tiết';
  }

  const renderPassengerNamesRowHtml = (rightLabel) => `
    <div class="tp-wallet-fact-line">
      <span class="tp-wallet-fact-main tp-wallet-fact-names">
        <span class="tp-wallet-mini-icon">${WALLET_ICON_SVGS.user}</span>
        <span class="tp-wallet-fact-names-list">${notesData.passengerShortNames
          .map((name, idx, arr) => {
            const isLast = idx === arr.length - 1;
            const isNextOverflow = !isLast && arr[idx + 1].startsWith('+');
            const sep = isLast || isNextOverflow ? '' : ',';
            return `<span class="tp-wallet-pax-name">${escapeHtml(name)}${sep}</span>`;
          })
          .join('')}</span>
      </span>
      ${
        rightLabel
          ? `<span class="tp-wallet-fact-pax">${escapeHtml(rightLabel)}</span>`
          : ''
      }
    </div>
  `;

  const hasFlightFacts = Boolean(
    notesData.passengerShortNamesLabel ||
      notesData.baggageLabel ||
      notesData.passengerCountLabel
  );

  const hasHotelFacts = Boolean(isHotel && hotel && hotel.address);

  const bodyHtml = isStructuredFlight
    ? `
      ${
        flight.dateLabel
          ? `
            <div class="tp-wallet-schedule-row">
              <span class="tp-wallet-date">${escapeHtml(flight.dateLabel)}</span>
            </div>
          `
          : ''
      }
      <div class="tp-wallet-flight-box">
        <div class="tp-wallet-leg">
          <span class="tp-wallet-iata">${escapeHtml(flight.fromCode)}</span>
          ${
            flight.depTime
              ? `<span class="tp-wallet-time">${escapeHtml(flight.depTime)}</span>`
              : ''
          }
          ${
            flight.fromSub
              ? `<span class="tp-wallet-terminal">${escapeHtml(flight.fromSub)}</span>`
              : ''
          }
        </div>
        <div class="tp-wallet-flight-mid">
          ${
            flight.duration
              ? `<span class="tp-wallet-mid-duration">${escapeHtml(flight.duration)}</span>`
              : ''
          }
          <div class="tp-wallet-mid-track" aria-hidden="true">
            <span class="tp-wallet-flight-line"></span>
            <span class="tp-wallet-flight-plane">${WALLET_ICON_SVGS.planeSmall}</span>
            <span class="tp-wallet-flight-line"></span>
          </div>
          ${
            flight.flightType
              ? `<span class="tp-wallet-mid-type">${escapeHtml(flight.flightType)}</span>`
              : ''
          }
        </div>
        <div class="tp-wallet-leg is-right">
          <span class="tp-wallet-iata">${escapeHtml(flight.toCode)}</span>
          ${
            flight.arrTime
              ? `
                <span class="tp-wallet-time">
                  ${escapeHtml(flight.arrTime)}${
                    flight.nextDayBadge
                      ? `<sup class="tp-wallet-nextday">${escapeHtml(flight.nextDayBadge)}</sup>`
                      : ''
                  }
                </span>
              `
              : ''
          }
          ${
            flight.toSub
              ? `<span class="tp-wallet-terminal">${escapeHtml(flight.toSub)}</span>`
              : ''
          }
        </div>
      </div>
      ${
        hasFlightFacts
          ? `
            <div class="tp-wallet-facts">
              ${
                notesData.passengerShortNames.length > 0
                  ? renderPassengerNamesRowHtml(notesData.passengerCountLabel)
                  : ''
              }
              ${
                notesData.baggageLabel || (!notesData.passengerShortNamesLabel && notesData.passengerCountLabel)
                  ? `
                    <div class="tp-wallet-fact-line">
                      ${
                        notesData.baggageLabel
                          ? `
                            <span class="tp-wallet-fact-main">
                              <span class="tp-wallet-mini-icon">${WALLET_ICON_SVGS.luggage}</span>
                              <span>${escapeHtml(notesData.baggageLabel)}</span>
                            </span>
                          `
                          : '<span></span>'
                      }
                      ${
                        !notesData.passengerShortNamesLabel && notesData.passengerCountLabel
                          ? `<span class="tp-wallet-fact-pax">${escapeHtml(notesData.passengerCountLabel)}</span>`
                          : ''
                      }
                    </div>
                  `
                  : ''
              }
            </div>
          `
          : notesData.inlineNote
            ? `<p class="tp-wallet-inline-note">${escapeHtml(notesData.inlineNote)}</p>`
            : ''
      }
    `
    : isHotel && hotel
      ? `
        <div class="tp-wallet-hotel-hero">
          <div class="tp-wallet-hotel-top">
            <h4 class="tp-wallet-hotel-title">${escapeHtml(cleanTitle || item.title || 'Đặt phòng khách sạn')}</h4>
            ${
              hotel.nightsLabel
                ? `<span class="tp-wallet-hotel-nights">${escapeHtml(hotel.nightsLabel)}</span>`
                : ''
            }
          </div>
          ${
            hotel.policyLabel
              ? `<div class="tp-wallet-hotel-policy">${escapeHtml(hotel.policyLabel)}</div>`
              : ''
          }
        </div>
        ${
          hotel.isStructured
            ? `
              <div class="tp-wallet-folio-grid">
                <div class="tp-wallet-folio-col">
                  <span class="tp-wallet-folio-kicker">Nhận phòng</span>
                  <span class="tp-wallet-folio-date">${escapeHtml(hotel.checkInDateFull)}</span>
                  ${
                    hotel.checkInMeta
                      ? `<span class="tp-wallet-folio-meta">${escapeHtml(hotel.checkInMeta)}</span>`
                      : ''
                  }
                </div>
                <div class="tp-wallet-folio-col is-checkout">
                  <span class="tp-wallet-folio-kicker">Trả phòng</span>
                  <span class="tp-wallet-folio-date">${escapeHtml(hotel.checkOutDateFull)}</span>
                  ${
                    hotel.checkOutMeta
                      ? `<span class="tp-wallet-folio-meta">${escapeHtml(hotel.checkOutMeta)}</span>`
                      : ''
                  }
                </div>
              </div>
            `
            : item.dateTime
              ? `
                <div class="tp-wallet-kv-row is-primary">
                  <span class="tp-wallet-mini-icon">${WALLET_ICON_SVGS.calendar}</span>
                  <span>${escapeHtml(item.dateTime)}</span>
                </div>
              `
              : ''
        }
        ${
          hasHotelFacts
            ? `
              <div class="tp-wallet-facts">
                <div class="tp-wallet-fact-line">
                  <span class="tp-wallet-fact-main tp-wallet-fact-address">
                    <span class="tp-wallet-mini-icon">${WALLET_ICON_SVGS.pin}</span>
                    <span>${escapeHtml(hotel.address)}</span>
                  </span>
                  ${
                    hotel.mapsUrl
                      ? `<a href="${escapeHtml(hotel.mapsUrl)}" target="_blank" rel="noopener noreferrer" class="tp-wallet-map-link">Maps ↗</a>`
                      : ''
                  }
                </div>
              </div>
            `
            : ''
        }
        ${
          notesData.inlineNote
            ? `<p class="tp-wallet-inline-note">${escapeHtml(notesData.inlineNote)}</p>`
            : ''
        }
      `
      : `
        <h4 class="tp-wallet-doc-title">${escapeHtml(cleanTitle || item.title || 'Giấy tờ chuyến đi')}</h4>
        <div class="tp-wallet-kv">
          ${
            item.dateTime
              ? `
                <div class="tp-wallet-kv-row is-primary">
                  <span class="tp-wallet-mini-icon">${WALLET_ICON_SVGS.calendar}</span>
                  <span>${escapeHtml(item.dateTime)}</span>
                </div>
              `
              : ''
          }
          ${
            item.locationOrRoute
              ? `
                <div class="tp-wallet-kv-row">
                  <span class="tp-wallet-mini-icon">${WALLET_ICON_SVGS.pin}</span>
                  <span>${escapeHtml(item.locationOrRoute)}</span>
                </div>
              `
              : ''
          }
          ${
            notesData.inlineNote
              ? `<p class="tp-wallet-inline-note">${escapeHtml(notesData.inlineNote)}</p>`
              : ''
          }
        </div>
      `;

  return `
    <article class="tp-wallet-card is-${meta.typeKey}">
      <div class="tp-wallet-head">
        <div class="tp-wallet-type">
          <span class="tp-wallet-type-icon">${meta.iconSvg}</span>
          <span class="tp-wallet-type-primary">${escapeHtml(headerPrimary)}</span>
          ${
            headerSecondaryParts.length > 0
              ? `<span class="tp-wallet-type-sub">· ${escapeHtml(headerSecondaryParts.join(' · '))}</span>`
              : ''
          }
        </div>
        <div class="tp-row-actions">
          <button type="button" data-planner-action="edit-item" data-tab="wallet" data-item-id="${escapeHtml(item.id)}" class="tp-text-btn">Sửa</button>
          <button type="button" data-planner-action="delete-item" data-tab="wallet" data-item-id="${escapeHtml(item.id)}" class="tp-text-btn tp-text-danger">Xóa</button>
        </div>
      </div>

      <div class="tp-wallet-card-main">
        ${bodyHtml}
      </div>

      ${
        item.bookingCode
          ? `
            <div class="tp-wallet-code-bar">
              <div class="tp-wallet-code-meta">
                <span class="tp-wallet-code-label">${escapeHtml(meta.codeLabel)}${
                  hotel?.pinCode ? ` · PIN ${escapeHtml(hotel.pinCode)}` : ''
                }</span>
                <span class="tp-wallet-code-val">${escapeHtml(item.bookingCode)}</span>
              </div>
              <button
                type="button"
                data-planner-action="copy-code"
                data-code="${escapeHtml(item.bookingCode)}"
                data-item-id="${escapeHtml(item.id)}"
                class="tp-wallet-copy-btn ${isCopied ? 'is-copied' : ''}"
              >
                <span class="tp-wallet-copy-icon">${isCopied ? WALLET_ICON_SVGS.check : WALLET_ICON_SVGS.copy}</span>
                <span>${isCopied ? 'Đã chép' : 'Chép mã'}</span>
              </button>
            </div>
          `
          : ''
      }

      ${
        hasMoreDetails
          ? `
            <details class="tp-wallet-more">
              <summary class="tp-wallet-more-summary">
                <span>${escapeHtml(moreSummaryLabel)}</span>
                <span class="tp-wallet-more-chevron">${WALLET_ICON_SVGS.chevron}</span>
              </summary>
              <div class="tp-wallet-more-body">
                ${moreDetailsHtml}
              </div>
            </details>
          `
          : ''
      }
    </article>
  `;
}

function isWalletExtractorExpanded() {
  if (plannerState.isExtractingDoc) {
    return true;
  }
  const currentTripKey = String(plannerState.trip.id || '');
  const explicit =
    plannerState.walletExtractorTripId === currentTripKey
      ? plannerState.showWalletExtractor
      : null;
  if (explicit !== null) {
    return Boolean(explicit);
  }
  return plannerState.trip.wallet.length === 0;
}

function renderWalletTabHtml() {
  const items = plannerState.trip.wallet;
  const isExtractorOpen = isWalletExtractorExpanded();

  const extractorHtml = isExtractorOpen
    ? `
      <div class="tp-extract-box">
        <div class="tp-extract-head">
          <div class="tp-extract-head-copy">
            <h4 class="tp-sub-heading">Trích xuất Ví giấy tờ bằng Google Gemini</h4>
            <p class="tp-panel-sub">Dán nội dung vé máy bay hoặc xác nhận khách sạn để tự động tách mã đặt chỗ, giờ bay và địa chỉ — hoặc chuyển sang chế độ sao chép prompt dự phòng.</p>
          </div>
          <button
            type="button"
            data-planner-action="toggle-wallet-extractor"
            class="tp-extract-collapse-btn"
            aria-expanded="true"
            title="Thu gọn khung trích xuất"
          >
            <span>Thu gọn</span>
            <span aria-hidden="true">▴</span>
          </button>
        </div>
        <textarea
          rows="3"
          data-planner-input="extract-text"
          placeholder="Dán email xác nhận vé máy bay / booking khách sạn vào đây (VD: Vietnam Airlines VN300, PNR K8M9P2, SGN → NRT...)"
          class="tp-textarea"
        >${escapeHtml(plannerState.extractInputText)}</textarea>
        <div class="tp-extract-actions">
          <button
            type="button"
            data-planner-action="extract-wallet-api"
            class="tp-btn-dark"
            ${plannerState.isExtractingDoc ? 'disabled' : ''}
          >
            ${plannerState.isExtractingDoc ? 'Đang trích xuất giấy tờ...' : 'Trích xuất tự động bằng Gemini'}
          </button>
          <button type="button" data-planner-action="open-editor" data-tab="wallet" class="tp-btn-secondary">
            + Nhập tay giấy tờ
          </button>
          <button
            type="button"
            data-planner-action="toggle-manual-wallet-mode"
            class="tp-text-btn"
            aria-expanded="${plannerState.showManualWalletMode ? 'true' : 'false'}"
          >
            ${plannerState.showManualWalletMode ? 'Ẩn chế độ thủ công ▴' : 'Dùng Gemini Web thủ công ▾'}
          </button>
        </div>

        ${
          plannerState.showManualWalletMode
            ? `
              <div class="tp-wallet-import-row">
                <div class="tp-extract-actions">
                  <a
                    href="https://gemini.google.com/app"
                    target="_blank"
                    rel="noopener noreferrer"
                    data-planner-action="copy-wallet-prompt"
                    class="tp-btn-primary"
                  >
                    ${plannerState.walletPromptCopied ? 'Đã sao chép & mở Gemini ✓' : '1. Sao chép prompt & Mở Gemini ↗'}
                  </a>
                </div>
                <textarea
                  rows="2"
                  data-planner-input="wallet-json"
                  placeholder="Bước 2: Dán khối JSON kết quả từ Gemini Web vào đây..."
                  class="tp-textarea tp-mono"
                >${escapeHtml(plannerState.walletJsonInput)}</textarea>
                <div class="tp-extract-actions">
                  <button type="button" data-planner-action="import-wallet-json" class="tp-btn-dark">
                    2. Nạp vào Ví giấy tờ
                  </button>
                </div>
              </div>
            `
            : ''
        }
      </div>
    `
    : `
      <div class="tp-wallet-toolbar">
        <button
          type="button"
          data-planner-action="toggle-wallet-extractor"
          class="tp-wallet-extract-toggle"
          aria-expanded="false"
        >
          <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
            <path d="M12 3l1.9 5.1L19 10l-5.1 1.9L12 17l-1.9-5.1L5 10l5.1-1.9L12 3z" />
          </svg>
          <span>Trích xuất bằng Gemini</span>
          <span class="tp-wallet-extract-caret" aria-hidden="true">▾</span>
        </button>
        <button type="button" data-planner-action="open-editor" data-tab="wallet" class="tp-btn-secondary">
          + Nhập tay giấy tờ
        </button>
      </div>
    `;

  return `
    <div class="tp-tab-section">
      ${extractorHtml}

      ${renderItemEditorHtml('wallet')}

      ${
        items.length === 0
          ? `
            <div class="tp-empty">
              <p class="tp-empty-title">Ví giấy tờ chưa có mục nào</p>
              <p class="tp-empty-sub">Sau khi đặt vé hoặc khách sạn, hãy dùng mục "Trích xuất bằng Gemini" để dán nội dung xác nhận, hoặc bấm "+ Nhập tay giấy tờ".</p>
            </div>
          `
          : `
            <div class="tp-wallet-list">
              ${items.map((item) => renderWalletCardHtml(item)).join('')}
            </div>
          `
      }
    </div>
  `;
}

function renderItineraryTabHtml() {
  if (plannerState.isGeneratingPlan) {
    return renderLoadingSkeletonHtml('Google Gemini đang xây dựng lịch trình theo từng ngày...');
  }

  const items = plannerState.trip.itinerary;
  const groups = new Map();
  items.forEach((item) => {
    const dayNum = Number(item.dayNumber) || 1;
    const key = String(dayNum);
    if (!groups.has(key)) {
      groups.set(key, { dayNumber: dayNum, date: item.date || '', items: [] });
    }
    const bucket = groups.get(key);
    if (!bucket.date && item.date) {
      bucket.date = item.date;
    }
    bucket.items.push(item);
  });
  const sortedGroups = Array.from(groups.values()).sort((a, b) => a.dayNumber - b.dayNumber);

  const activeDayFilter =
    plannerState.itineraryDayFilter === 'all' ||
    sortedGroups.some((g) => String(g.dayNumber) === String(plannerState.itineraryDayFilter))
      ? String(plannerState.itineraryDayFilter)
      : 'all';

  const visibleGroups =
    activeDayFilter === 'all'
      ? sortedGroups
      : sortedGroups.filter((g) => String(g.dayNumber) === activeDayFilter);

  return `
    <div class="tp-tab-section">
      <div class="tp-tl-bar ${sortedGroups.length > 1 ? '' : 'is-compact'}">
        ${
          sortedGroups.length > 1
            ? `
              <div class="tp-tl-day-strip-shell" id="tp-tl-day-shell">
                <div class="tp-tl-day-nav" id="tp-tl-day-nav" role="group" aria-label="Lọc lịch trình theo ngày">
                  <button
                    type="button"
                    data-planner-action="set-itinerary-day"
                    data-day="all"
                    class="tp-tl-day-btn ${activeDayFilter === 'all' ? 'is-active' : ''}"
                    aria-pressed="${activeDayFilter === 'all' ? 'true' : 'false'}"
                  >
                    <span class="tp-tl-day-kicker">Tất cả</span>
                    <span class="tp-tl-day-val">${sortedGroups.length} ngày</span>
                  </button>
                  ${sortedGroups
                    .map((g) => {
                      const dayKey = String(g.dayNumber);
                      const isActive = activeDayFilter === dayKey;
                      const bottomVal = g.date ? formatShortViDate(g.date) : `${g.items.length} hđ`;
                      return `
                        <button
                          type="button"
                          data-planner-action="set-itinerary-day"
                          data-day="${dayKey}"
                          class="tp-tl-day-btn ${isActive ? 'is-active' : ''}"
                          aria-pressed="${isActive ? 'true' : 'false'}"
                        >
                          <span class="tp-tl-day-kicker">Ngày ${g.dayNumber}</span>
                          <span class="tp-tl-day-val">${escapeHtml(bottomVal)}</span>
                        </button>
                      `;
                    })
                    .join('')}
                </div>
              </div>
            `
            : ''
        }

        <button type="button" data-planner-action="open-editor" data-tab="itinerary" class="tp-btn-secondary tp-tl-add-btn">
          + Thêm<span class="tp-tl-add-full"> hoạt động</span>
        </button>
      </div>

      ${renderItemEditorHtml('itinerary')}

      ${
        sortedGroups.length === 0
          ? `
            <div class="tp-empty">
              <p class="tp-empty-title">Chưa có lịch trình chi tiết</p>
              <p class="tp-empty-sub">Bấm tạo tự động để Google Gemini lên trọn gói Lịch trình, Chi phí dự kiến, Địa điểm và Cẩm nang ngay trong ứng dụng.</p>
              <div class="tp-empty-actions">
                <button type="button" data-planner-action="generate-plan-api" class="tp-btn-dark" ${plannerState.isGeneratingPlan ? 'disabled' : ''}>
                  Tạo tự động bằng Gemini
                </button>
                <a
                  href="https://gemini.google.com/app"
                  target="_blank"
                  rel="noopener noreferrer"
                  data-planner-action="focus-plan-setup"
                  class="tp-btn-secondary"
                >
                  Sao chép prompt & Mở Gemini ↗
                </a>
              </div>
            </div>
          `
          : `
            <div class="tp-tl-days">
              ${visibleGroups
                .map((group) => {
                  const daySubtotal = group.items.reduce(
                    (sum, item) => sum + parseVndAmount(item.estimatedCost),
                    0
                  );
                  return `
                    <section class="tp-tl-day" aria-label="Lịch trình Ngày ${group.dayNumber}">
                      <header class="tp-tl-day-head">
                        <div class="tp-tl-day-ident">
                          <h3 class="tp-tl-day-title">Ngày ${group.dayNumber}</h3>
                          ${
                            group.date
                              ? `<span class="tp-tl-day-date">${escapeHtml(formatViDateWithWeekday(group.date))}</span>`
                              : ''
                          }
                        </div>
                        <div class="tp-tl-day-summary">
                          <span>${group.items.length} hoạt động</span>
                          ${
                            daySubtotal > 0
                              ? `<span aria-hidden="true">·</span><span class="tp-tl-day-subtotal">${escapeHtml(formatVnd(daySubtotal))}</span>`
                              : ''
                          }
                        </div>
                      </header>

                      <div class="tp-tl-track">
                        ${group.items
                          .map((item) => {
                            const timeLabel = String(item.timeSlot || '').trim() || 'Linh hoạt';
                            const rawCost = String(item.estimatedCost || '').trim();
                            const isFreeCost =
                              Boolean(rawCost) &&
                              (/miễn phí|free/i.test(rawCost) || parseVndAmount(rawCost) === 0);
                            const costClass = !rawCost
                              ? 'tp-tl-tag-cost is-empty'
                              : isFreeCost
                              ? 'tp-tl-tag-cost is-free'
                              : 'tp-tl-tag-cost';
                            const costLabel = rawCost || 'Chưa ước tính';

                            return `
                              <div class="tp-tl-stop">
                                <div class="tp-tl-rail" aria-hidden="true">
                                  <span class="tp-tl-dot"></span>
                                  <span class="tp-tl-line"></span>
                                </div>
                                <div class="tp-tl-card-wrap">
                                  <article class="tp-tl-card">
                                    <div class="tp-tl-top">
                                      <div class="tp-tl-tags">
                                        <span class="tp-tl-tag tp-tl-tag-time" title="Thời gian">
                                          <svg fill="none" viewBox="0 0 24 24" stroke="currentColor" stroke-width="2" aria-hidden="true">
                                            <path stroke-linecap="round" stroke-linejoin="round" d="M12 6v6l4 2.25M21 12a9 9 0 11-18 0 9 9 0 0118 0z" />
                                          </svg>
                                          <span>${escapeHtml(timeLabel)}</span>
                                        </span>
                                        <span class="tp-tl-tag ${costClass}" title="Giá tiền dự kiến">
                                          <svg fill="none" viewBox="0 0 24 24" stroke="currentColor" stroke-width="2" aria-hidden="true">
                                            <path stroke-linecap="round" stroke-linejoin="round" d="M2.25 18.75a60.07 60.07 0 0115.797 2.101c.727.198 1.453-.342 1.453-1.096V18.75M3.75 4.5v.75A.75.75 0 013 6h-.75m0 0v-.375c0-.621.504-1.125 1.125-1.125H20.25M2.25 6v9m18-10.5v.75c0 .414.336.75.75.75h.75m-1.5-1.5h.375c.621 0 1.125.504 1.125 1.125v9.75c0 .621-.504 1.125-1.125 1.125h-.375m1.5-1.5H21a.75.75 0 00-.75.75v.75m0 0H3.75m0 0h-.375a1.125 1.125 0 01-1.125-1.125V15m1.5 1.5v-.75A.75.75 0 003 15h-.75M15 10.5a3 3 0 11-6 0 3 3 0 016 0zm3 0h.008v.008H18V10.5zm-12 0h.008v.008H6V10.5z" />
                                          </svg>
                                          <span>${escapeHtml(costLabel)}</span>
                                        </span>
                                      </div>

                                      <div class="tp-tl-actions">
                                        <button type="button" data-planner-action="edit-item" data-tab="itinerary" data-item-id="${escapeHtml(item.id)}" class="tp-text-btn">Sửa</button>
                                        <button type="button" data-planner-action="delete-item" data-tab="itinerary" data-item-id="${escapeHtml(item.id)}" class="tp-text-btn tp-text-danger">Xóa</button>
                                      </div>
                                    </div>

                                    <h4 class="tp-tl-activity">${escapeHtml(item.activity)}</h4>
                                    ${
                                      item.location
                                        ? `
                                          <p class="tp-tl-location">
                                            <svg fill="none" viewBox="0 0 24 24" stroke="currentColor" stroke-width="2" aria-hidden="true">
                                              <path stroke-linecap="round" stroke-linejoin="round" d="M15 10.5a3 3 0 11-6 0 3 3 0 016 0z" />
                                              <path stroke-linecap="round" stroke-linejoin="round" d="M19.5 10.5c0 7.142-7.5 11.25-7.5 11.25S4.5 17.642 4.5 10.5a7.5 7.5 0 1115 0z" />
                                            </svg>
                                            <span>${escapeHtml(item.location)}</span>
                                          </p>
                                        `
                                        : ''
                                    }
                                    ${item.notes ? `<p class="tp-tl-note">${escapeHtml(item.notes)}</p>` : ''}
                                  </article>
                                </div>
                              </div>
                            `;
                          })
                          .join('')}
                      </div>
                    </section>
                  `;
                })
                .join('')}
            </div>
          `
      }
    </div>
  `;
}

function renderCostsTabHtml() {
  if (plannerState.isGeneratingPlan) {
    return renderLoadingSkeletonHtml('Google Gemini đang tổng hợp dự toán chi phí chuyến đi...');
  }

  const trip = plannerState.trip;
  const rawCosts = Array.isArray(trip.costs) ? trip.costs : [];
  const headcount = getEffectiveTravelerCount();
  const summary = computeCostSummary(rawCosts, headcount);

  const activeCategories = COST_CATEGORIES.filter((cat) =>
    summary.enrichedItems.some((item) => item.category === cat)
  );
  const currentFilter =
    plannerState.costFilter === 'all' || activeCategories.includes(plannerState.costFilter)
      ? plannerState.costFilter
      : 'all';
  const visibleItems =
    currentFilter === 'all'
      ? summary.enrichedItems
      : summary.enrichedItems.filter((item) => item.category === currentFilter);

  const visibleGroupTotal = visibleItems.reduce((sum, item) => sum + item.groupTotal, 0);
  const visiblePerPersonTotal = Math.round(visibleGroupTotal / summary.travelerCount);
  const itineraryHasCosts = (trip.itinerary || []).some((it) => parseVndAmount(it.estimatedCost) > 0);

  return `
    <div class="tp-tab-section">
      <!-- 2 KPI Tổng hợp trọng tâm: Tổng cả đoàn & Bình quân mỗi người -->
      <div class="tp-cost-summary" aria-label="Tổng hợp chi phí dự kiến">
        <div class="tp-cost-card tp-cost-card-dark">
          <span class="tp-cost-card-label">Tổng dự kiến cả đoàn</span>
          <strong class="tp-cost-card-value">${escapeHtml(formatVnd(summary.grandTotal))}</strong>
          <span class="tp-cost-card-sub">
            ${escapeHtml(`${rawCosts.length} khoản chi · ${trip.budgetLevel || 'Cân bằng'}`)}
          </span>
        </div>

        <div class="tp-cost-card">
          <div class="tp-cost-card-top">
            <span class="tp-cost-card-label">Bình quân mỗi người</span>
            <div class="tp-headcount-stepper" role="group" aria-label="Điều chỉnh số người tính chi phí">
              <button
                type="button"
                data-planner-action="step-cost-headcount"
                data-delta="-1"
                class="tp-stepper-btn"
                aria-label="Giảm 1 người"
                ${headcount <= 1 ? 'disabled' : ''}
              >−</button>
              <span class="tp-stepper-val">${headcount} người</span>
              <button
                type="button"
                data-planner-action="step-cost-headcount"
                data-delta="1"
                class="tp-stepper-btn"
                aria-label="Tăng 1 người"
                ${headcount >= 20 ? 'disabled' : ''}
              >+</button>
            </div>
          </div>
          <strong class="tp-cost-card-value">${escapeHtml(formatVnd(summary.perPersonTotal))}</strong>
          <span class="tp-cost-card-sub">Tự quy đổi theo khoản riêng & dùng chung</span>
        </div>
      </div>

      ${
        summary.grandTotal > 0
          ? `
            <!-- Dải phân bổ tỷ trọng theo 6 nhóm chi phí -->
            <div class="tp-cost-breakdown" aria-label="Phân bổ chi phí theo nhóm">
              <div class="tp-cost-bar" role="presentation">
                ${summary.byCategory
                  .filter((c) => c.groupTotal > 0)
                  .map((c) => {
                    const widthPct = Math.max(2, (c.groupTotal / summary.grandTotal) * 100);
                    return `<span class="tp-cost-bar-seg" style="width:${widthPct.toFixed(2)}%;background:${c.color};" title="${escapeHtml(`${c.category}: ${formatVnd(c.groupTotal)} (${c.sharePct}%)`)}"></span>`;
                  })
                  .join('')}
              </div>
              <div class="tp-cost-cat-grid">
                ${summary.byCategory
                  .map(
                    (c) => `
                      <div class="tp-cost-cat-row">
                        <span class="tp-cost-cat-name">
                          <span class="tp-cost-swatch" style="background:${c.color};" aria-hidden="true"></span>
                          <span>${escapeHtml(c.category)}</span>
                        </span>
                        <span class="tp-cost-cat-val">
                          <span>${escapeHtml(formatVnd(c.groupTotal))}</span>
                          <span class="tp-cost-cat-pct">${c.sharePct}%</span>
                        </span>
                      </div>
                    `
                  )
                  .join('')}
              </div>
            </div>
          `
          : ''
      }

      <!-- Thanh lọc nhóm & nút thêm khoản chi -->
      <div class="tp-section-toolbar">
        <div class="tp-filter-bar" role="group" aria-label="Lọc theo nhóm chi phí">
          <button
            type="button"
            data-planner-action="set-cost-filter"
            data-filter="all"
            class="tp-filter-btn ${currentFilter === 'all' ? 'is-active' : ''}"
          >Tất cả (${rawCosts.length})</button>
          ${activeCategories
            .map(
              (cat) => `
                <button
                  type="button"
                  data-planner-action="set-cost-filter"
                  data-filter="${escapeHtml(cat)}"
                  class="tp-filter-btn ${currentFilter === cat ? 'is-active' : ''}"
                >${escapeHtml(cat)}</button>
              `
            )
            .join('')}
        </div>
        <div class="tp-cost-toolbar-actions">
          ${
            rawCosts.length === 0 && itineraryHasCosts
              ? `
                <button type="button" data-planner-action="import-costs-from-itinerary" class="tp-btn-secondary">
                  Gom từ Lịch trình
                </button>
              `
              : ''
          }
          <button type="button" data-planner-action="open-editor" data-tab="costs" class="tp-btn-secondary">
            + Thêm khoản chi
          </button>
        </div>
      </div>

      ${renderItemEditorHtml('costs')}

      ${
        visibleItems.length === 0
          ? `
            <div class="tp-empty">
              <p class="tp-empty-title">Chưa có bảng chi phí dự kiến</p>
              <p class="tp-empty-sub">
                Tạo tự động bằng Google Gemini để dự toán trọn gói vé máy bay, lưu trú, ăn uống, di chuyển và tham quan theo đúng số người và mức ngân sách.
              </p>
              <div class="tp-empty-actions">
                <button type="button" data-planner-action="generate-plan-api" class="tp-btn-dark" ${plannerState.isGeneratingPlan ? 'disabled' : ''}>
                  Tạo tự động bằng Gemini
                </button>
                ${
                  itineraryHasCosts
                    ? `
                      <button type="button" data-planner-action="import-costs-from-itinerary" class="tp-btn-secondary">
                        Gom chi phí từ Lịch trình
                      </button>
                    `
                    : ''
                }
                <button type="button" data-planner-action="open-editor" data-tab="costs" class="tp-btn-secondary">
                  + Thêm khoản chi đầu tiên
                </button>
              </div>
            </div>
          `
          : `
            <div class="tp-list tp-cost-list">
              ${visibleItems
                .map((item) => {
                  const basisLabel = item.pricingBasis === 'per_group' ? 'Cả đoàn / Dùng chung' : 'Theo người';
                  const accentColor = COST_CATEGORY_COLORS[item.category] || '#8b9282';
                  const subCalc =
                    item.pricingBasis === 'per_group'
                      ? `${formatVnd(item.perPersonAmount)} / người`
                      : headcount > 1
                      ? `${headcount} × ${formatVnd(item.amountVnd)}`
                      : '1 người';
                  return `
                    <article class="tp-item-row tp-cost-row" style="--cost-accent: ${escapeHtml(accentColor)};">
                      <div class="tp-item-main">
                        <p class="tp-item-meta">${escapeHtml(`${item.category} · ${basisLabel}`)}</p>
                        <h4 class="tp-item-title">${escapeHtml(item.title)}</h4>
                        ${item.notes ? `<p class="tp-item-note">${escapeHtml(item.notes)}</p>` : ''}
                      </div>
                      <div class="tp-cost-aside">
                        <div class="tp-cost-amounts">
                          <span class="tp-cost-amount-main">${escapeHtml(formatVnd(item.groupTotal))}</span>
                          <span class="tp-cost-amount-sub">${escapeHtml(subCalc)}</span>
                        </div>
                        <div class="tp-row-actions">
                          <button type="button" data-planner-action="edit-item" data-tab="costs" data-item-id="${escapeHtml(item.id)}" class="tp-text-btn">Sửa</button>
                          <button type="button" data-planner-action="delete-item" data-tab="costs" data-item-id="${escapeHtml(item.id)}" class="tp-text-btn tp-text-danger">Xóa</button>
                        </div>
                      </div>
                    </article>
                  `;
                })
                .join('')}
            </div>

            <div class="tp-cost-footer" aria-label="Dòng tổng kết chi phí">
              <span class="tp-cost-footer-label">
                ${escapeHtml(currentFilter === 'all' ? `Tổng cộng (${visibleItems.length} khoản · ${headcount} người)` : `Tổng nhóm "${currentFilter}" (${visibleItems.length} khoản)`)}
              </span>
              <div class="tp-cost-footer-values">
                <strong>${escapeHtml(formatVnd(visibleGroupTotal))}</strong>
                <span>${escapeHtml(`≈ ${formatVnd(visiblePerPersonTotal)} / người`)}</span>
              </div>
            </div>
          `
      }
    </div>
  `;
}

function renderPlacesTabHtml() {
  if (plannerState.isGeneratingPlan) {
    return renderLoadingSkeletonHtml('Google Gemini đang tổng hợp các địa điểm nên đến...');
  }

  const items = plannerState.trip.places;
  const categories = Array.from(new Set(items.map((p) => p.category).filter(Boolean)));
  const visibleItems =
    plannerState.placeFilter === 'all'
      ? items
      : items.filter((p) => p.category === plannerState.placeFilter);

  return `
    <div class="tp-tab-section">
      <div class="tp-section-toolbar">
        <div class="tp-filter-bar" role="group" aria-label="Lọc theo phân loại địa điểm">
          <button
            type="button"
            data-planner-action="set-place-filter"
            data-filter="all"
            class="tp-filter-btn ${plannerState.placeFilter === 'all' ? 'is-active' : ''}"
          >Tất cả (${items.length})</button>
          ${categories
            .map(
              (cat) => `
                <button
                  type="button"
                  data-planner-action="set-place-filter"
                  data-filter="${escapeHtml(cat)}"
                  class="tp-filter-btn ${plannerState.placeFilter === cat ? 'is-active' : ''}"
                >${escapeHtml(cat)}</button>
              `
            )
            .join('')}
        </div>
        <button type="button" data-planner-action="open-editor" data-tab="places" class="tp-btn-secondary">
          + Thêm địa điểm
        </button>
      </div>

      ${renderItemEditorHtml('places')}

      ${
        visibleItems.length === 0
          ? `
            <div class="tp-empty">
              <p class="tp-empty-title">Chưa có địa điểm gợi ý</p>
              <p class="tp-empty-sub">Dùng Gemini để gợi ý các điểm tham quan, quán ăn bản địa và khung giờ né đông phù hợp.</p>
            </div>
          `
          : `
            <div class="tp-list">
              ${visibleItems
                .map((place) => {
                  const meta = [place.category, place.area, place.bestTime].filter(Boolean);
                  return `
                    <article class="tp-item-row">
                      <div class="tp-item-main">
                        <p class="tp-item-meta">${escapeHtml(meta.join(' · '))}</p>
                        <h4 class="tp-item-title">${escapeHtml(place.name)}</h4>
                        ${place.description ? `<p class="tp-item-detail">${escapeHtml(place.description)}</p>` : ''}
                      </div>
                      <div class="tp-row-actions">
                        <button type="button" data-planner-action="edit-item" data-tab="places" data-item-id="${escapeHtml(place.id)}" class="tp-text-btn">Sửa</button>
                        <button type="button" data-planner-action="delete-item" data-tab="places" data-item-id="${escapeHtml(place.id)}" class="tp-text-btn tp-text-danger">Xóa</button>
                      </div>
                    </article>
                  `;
                })
                .join('')}
            </div>
          `
      }
    </div>
  `;
}

function renderHandbookTabHtml() {
  if (plannerState.isGeneratingPlan) {
    return renderLoadingSkeletonHtml('Google Gemini đang biên soạn cẩm nang thực tế cho điểm đến...');
  }

  const items = plannerState.trip.handbook;

  return `
    <div class="tp-tab-section">
      <div class="tp-section-toolbar">
        <p class="tp-panel-sub">Cẩm nang thực dụng khi đến ${escapeHtml(plannerState.trip.destinationName)}: nhập cảnh, thanh toán, SIM/4G, di chuyển và lưu ý khẩn cấp.</p>
        <button type="button" data-planner-action="open-editor" data-tab="handbook" class="tp-btn-secondary">
          + Thêm mục cẩm nang
        </button>
      </div>

      ${renderItemEditorHtml('handbook')}

      ${
        items.length === 0
          ? `
            <div class="tp-empty">
              <p class="tp-empty-title">Chưa có cẩm nang điểm đến</p>
              <p class="tp-empty-sub">Nhấn "Tạo kế hoạch với Gemini" để nhận cẩm nang 6 hạng mục thiết yếu dành riêng cho du khách Việt Nam.</p>
            </div>
          `
          : `
            <div class="tp-list">
              ${items
                .map(
                  (entry) => `
                    <article class="tp-item-row">
                      <div class="tp-item-main">
                        <p class="tp-item-meta">${escapeHtml(entry.section)}</p>
                        <h4 class="tp-item-title">${escapeHtml(entry.title)}</h4>
                        <p class="tp-item-detail">${escapeHtml(entry.content)}</p>
                      </div>
                      <div class="tp-row-actions">
                        <button type="button" data-planner-action="edit-item" data-tab="handbook" data-item-id="${escapeHtml(entry.id)}" class="tp-text-btn">Sửa</button>
                        <button type="button" data-planner-action="delete-item" data-tab="handbook" data-item-id="${escapeHtml(entry.id)}" class="tp-text-btn tp-text-danger">Xóa</button>
                      </div>
                    </article>
                  `
                )
                .join('')}
            </div>
          `
      }
    </div>
  `;
}

function renderConfirmModalHtml() {
  const modal = plannerState.confirmModal;
  if (!modal) {
    return '';
  }
  return `
    <div class="tp-modal-backdrop" data-modal-backdrop="true" data-planner-action="cancel-confirm" role="presentation">
      <div class="tp-modal" role="alertdialog" aria-modal="true" aria-labelledby="tp-confirm-heading">
        <h3 id="tp-confirm-heading" class="tp-modal-title">${escapeHtml(modal.title)}</h3>
        <p class="tp-modal-desc">${escapeHtml(modal.description)}</p>
        ${
          Array.isArray(modal.details) && modal.details.length > 0
            ? `<ul class="tp-modal-list">${modal.details
                .map((line) => `<li>${escapeHtml(line)}</li>`)
                .join('')}</ul>`
            : ''
        }
        <div class="tp-modal-actions">
          <button type="button" data-planner-action="cancel-confirm" class="tp-btn-secondary">Hủy</button>
          <button
            type="button"
            data-planner-action="execute-confirm"
            class="${modal.danger ? 'tp-btn-danger' : 'tp-btn-primary'}"
          >${escapeHtml(modal.confirmLabel || 'Xác nhận')}</button>
        </div>
      </div>
    </div>
  `;
}

function syncHeaderTripCount() {
  const count = plannerState.savedTrips.length;
  const label = `(${count})`;
  ['header-trip-count', 'mobile-trip-count'].forEach((id) => {
    const badge = document.getElementById(id);
    if (!badge) return;
    badge.textContent = label;
    badge.hidden = count === 0;
  });
}

function renderPlanner() {
  syncHeaderTripCount();
  renderExpensesPage();

  const root = document.getElementById('trip-planner-root');
  if (!root) {
    return;
  }

  if (!plannerState.isOpen) {
    root.innerHTML = '';
    return;
  }

  const trip = plannerState.trip;
  const isCurrentSavedOnSheet = plannerState.savedTrips.some((t) => t.tripId === trip.tripId);
  const daysCount = trip.startDate ? countDays(trip.startDate, trip.endDate || trip.startDate) : 0;
  const dateRange = trip.startDate
    ? `${formatViDate(trip.startDate)}${trip.endDate && trip.endDate !== trip.startDate ? ` – ${formatViDate(trip.endDate)}` : ''}${daysCount > 0 ? ` (${daysCount} ngày)` : ''}`
    : 'Chưa chọn ngày đi';
  const costSummary =
    Array.isArray(trip.costs) && trip.costs.length > 0
      ? computeCostSummary(trip.costs, getEffectiveTravelerCount())
      : null;

  const primaryMetaParts = [trip.destinationName, dateRange].filter(Boolean);
  const secondaryMetaParts = [trip.travelers, trip.budgetLevel].filter(Boolean);
  const estimatedCostLabel =
    costSummary && costSummary.grandTotal > 0 ? `Dự kiến ${formatVnd(costSummary.grandTotal)}` : '';

  const compactDateRange = trip.startDate
    ? `${formatShortViDate(trip.startDate)}${trip.endDate && trip.endDate !== trip.startDate ? `–${formatShortViDate(trip.endDate)}` : ''}${daysCount > 0 ? ` (${daysCount}N)` : ''}`
    : 'Chưa chọn ngày';
  const compactMetaParts = [trip.destinationName, compactDateRange].filter(Boolean);
  const compactCostLabel =
    costSummary && costSummary.grandTotal > 0 ? formatVnd(costSummary.grandTotal) : '';

  const showCalendarQuickStart =
    plannerState.savedTrips.length === 0 && !hasTripContent(trip) && !trip.startDate;

  const tabs = [
    { id: 'wallet', label: `Ví giấy tờ (${trip.wallet.length})` },
    { id: 'itinerary', label: `Lịch trình (${trip.itinerary.length})` },
    { id: 'costs', label: `Chi phí (${(trip.costs || []).length})` },
    { id: 'places', label: `Địa điểm (${trip.places.length})` },
    { id: 'handbook', label: `Cẩm nang (${trip.handbook.length})` },
  ];

  let tabContentHtml = '';
  if (plannerState.activeTab === 'wallet') {
    tabContentHtml = renderWalletTabHtml();
  } else if (plannerState.activeTab === 'itinerary') {
    tabContentHtml = renderItineraryTabHtml();
  } else if (plannerState.activeTab === 'costs') {
    tabContentHtml = renderCostsTabHtml();
  } else if (plannerState.activeTab === 'places') {
    tabContentHtml = renderPlacesTabHtml();
  } else {
    tabContentHtml = renderHandbookTabHtml();
  }

  root.innerHTML = `
    <div class="tp-page-shell" data-mobile-screen="${plannerState.mobileScreen}">
      ${renderSheetBarHtml()}

      ${
        plannerState.notice
          ? `
            <div id="tp-notice-banner" class="tp-notice tp-notice-${plannerState.notice.type}" role="status" aria-live="polite">
              <span>${escapeHtml(plannerState.notice.message)}</span>
              <button type="button" data-planner-action="dismiss-notice" class="tp-text-btn" aria-label="Đóng thông báo">Đóng</button>
            </div>
          `
          : ''
      }

      <div class="tp-page-grid">
        ${renderTripSidebarHtml()}

        <div class="tp-detail-col">
          <div class="tp-detail-sticky-head">
            ${renderMobileBackBarHtml(isCurrentSavedOnSheet, {
              title: trip.title ? appendTripYear(trip.title, trip) : 'Lập kế hoạch chuyến đi',
              metaText: compactMetaParts.join(' · '),
              costText: compactCostLabel,
            })}

            <section class="tp-detail-header" aria-labelledby="tp-drawer-heading">
              <div class="tp-detail-info">
                <h2 id="tp-drawer-heading" class="tp-title">
                  <span class="tp-trip-flag tp-trip-flag-lg" aria-hidden="true">${getTripFlagSvg(trip)}</span>
                  <span class="tp-title-text">${escapeHtml(trip.title ? appendTripYear(trip.title, trip) : 'Lập kế hoạch chuyến đi')}</span>
                </h2>
                <p class="tp-meta">${escapeHtml(primaryMetaParts.join(' · '))}</p>
                ${
                  secondaryMetaParts.length > 0 || estimatedCostLabel
                    ? `<p class="tp-meta-sub">${escapeHtml(secondaryMetaParts.join(' · '))}${
                        secondaryMetaParts.length > 0 && estimatedCostLabel ? ' · ' : ''
                      }${estimatedCostLabel ? `<span class="tp-meta-cost">${escapeHtml(estimatedCostLabel)}</span>` : ''}</p>`
                    : ''
                }
                <p class="tp-meta-compact">${escapeHtml(compactMetaParts.join(' · '))}${
                  compactMetaParts.length > 0 && compactCostLabel ? ' · ' : ''
                }${compactCostLabel ? `<span class="tp-meta-cost">${escapeHtml(compactCostLabel)}</span>` : ''}</p>
              </div>
              <div class="tp-detail-actions">
                <button
                  type="button"
                  data-planner-action="toggle-setup-form"
                  class="tp-btn-secondary"
                >
                  <span class="tp-label-desktop">${plannerState.showSetupForm ? 'Thu gọn form Gemini' : 'Tùy chỉnh & Tạo bằng Gemini'}</span>
                  <span class="tp-label-mobile">${plannerState.showSetupForm ? 'Thu gọn Gemini' : 'Tùy chỉnh & Gemini'}</span>
                </button>
                ${
                  isCurrentSavedOnSheet
                    ? `<button
                        type="button"
                        data-planner-action="prompt-delete-trip"
                        class="tp-btn-danger-ghost"
                        aria-label="Xóa chuyến đi này"
                        ${plannerState.sheet.isBusy || plannerState.authLoading ? 'disabled' : ''}
                      >
                        <span class="tp-label-desktop">Xóa chuyến</span>
                        <span class="tp-label-mobile">Xóa</span>
                      </button>`
                    : ''
                }
              </div>
            </section>

            <div class="tp-tabs-shell" id="tp-tabs-shell">
              <div class="tp-tabs-viewport">
                <div class="tp-tabs-edge tp-tabs-edge-left">
                  <button
                    type="button"
                    data-planner-action="scroll-tabs"
                    data-direction="left"
                    class="tp-tabs-scroll-btn"
                    aria-label="Kéo sang trái xem các mục trước"
                  >
                    <svg fill="none" viewBox="0 0 24 24" stroke="currentColor" stroke-width="2.4" aria-hidden="true">
                      <path stroke-linecap="round" stroke-linejoin="round" d="M15.75 19.5L8.25 12l7.5-7.5" />
                    </svg>
                  </button>
                </div>

                <div class="tp-tabs" id="tp-tabs-strip" role="tablist" aria-label="Các phân khu kế hoạch">
                  ${tabs
                    .map(
                      (t) => `
                        <button
                          type="button"
                          role="tab"
                          aria-selected="${plannerState.activeTab === t.id ? 'true' : 'false'}"
                          data-planner-action="switch-tab"
                          data-tab="${t.id}"
                          class="tp-tab-btn ${plannerState.activeTab === t.id ? 'is-active' : ''}"
                        >${escapeHtml(t.label)}</button>
                      `
                    )
                    .join('')}
                </div>

                <div class="tp-tabs-edge tp-tabs-edge-right">
                  <button
                    type="button"
                    data-planner-action="scroll-tabs"
                    data-direction="right"
                    class="tp-tabs-scroll-btn"
                    aria-label="Kéo sang phải xem thêm Địa điểm và Cẩm nang"
                  >
                    <svg fill="none" viewBox="0 0 24 24" stroke="currentColor" stroke-width="2.4" aria-hidden="true">
                      <path stroke-linecap="round" stroke-linejoin="round" d="M8.25 4.5l7.5 7.5-7.5 7.5" />
                    </svg>
                  </button>
                </div>
              </div>
              <div class="tp-tabs-progress" aria-hidden="true">
                <div class="tp-tabs-progress-thumb" id="tp-tabs-progress-thumb"></div>
              </div>
            </div>
          </div>

          ${
            showCalendarQuickStart
              ? `
                <section class="tp-empty-banner" aria-label="Gợi ý bắt đầu từ Lịch né đông">
                  <div>
                    <p class="tp-empty-banner-title">Chưa chọn ngày cho chuyến đi?</p>
                    <p class="tp-empty-banner-sub">Bạn có thể nhập trực tiếp ngày đi ở khung Gemini bên dưới hoặc chọn khoảng ngày tránh cao điểm từ trang Lịch né đông.</p>
                  </div>
                  <button type="button" data-planner-action="go-calendar" class="tp-btn-secondary">
                    Mở Lịch né đông →
                  </button>
                </section>
              `
              : ''
          }

          ${renderSetupFormHtml()}

          <section class="tp-workspace" aria-label="Nội dung kế hoạch chuyến đi">
            <div class="tp-tab-panel">
              ${tabContentHtml}
            </div>
          </section>
        </div>
      </div>

      ${renderConfirmModalHtml()}
    </div>
  `;

  initTabStripScrollControls();
  initDayNavScrollControls();
}

let savedTabsScrollLeft = 0;
let shouldCenterActiveTab = false;
let savedDayNavScrollLeft = 0;
let shouldCenterActiveDay = false;

function syncTabStripScrollState() {
  const shell = document.getElementById('tp-tabs-shell');
  const strip = document.getElementById('tp-tabs-strip');
  const thumb = document.getElementById('tp-tabs-progress-thumb');
  if (!shell || !strip) return;

  const scrollWidth = strip.scrollWidth;
  const clientWidth = strip.clientWidth;
  const maxScroll = Math.max(0, scrollWidth - clientWidth);
  const hasOverflow = maxScroll > 4;
  const scrollLeft = strip.scrollLeft;

  savedTabsScrollLeft = scrollLeft;

  shell.classList.toggle('has-overflow', hasOverflow);
  shell.classList.toggle('can-scroll-left', hasOverflow && scrollLeft > 4);
  shell.classList.toggle('can-scroll-right', hasOverflow && scrollLeft < maxScroll - 4);

  if (thumb && hasOverflow && scrollWidth > 0) {
    const visibleRatio = Math.min(1, Math.max(0.22, clientWidth / scrollWidth));
    const widthPct = visibleRatio * 100;
    const progress = maxScroll > 0 ? scrollLeft / maxScroll : 0;
    const travelPct = ((100 - widthPct) / widthPct) * 100 * progress;
    thumb.style.width = `${widthPct.toFixed(1)}%`;
    thumb.style.transform = `translateX(${travelPct.toFixed(1)}%)`;
  }
}

function initTabStripScrollControls() {
  const strip = document.getElementById('tp-tabs-strip');
  if (!strip) return;

  if (savedTabsScrollLeft > 0) {
    strip.scrollLeft = savedTabsScrollLeft;
  }

  if (shouldCenterActiveTab) {
    shouldCenterActiveTab = false;
    const activeBtn = strip.querySelector('.tp-tab-btn.is-active');
    if (activeBtn && typeof activeBtn.scrollIntoView === 'function') {
      activeBtn.scrollIntoView({ behavior: 'smooth', inline: 'center', block: 'nearest' });
    }
  }

  strip.addEventListener('scroll', syncTabStripScrollState, { passive: true });
  requestAnimationFrame(syncTabStripScrollState);
}

function syncDayNavScrollState() {
  const shell = document.getElementById('tp-tl-day-shell');
  const nav = document.getElementById('tp-tl-day-nav');
  if (!shell || !nav) return;

  const maxScroll = Math.max(0, nav.scrollWidth - nav.clientWidth);
  const hasOverflow = maxScroll > 4;
  const scrollLeft = nav.scrollLeft;

  savedDayNavScrollLeft = scrollLeft;

  shell.classList.toggle('can-scroll-left', hasOverflow && scrollLeft > 4);
  shell.classList.toggle('can-scroll-right', hasOverflow && scrollLeft < maxScroll - 4);
}

function initDayNavScrollControls() {
  const nav = document.getElementById('tp-tl-day-nav');
  if (!nav) return;

  if (savedDayNavScrollLeft > 0) {
    nav.scrollLeft = savedDayNavScrollLeft;
  }

  if (shouldCenterActiveDay) {
    shouldCenterActiveDay = false;
    const activeBtn = nav.querySelector('.tp-tl-day-btn.is-active');
    if (activeBtn && typeof activeBtn.scrollIntoView === 'function') {
      activeBtn.scrollIntoView({ behavior: 'smooth', inline: 'center', block: 'nearest' });
    }
  }

  nav.addEventListener('scroll', syncDayNavScrollState, { passive: true });
  requestAnimationFrame(syncDayNavScrollState);
}

// --- Page Lifecycle & Trip Selection Public API ---
function applyPlannerContext(context = null) {
  const bridgeContext = window.LichNeDongBridge?.getTripContext?.() || {};
  const merged = context ? { ...bridgeContext, ...context } : { ...bridgeContext };
  const hasExplicitDates = Boolean(context && merged.startDate);

  const existingMatch =
    hasExplicitDates && plannerState.savedTrips.length > 0
      ? plannerState.savedTrips.find(
          (t) =>
            t.destinationId === merged.destinationId &&
            t.startDate === merged.startDate &&
            t.endDate === (merged.endDate || merged.startDate)
        )
      : null;

  if (existingMatch) {
    plannerState.trip = {
      ...cloneTrip(existingMatch),
      originAirport: merged.originAirport || existingMatch.originAirport,
      destinationAirport: merged.destinationAirport || existingMatch.destinationAirport,
      holidayContext: merged.holidayVerdictLabel || existingMatch.holidayContext,
    };
    plannerState.isDirty = false;
    plannerState.showSetupForm = plannerState.trip.itinerary.length === 0;
  } else if (!hasExplicitDates) {
    if (hasTripContent(plannerState.trip) || plannerState.isDirty) {
      plannerState.showSetupForm = plannerState.trip.itinerary.length === 0;
    } else if (plannerState.savedTrips.length > 0) {
      plannerState.trip = cloneTrip(plannerState.savedTrips[0]);
      plannerState.isDirty = false;
      plannerState.showSetupForm = plannerState.trip.itinerary.length === 0;
    } else {
      plannerState.trip = createEmptyTrip(merged);
      plannerState.isDirty = false;
      plannerState.showSetupForm = true;
    }
  } else {
    const sameActiveContext =
      plannerState.trip.destinationId === merged.destinationId &&
      plannerState.trip.startDate === (merged.startDate || '') &&
      plannerState.trip.endDate === (merged.endDate || merged.startDate || '');

    if (!sameActiveContext) {
      plannerState.trip = createEmptyTrip(merged);
      plannerState.isDirty = false;
      plannerState.showSetupForm = true;
    } else if (merged.originAirport || merged.destinationAirport) {
      plannerState.trip.originAirport = merged.originAirport || plannerState.trip.originAirport;
      plannerState.trip.destinationAirport = merged.destinationAirport || plannerState.trip.destinationAirport;
    }
  }
}

function isMobilePlansViewport() {
  return typeof window !== 'undefined' && window.matchMedia('(max-width: 1024px)').matches;
}

function setMobileScreen(screen, options = {}) {
  const nextScreen = screen === 'detail' ? 'detail' : 'list';
  plannerState.mobileScreen = nextScreen;

  const { syncHash = true, replaceHistory = false } = options;
  if (
    syncHash &&
    isMobilePlansViewport() &&
    window.LichNeDongBridge?.getActivePage?.() === 'plans'
  ) {
    const targetHash = nextScreen === 'detail' ? '#/ke-hoach/chi-tiet' : '#/ke-hoach';
    if (window.location.hash !== targetHash) {
      const nextUrl = `${window.location.pathname}${window.location.search}${targetHash}`;
      if (replaceHistory) {
        window.history.replaceState(null, '', nextUrl);
      } else {
        window.history.pushState(null, '', nextUrl);
      }
    }
  }
}

function showPlansPage(context = null) {
  applyPlannerContext(context);
  plannerState.isOpen = true;
  plannerState.editor = null;
  plannerState.itineraryDayFilter = 'all';
  plannerState.costFilter = 'all';
  plannerState.costHeadcount = null;

  const currentHash = String(window.location.hash || '').toLowerCase();
  const hasExplicitDates = Boolean(context && context.startDate);
  if (hasExplicitDates) {
    setMobileScreen('detail', { syncHash: true, replaceHistory: false });
  } else if (currentHash.startsWith('#/ke-hoach/chi-tiet')) {
    plannerState.mobileScreen = 'detail';
  } else {
    plannerState.mobileScreen = 'list';
  }

  renderPlanner();
  initFirebaseAuth();
}

function hidePlansPage() {
  plannerState.isOpen = false;
  plannerState.confirmModal = null;
  renderPlanner();
}

function startNewTrip() {
  const bridgeCtx = window.LichNeDongBridge?.getTripContext?.() || {};
  plannerState.trip = createEmptyTrip(bridgeCtx);
  plannerState.isDirty = false;
  plannerState.showSetupForm = true;
  plannerState.editor = null;
  plannerState.notice = null;
  plannerState.itineraryDayFilter = 'all';
  plannerState.costFilter = 'all';
  plannerState.costHeadcount = null;
  plannerState.isOpen = true;
  persistWorkspaceCache();
  if (window.LichNeDongBridge?.getActivePage?.() !== 'plans') {
    window.LichNeDongBridge?.navigateToPage?.('plans');
  }
  setMobileScreen('detail', { syncHash: true, replaceHistory: false });
  renderPlanner();
  window.scrollTo({ top: 0, behavior: 'auto' });
}

function selectSavedTripById(tripId) {
  if (!tripId) {
    return;
  }

  const isSameTrip = tripId === plannerState.trip.tripId;
  if (!isSameTrip) {
    const found = plannerState.savedTrips.find((t) => t.tripId === tripId);
    if (!found) {
      return;
    }
    plannerState.trip = cloneTrip(found);
    plannerState.isDirty = false;
    plannerState.showSetupForm = plannerState.trip.itinerary.length === 0;
    plannerState.editor = null;
    plannerState.notice = null;
    plannerState.itineraryDayFilter = 'all';
    plannerState.costFilter = 'all';
    plannerState.costHeadcount = null;
    persistWorkspaceCache();
  } else if (!isMobilePlansViewport() || plannerState.mobileScreen === 'detail') {
    return;
  }

  if (isMobilePlansViewport()) {
    setMobileScreen('detail', { syncHash: true, replaceHistory: false });
    renderPlanner();
    window.scrollTo({ top: 0, behavior: 'auto' });
  } else {
    renderPlanner();
  }
}

function openPlanner(context = {}) {
  if (window.LichNeDongBridge?.navigateToPage && window.LichNeDongBridge?.getActivePage?.() !== 'plans') {
    window.LichNeDongBridge.navigateToPage('plans', { plannerContext: context });
    return;
  }
  showPlansPage(context);
}

function closePlanner() {
  if (window.LichNeDongBridge?.navigateToPage && window.LichNeDongBridge?.getActivePage?.() === 'plans') {
    window.LichNeDongBridge.navigateToPage('calendar');
    return;
  }
  hidePlansPage();
}

// --- Event Listeners on #trip-planner-root ---
function setupEventListeners() {
  const root = document.getElementById('trip-planner-root');
  if (!root) return;

  root.addEventListener('click', (event) => {
    const target = event.target.closest('[data-planner-action]');
    if (!target || target.disabled) return;

    const action = target.getAttribute('data-planner-action');
    switch (action) {
      case 'close-planner':
      case 'go-calendar': {
        closePlanner();
        break;
      }
      case 'mobile-back-to-list': {
        setMobileScreen('list', { syncHash: true, replaceHistory: true });
        renderPlanner();
        window.scrollTo({ top: 0, behavior: 'auto' });
        break;
      }
      case 'new-trip': {
        startNewTrip();
        break;
      }
      case 'select-saved-trip': {
        const tripId = target.getAttribute('data-trip-id');
        if (tripId) {
          selectSavedTripById(tripId);
        }
        break;
      }
      case 'cancel-confirm': {
        if (target.hasAttribute('data-modal-backdrop') && event.target !== target) {
          break;
        }
        plannerState.confirmModal = null;
        renderPlanner();
        break;
      }
      case 'execute-confirm': {
        const fn = plannerState.confirmModal?.onConfirm;
        if (typeof fn === 'function') {
          fn();
        }
        break;
      }
      case 'dismiss-notice': {
        clearNoticeTimer();
        plannerState.notice = null;
        renderPlanner();
        break;
      }
      case 'google-signin': {
        handleGoogleSignIn();
        break;
      }
      case 'google-signout': {
        handleGoogleSignOut();
        break;
      }
      case 'prompt-create-sheet': {
        promptCreateSpreadsheet();
        break;
      }
      case 'copy-sync-link': {
        if (!plannerState.sheet.id) {
          break;
        }
        const syncUrl = `${window.location.origin}${window.location.pathname}?sheetId=${encodeURIComponent(
          plannerState.sheet.id
        )}`;
        copyTextWithFallback(syncUrl).then((copied) => {
          if (copied) {
            setNotice(
              'success',
              'Đã sao chép đường dẫn đồng bộ sang thiết bị khác! Mở đường dẫn này trên iPhone Safari để tự động liên kết đúng file Google Sheet này.'
            );
          } else {
            setNotice('info', `Đường dẫn đồng bộ sang máy khác: ${syncUrl}`);
          }
        });
        break;
      }
      case 'toggle-sheet-bar': {
        plannerState.sheet.isExpanded = !plannerState.sheet.isExpanded;
        renderPlanner();
        break;
      }
      case 'open-sheet-setup': {
        plannerState.sheet.id = '';
        plannerState.sheet.isExpanded = false;
        plannerState.sheet.needsCreationPrompt = true;
        plannerState.notice = null;
        renderPlanner();
        break;
      }
      case 'link-existing-sheet': {
        const parsedId = extractSpreadsheetId(plannerState.sheet.linkInput);
        if (!parsedId) {
          setNotice('error', 'Vui lòng dán đường dẫn Google Sheets hợp lệ (hoặc ID bảng tính).');
          break;
        }
        (async () => {
          if (!cachedAccessToken) {
            const ok = await refreshSheetsTokenInteractive();
            if (!ok) return;
          }
          await connectAndLoadSpreadsheet(parsedId);
        })();
        break;
      }
      case 'prompt-reload-sheet': {
        promptReloadFromSheet();
        break;
      }
      case 'prompt-save-sheet': {
        promptSaveToSheet();
        break;
      }
      case 'prompt-delete-trip': {
        promptDeleteCurrentTripFromSheet();
        break;
      }
      case 'toggle-setup-form': {
        plannerState.showSetupForm = !plannerState.showSetupForm;
        renderPlanner();
        break;
      }
      case 'generate-plan-api': {
        handleGeneratePlanViaApi();
        break;
      }
      case 'toggle-manual-plan-mode': {
        plannerState.showManualPlanMode = !plannerState.showManualPlanMode;
        renderPlanner();
        break;
      }
      case 'copy-plan-prompt': {
        handleCopyPlanPrompt(event);
        break;
      }
      case 'toggle-plan-prompt-preview': {
        plannerState.showPlanPromptPreview = !plannerState.showPlanPromptPreview;
        renderPlanner();
        break;
      }
      case 'import-plan-json': {
        handleImportPlanJson();
        break;
      }
      case 'clear-plan-json': {
        plannerState.planJsonInput = '';
        renderPlanner();
        break;
      }
      case 'focus-plan-setup': {
        plannerState.showSetupForm = true;
        plannerState.showManualPlanMode = true;
        handleCopyPlanPrompt(event);
        break;
      }
      case 'extract-wallet-api': {
        handleExtractWalletViaApi();
        break;
      }
      case 'toggle-wallet-extractor': {
        const currentlyOpen = isWalletExtractorExpanded();
        plannerState.walletExtractorTripId = String(plannerState.trip.id || '');
        plannerState.showWalletExtractor = !currentlyOpen;
        renderPlanner();
        break;
      }
      case 'toggle-manual-wallet-mode': {
        plannerState.showManualWalletMode = !plannerState.showManualWalletMode;
        renderPlanner();
        break;
      }
      case 'copy-wallet-prompt': {
        handleCopyWalletPrompt(event);
        break;
      }
      case 'import-wallet-json': {
        handleImportWalletJson();
        break;
      }
      case 'scroll-tabs': {
        const strip = document.getElementById('tp-tabs-strip');
        if (strip) {
          const dir = target.getAttribute('data-direction') === 'left' ? -1 : 1;
          const step = Math.max(150, Math.round(strip.clientWidth * 0.65));
          strip.scrollBy({ left: dir * step, behavior: 'smooth' });
        }
        break;
      }
      case 'switch-tab': {
        const nextTab = target.getAttribute('data-tab');
        if (nextTab) {
          plannerState.activeTab = nextTab;
          plannerState.editor = null;
          shouldCenterActiveTab = true;
          renderPlanner();
        }
        break;
      }
      case 'set-itinerary-day': {
        plannerState.itineraryDayFilter = target.getAttribute('data-day') || 'all';
        shouldCenterActiveDay = true;
        renderPlanner();
        break;
      }
      case 'step-itinerary-day': {
        const delta = Number.parseInt(target.getAttribute('data-step'), 10) || 0;
        const uniqueDays = Array.from(
          new Set(
            (plannerState.trip.itinerary || []).map((item) => Number(item.dayNumber) || 1)
          )
        ).sort((a, b) => a - b);
        const order = ['all', ...uniqueDays.map(String)];
        const currentKey = order.includes(String(plannerState.itineraryDayFilter))
          ? String(plannerState.itineraryDayFilter)
          : 'all';
        const curIdx = order.indexOf(currentKey);
        const nextIdx = Math.min(order.length - 1, Math.max(0, curIdx + delta));
        if (nextIdx !== curIdx) {
          plannerState.itineraryDayFilter = order[nextIdx];
          shouldCenterActiveDay = true;
          renderPlanner();
        }
        break;
      }
      case 'set-place-filter': {
        plannerState.placeFilter = target.getAttribute('data-filter') || 'all';
        renderPlanner();
        break;
      }
      case 'set-cost-filter': {
        plannerState.costFilter = target.getAttribute('data-filter') || 'all';
        renderPlanner();
        break;
      }
      case 'step-cost-headcount': {
        const delta = Number.parseInt(target.getAttribute('data-delta'), 10) || 0;
        const current = getEffectiveTravelerCount();
        const next = Math.min(20, Math.max(1, current + delta));
        if (next !== current || plannerState.trip.travelers !== `${next} người`) {
          plannerState.costHeadcount = next;
          plannerState.trip.travelers = `${next} người`;
          plannerState.isDirty = true;
          persistWorkspaceCache();
          renderPlanner();
        }
        break;
      }
      case 'import-costs-from-itinerary': {
        handleImportCostsFromItinerary();
        break;
      }
      case 'open-editor': {
        const tab = target.getAttribute('data-tab');
        if (tab) {
          openItemEditor(tab, null);
        }
        break;
      }
      case 'edit-item': {
        const tab = target.getAttribute('data-tab');
        const itemId = target.getAttribute('data-item-id');
        if (tab && itemId) {
          openItemEditor(tab, itemId);
        }
        break;
      }
      case 'cancel-editor': {
        plannerState.editor = null;
        renderPlanner();
        break;
      }
      case 'save-editor': {
        saveItemEditor();
        break;
      }
      case 'delete-item': {
        const tab = target.getAttribute('data-tab');
        const itemId = target.getAttribute('data-item-id');
        if (tab && itemId) {
          deleteItem(tab, itemId);
        }
        break;
      }
      case 'copy-code': {
        const code = target.getAttribute('data-code') || '';
        const itemId = target.getAttribute('data-item-id') || '';
        if (code && navigator.clipboard) {
          navigator.clipboard.writeText(code).then(() => {
            plannerState.copiedCodeId = itemId;
            renderPlanner();
            setTimeout(() => {
              if (plannerState.copiedCodeId === itemId) {
                plannerState.copiedCodeId = '';
                renderPlanner();
              }
            }, 1500);
          }).catch(() => {});
        }
        break;
      }
    }
  });

  root.addEventListener('input', (event) => {
    const el = event.target;
    const tripField = el.getAttribute('data-trip-field');
    if (tripField) {
      plannerState.trip[tripField] = el.value;
      plannerState.isDirty = true;
      scheduleWorkspaceCacheSave();
      if (tripField === 'title') {
        const displayTitle = el.value ? appendTripYear(el.value, plannerState.trip) : 'Lập kế hoạch chuyến đi';
        const headingText = root.querySelector('#tp-drawer-heading .tp-title-text');
        if (headingText) headingText.textContent = displayTitle;
        const mobileTitleText = root.querySelector('.tp-mobile-bar-title-text');
        if (mobileTitleText) mobileTitleText.textContent = displayTitle;
      }
      if (tripField === 'title' || tripField === 'destinationName' || tripField === 'city') {
        const nextFlagSvg = getTripFlagSvg(plannerState.trip);
        root.querySelectorAll('#tp-drawer-heading .tp-trip-flag, .tp-mobile-bar-title .tp-trip-flag').forEach((flagEl) => {
          flagEl.innerHTML = nextFlagSvg;
        });
      }
      return;
    }

    const editorField = el.getAttribute('data-editor-field');
    if (editorField && plannerState.editor) {
      plannerState.editor.draft[editorField] = el.value;
      return;
    }

    const plannerInput = el.getAttribute('data-planner-input');
    if (plannerInput === 'extract-text') {
      plannerState.extractInputText = el.value;
    } else if (plannerInput === 'wallet-json') {
      plannerState.walletJsonInput = el.value;
    } else if (plannerInput === 'plan-json') {
      plannerState.planJsonInput = el.value;
    } else if (plannerInput === 'sheet-link') {
      plannerState.sheet.linkInput = el.value;
    }
  });

  root.addEventListener('change', (event) => {
    const el = event.target;
    const selectAction = el.getAttribute('data-planner-select');
    if (selectAction === 'itinerary-day') {
      plannerState.itineraryDayFilter = el.value || 'all';
      shouldCenterActiveDay = true;
      renderPlanner();
      return;
    }

    if (selectAction === 'switch-trip') {
      const val = el.value;
      if (val === '__NEW__') {
        const bridgeCtx = window.LichNeDongBridge?.getTripContext?.() || {};
        plannerState.trip = createEmptyTrip(bridgeCtx);
        plannerState.isDirty = false;
        plannerState.showSetupForm = true;
        plannerState.editor = null;
        plannerState.itineraryDayFilter = 'all';
        savedDayNavScrollLeft = 0;
        plannerState.costFilter = 'all';
        plannerState.costHeadcount = null;
        persistWorkspaceCache();
        renderPlanner();
      } else {
        const found = plannerState.savedTrips.find((t) => t.tripId === val);
        if (found) {
          plannerState.trip = cloneTrip(found);
          plannerState.isDirty = false;
          plannerState.showSetupForm = plannerState.trip.itinerary.length === 0;
          plannerState.editor = null;
          plannerState.itineraryDayFilter = 'all';
          savedDayNavScrollLeft = 0;
          plannerState.costFilter = 'all';
          plannerState.costHeadcount = null;
          persistWorkspaceCache();
          renderPlanner();
        }
      }
      return;
    }

    const tripField = el.getAttribute('data-trip-field');
    if (tripField) {
      plannerState.trip[tripField] = el.value;
      if (tripField === 'startDate' && plannerState.trip.endDate && plannerState.trip.endDate < el.value) {
        plannerState.trip.endDate = el.value;
      }
      if (tripField === 'travelers') {
        plannerState.costHeadcount = null;
      }
      plannerState.isDirty = true;
      persistWorkspaceCache();
      renderPlanner();
      return;
    }

    const editorField = el.getAttribute('data-editor-field');
    if (editorField && plannerState.editor) {
      plannerState.editor.draft[editorField] = el.value;
    }
  });

  document.addEventListener('keydown', (event) => {
    if (event.key !== 'Escape') {
      return;
    }
    if (!plannerState.isOpen && !plannerState.expenses.isOpen) {
      return;
    }
    if (plannerState.confirmModal) {
      event.preventDefault();
      plannerState.confirmModal = null;
      renderPlanner();
      return;
    }
    if (plannerState.expenses.isOpen && plannerState.expenses.modal) {
      event.preventDefault();
      plannerState.expenses.modal = null;
      renderExpensesPage();
    }
  });

  const syncMobileScreenFromHash = () => {
    if (!plannerState.isOpen || window.LichNeDongBridge?.getActivePage?.() !== 'plans') {
      return;
    }
    const hash = String(window.location.hash || '').toLowerCase();
    const expectedScreen = hash.startsWith('#/ke-hoach/chi-tiet') ? 'detail' : 'list';
    if (plannerState.mobileScreen !== expectedScreen) {
      plannerState.mobileScreen = expectedScreen;
      renderPlanner();
      window.scrollTo({ top: 0, behavior: 'auto' });
    }
  };

  window.addEventListener('popstate', syncMobileScreenFromHash);
  window.addEventListener('hashchange', syncMobileScreenFromHash);
  window.addEventListener('resize', syncTabStripScrollState, { passive: true });
  window.addEventListener('resize', syncDayNavScrollState, { passive: true });

  setupExpenseEventListeners();
}

// =========================================================================
// TAB 3: CHI TIÊU THỰC TẾ & NGÂN SÁCH THEO CHUYẾN ĐI
// =========================================================================

function getSelectedExpenseTrip() {
  const trips = plannerState.savedTrips || [];
  if (trips.length === 0) {
    return null;
  }
  const byId = trips.find((t) => t.tripId === plannerState.expenses.selectedTripId);
  if (byId) {
    return byId;
  }
  const activeMatch = trips.find((t) => t.tripId === plannerState.trip?.tripId);
  const chosen = activeMatch || trips[0];
  plannerState.expenses.selectedTripId = chosen.tripId;
  return chosen;
}

function getPlannedCostTotalForTrip(trip) {
  if (!trip || !Array.isArray(trip.costs) || trip.costs.length === 0) {
    return 0;
  }
  const summary = computeCostSummary(trip.costs, inferTravelerCount(trip.travelers));
  return summary.grandTotal || 0;
}

function getDefaultExpenseDateForTrip(trip) {
  const today = getTodayIsoDate();
  if (trip?.startDate) {
    const end = trip.endDate || trip.startDate;
    if (today >= trip.startDate && today <= end) {
      return today;
    }
    return trip.startDate;
  }
  return today;
}

function getResolvedFxRate(currencyCode, trip = null) {
  const meta = getCurrencyMeta(currencyCode);
  if (meta.code === 'VND') {
    return { rate: 1, source: 'fixed' };
  }
  const cached = plannerState.expenses.fxCache[meta.code];
  if (cached && cached.rate > 0) {
    return { rate: cached.rate, source: cached.source || 'live' };
  }
  if (trip && trip.budgetCurrency === meta.code && parseDecimalAmount(trip.budgetExchangeRate) > 0) {
    return { rate: parseDecimalAmount(trip.budgetExchangeRate), source: 'saved' };
  }
  return { rate: meta.fallbackRate, source: 'fallback' };
}

async function fetchLiveExchangeRate(currencyCode, options = {}) {
  const meta = getCurrencyMeta(currencyCode);
  if (meta.code === 'VND') {
    return { rate: 1, source: 'fixed' };
  }
  const { force = false } = options;
  const cached = plannerState.expenses.fxCache[meta.code];
  if (!force && cached && cached.source === 'live') {
    return cached;
  }

  try {
    const resp = await fetch(`/api/exchange-rate?from=${encodeURIComponent(meta.code)}&to=VND`);
    if (resp.ok) {
      const data = await resp.json();
      const rate = parseDecimalAmount(data?.rate);
      if (rate > 0) {
        const entry = {
          rate,
          source: data.source || 'live',
          updatedAt: data.updatedAt || new Date().toISOString(),
        };
        plannerState.expenses.fxCache[meta.code] = entry;
        return entry;
      }
    }
  } catch (err) {
    console.warn('Exchange rate fetch error:', err);
  }
  return { rate: meta.fallbackRate, source: 'fallback' };
}

function syncModalRateFromLiveApi(currencyCode, force = false) {
  const code = getCurrencyMeta(currencyCode).code;
  if (code === 'VND') return;

  if (plannerState.expenses.modal && plannerState.expenses.modal.currency === code) {
    plannerState.expenses.modal.rateLoading = true;
    const statusEl = document.getElementById('exp-fx-status-text');
    if (statusEl) statusEl.textContent = `Đang lấy tỷ giá ${code}/VNĐ...`;
  }

  fetchLiveExchangeRate(code, { force }).then((res) => {
    const modal = plannerState.expenses.modal;
    if (modal && modal.currency === code) {
      modal.rateLoading = false;
      modal.rateSource = res.source;
      // Only overwrite if user hasn't manually edited or if explicitly refreshing
      if (force || !modal.userEditedRate) {
        modal.exchangeRate = String(res.rate);
        const rateInput = document.getElementById('exp-fx-rate-input');
        if (rateInput && document.activeElement !== rateInput) {
          rateInput.value = modal.exchangeRate;
        }
      }
      const statusEl = document.getElementById('exp-fx-status-text');
      if (statusEl) {
        statusEl.textContent =
          res.source === 'live'
            ? `Tỷ giá tự động trực tuyến (${code} → VNĐ)`
            : `Tỷ giá tham khảo (${code} → VNĐ)`;
      }
      updateExpenseModalLivePreview();
    }

    if (plannerState.expenses.showBudgetEditor && plannerState.expenses.budgetDraft.currency === code) {
      if (force || !plannerState.expenses.budgetDraft.exchangeRate) {
        plannerState.expenses.budgetDraft.exchangeRate = String(res.rate);
        const budgetRateEl = document.getElementById('exp-budget-rate-input');
        if (budgetRateEl && document.activeElement !== budgetRateEl) {
          budgetRateEl.value = String(res.rate);
        }
      }
    }
  });
}

function updateExpenseModalLivePreview() {
  const modal = plannerState.expenses.modal;
  if (!modal) return;
  const vnd = computeConvertedVnd(modal.amountOriginal, modal.currency, modal.exchangeRate);
  const previewEl = document.getElementById('exp-converted-vnd');
  if (previewEl) {
    previewEl.textContent = `${VND_FORMATTER.format(vnd)} đ`;
  }
}

function openBudgetEditorForSelectedTrip() {
  const trip = getSelectedExpenseTrip();
  if (!trip) return;
  const currency = trip.budgetCurrency || getDefaultCurrencyForDestination(trip.destinationId, trip.destinationName);
  const resolved = getResolvedFxRate(currency, trip);
  plannerState.expenses.showBudgetEditor = true;
  plannerState.expenses.budgetDraft = {
    budgetVnd: trip.budgetVnd > 0 ? String(trip.budgetVnd) : '',
    currency,
    exchangeRate: currency === 'VND' ? '1' : String(trip.budgetExchangeRate > 0 ? trip.budgetExchangeRate : resolved.rate),
    notes: trip.budgetNotes || '',
  };
  renderExpensesPage();
  if (currency !== 'VND') {
    syncModalRateFromLiveApi(currency, false);
  }
}

function openExpenseModal(mode = 'add', expenseId = '') {
  const trip = getSelectedExpenseTrip();
  if (!trip) return;

  if (mode === 'edit' && expenseId) {
    const existing = (trip.actualExpenses || []).find((item) => item.id === expenseId);
    if (!existing) return;
    const code = getCurrencyMeta(existing.currency).code;
    plannerState.expenses.modal = {
      mode: 'edit',
      expenseId: existing.id,
      date: existing.expenseDate || getDefaultExpenseDateForTrip(trip),
      category: normalizeExpenseCategory(existing.category),
      title: existing.title || '',
      currency: code,
      amountOriginal: existing.amountOriginal > 0 ? String(existing.amountOriginal) : '',
      exchangeRate: code === 'VND' ? '1' : String(existing.exchangeRate || getCurrencyMeta(code).fallbackRate),
      rateSource: 'saved',
      rateLoading: false,
      userEditedRate: true,
      paymentMethod: existing.paymentMethod || '',
      notes: existing.notes || '',
      error: '',
    };
    renderExpensesPage();
    return;
  }

  const defaultCurrency =
    trip.budgetCurrency || getDefaultCurrencyForDestination(trip.destinationId, trip.destinationName);
  const resolved = getResolvedFxRate(defaultCurrency, trip);
  const defaultPayment = defaultCurrency === 'VND' ? 'Tiền mặt (VNĐ)' : '';

  plannerState.expenses.modal = {
    mode: 'add',
    expenseId: '',
    date: getDefaultExpenseDateForTrip(trip),
    category: EXPENSE_CATEGORIES[0],
    title: '',
    currency: defaultCurrency,
    amountOriginal: '',
    exchangeRate: defaultCurrency === 'VND' ? '1' : String(resolved.rate),
    rateSource: resolved.source,
    rateLoading: false,
    userEditedRate: false,
    paymentMethod: defaultPayment,
    notes: '',
    error: '',
  };
  renderExpensesPage();

  if (defaultCurrency !== 'VND') {
    syncModalRateFromLiveApi(defaultCurrency, false);
  }
}

function promptSaveBudgetToSheet() {
  const trip = getSelectedExpenseTrip();
  if (!trip) return;

  if (!plannerState.user || !plannerState.sheet.id) {
    setNotice('error', 'Vui lòng đăng nhập Google và liên kết file Google Sheet trước khi lưu ngân sách.');
    return;
  }

  const draft = plannerState.expenses.budgetDraft;
  const budgetVnd = parseVndAmount(draft.budgetVnd);
  if (budgetVnd <= 0) {
    setNotice('error', 'Vui lòng nhập số tiền ngân sách hợp lệ lớn hơn 0đ.');
    return;
  }

  const currency = getCurrencyMeta(draft.currency).code;
  const rate = currency === 'VND' ? 1 : parseDecimalAmount(draft.exchangeRate) || getCurrencyMeta(currency).fallbackRate;
  const notes = String(draft.notes || '').trim();

  const updatedTrip = cloneTrip(trip);
  updatedTrip.budgetVnd = budgetVnd;
  updatedTrip.budgetCurrency = currency;
  updatedTrip.budgetExchangeRate = rate;
  updatedTrip.budgetNotes = notes;

  const sheetTitle = plannerState.sheet.title || DEFAULT_SHEET_TITLE;
  const details = [
    `Chuyến đi: ${trip.title}`,
    `Ngân sách mới: ${formatVnd(budgetVnd)}`,
    currency !== 'VND' ? `Tiền tệ mặc định: ${currency} (tỷ giá ${VND_FORMATTER.format(rate)} đ)` : 'Tiền tệ mặc định: VNĐ',
    'Ghi vào tab TripBudgets trong file Google Sheet đang liên kết.',
  ];

  plannerState.confirmModal = {
    title: 'Xác nhận lưu ngân sách vào Google Sheets?',
    description: `Ứng dụng sẽ cập nhật ngân sách chuyến đi vào file "${sheetTitle}".`,
    details,
    confirmLabel: 'Lưu ngân sách',
    onConfirm: async () => {
      plannerState.confirmModal = null;
      await saveTripExpensesToSheetConfirmed(
        updatedTrip,
        `Đã lưu ngân sách ${formatVnd(budgetVnd)} cho "${trip.title}" lên Google Sheets.`
      );
    },
  };
  renderPlanner();
}

function promptSaveExpenseToSheet() {
  const trip = getSelectedExpenseTrip();
  const modal = plannerState.expenses.modal;
  if (!trip || !modal) return;

  if (!plannerState.user || !plannerState.sheet.id) {
    modal.error = 'Vui lòng đăng nhập Google và liên kết Google Sheet trước khi lưu khoản chi.';
    renderExpensesPage();
    return;
  }

  const date = String(modal.date || '').trim();
  const category = normalizeExpenseCategory(modal.category);
  const title = String(modal.title || '').trim();
  const currency = getCurrencyMeta(modal.currency).code;
  const amountOriginal = parseDecimalAmount(modal.amountOriginal);
  const exchangeRate =
    currency === 'VND' ? 1 : parseDecimalAmount(modal.exchangeRate) || getCurrencyMeta(currency).fallbackRate;
  const paymentMethod = String(modal.paymentMethod || '').trim();
  const notes = String(modal.notes || '').trim();

  if (!date) {
    modal.error = 'Vui lòng chọn Ngày chi.';
    renderExpensesPage();
    return;
  }
  if (!title) {
    modal.error = 'Vui lòng nhập Khoản chi / Tên quán.';
    renderExpensesPage();
    return;
  }
  if (amountOriginal <= 0) {
    modal.error = 'Vui lòng nhập Số tiền lớn hơn 0.';
    renderExpensesPage();
    return;
  }
  if (!paymentMethod) {
    modal.error = 'Vui lòng chọn Hình thức thanh toán.';
    renderExpensesPage();
    return;
  }

  modal.error = '';
  const amountVnd = computeConvertedVnd(amountOriginal, currency, exchangeRate);
  const isEdit = modal.mode === 'edit' && Boolean(modal.expenseId);

  const nextExpense = {
    id: isEdit ? modal.expenseId : createId('exp'),
    expenseDate: date,
    category,
    title,
    currency,
    amountOriginal,
    exchangeRate,
    amountVnd,
    paymentMethod,
    notes,
    createdAt: isEdit
      ? (trip.actualExpenses || []).find((e) => e.id === modal.expenseId)?.createdAt || new Date().toISOString()
      : new Date().toISOString(),
  };

  const updatedTrip = cloneTrip(trip);
  if (isEdit) {
    updatedTrip.actualExpenses = updatedTrip.actualExpenses.map((item) =>
      item.id === nextExpense.id ? nextExpense : item
    );
  } else {
    updatedTrip.actualExpenses = [nextExpense, ...(updatedTrip.actualExpenses || [])];
  }
  updatedTrip.actualExpenses.sort((a, b) => {
    const dateCmp = String(b.expenseDate || '').localeCompare(String(a.expenseDate || ''));
    if (dateCmp !== 0) return dateCmp;
    return String(b.createdAt || '').localeCompare(String(a.createdAt || ''));
  });

  const sheetTitle = plannerState.sheet.title || DEFAULT_SHEET_TITLE;
  const amountSummary =
    currency === 'VND'
      ? formatVnd(amountVnd)
      : `${formatOriginalAmount(amountOriginal, currency)} ≈ ${formatVnd(amountVnd)} (tỷ giá ${VND_FORMATTER.format(exchangeRate)} đ)`;

  plannerState.confirmModal = {
    title: isEdit ? 'Xác nhận cập nhật khoản chi trên Google Sheets?' : 'Xác nhận lưu khoản chi vào Google Sheets?',
    description: `Ứng dụng sẽ ghi khoản chi này vào tab ActualExpenses trong file "${sheetTitle}".`,
    details: [
      `Chuyến đi: ${trip.title}`,
      `Khoản chi: ${title} (${category})`,
      `Ngày chi: ${formatViDate(date)} · ${paymentMethod}`,
      `Số tiền: ${amountSummary}`,
    ],
    confirmLabel: isEdit ? 'Cập nhật Google Sheets' : 'Lưu vào Google Sheets',
    onConfirm: async () => {
      plannerState.confirmModal = null;
      await saveTripExpensesToSheetConfirmed(
        updatedTrip,
        isEdit
          ? `Đã cập nhật "${title}" (${formatVnd(amountVnd)}) trên Google Sheets.`
          : `Đã ghi nhận "${title}" (${formatVnd(amountVnd)}) vào Google Sheets.`
      );
    },
  };
  renderPlanner();
}

function promptDeleteExpenseFromSheet(expenseId) {
  const trip = getSelectedExpenseTrip();
  if (!trip || !expenseId) return;
  const target = (trip.actualExpenses || []).find((item) => item.id === expenseId);
  if (!target) return;

  if (!plannerState.user || !plannerState.sheet.id) {
    setNotice('error', 'Vui lòng đăng nhập Google và liên kết Google Sheet trước khi xóa khoản chi.');
    return;
  }

  const updatedTrip = cloneTrip(trip);
  updatedTrip.actualExpenses = updatedTrip.actualExpenses.filter((item) => item.id !== expenseId);

  plannerState.confirmModal = {
    title: 'Xóa khoản chi này khỏi Google Sheets?',
    description: `Khoản chi "${target.title}" sẽ bị xóa khỏi tab ActualExpenses trong file "${plannerState.sheet.title || DEFAULT_SHEET_TITLE}".`,
    details: [
      `Chuyến đi: ${trip.title}`,
      `Số tiền: ${formatVnd(target.amountVnd)}${
        target.currency !== 'VND' ? ` (${formatOriginalAmount(target.amountOriginal, target.currency)})` : ''
      }`,
      `Ngày chi: ${formatViDate(target.expenseDate)}`,
    ],
    confirmLabel: 'Xóa khoản chi',
    danger: true,
    onConfirm: async () => {
      plannerState.confirmModal = null;
      await saveTripExpensesToSheetConfirmed(
        updatedTrip,
        `Đã xóa khoản chi "${target.title}" khỏi Google Sheets.`
      );
    },
  };
  renderPlanner();
}

function renderBudgetEditorHtml(trip, plannedCostTotal) {
  if (!plannerState.expenses.showBudgetEditor) {
    return '';
  }
  const draft = plannerState.expenses.budgetDraft;
  const currencyMeta = getCurrencyMeta(draft.currency);
  const isForeign = currencyMeta.code !== 'VND';

  return `
    <section class="exp-budget-editor" aria-label="Thiết lập ngân sách chuyến đi">
      <div class="exp-budget-editor-head">
        <h3 class="exp-budget-editor-title">
          <span>Thiết lập ngân sách cho</span>
          <span class="tp-inline-trip-label">
            <span class="tp-trip-flag tp-trip-flag-sm" aria-hidden="true">${getTripFlagSvg(trip)}</span>
            <span>${escapeHtml(appendTripYear(trip.title, trip))}</span>
          </span>
        </h3>
        <button type="button" data-expense-action="close-budget-editor" class="tp-text-btn">Đóng</button>
      </div>

      <div class="exp-budget-grid">
        <div class="exp-field">
          <label class="exp-field-label" for="exp-budget-vnd-input">
            <span>Ngân sách tổng (VNĐ)</span>
            ${
              plannedCostTotal > 0
                ? `<button type="button" data-expense-action="use-planned-budget" class="tp-text-btn" style="font-size:0.71rem;">Dùng dự kiến (${formatVnd(plannedCostTotal)})</button>`
                : ''
            }
          </label>
          <input
            id="exp-budget-vnd-input"
            type="number"
            inputmode="numeric"
            min="0"
            step="100000"
            value="${escapeHtml(draft.budgetVnd)}"
            data-expense-budget-field="budgetVnd"
            placeholder="VD: 30000000"
            class="exp-input exp-input-req"
          />
        </div>

        <div class="exp-field">
          <label class="exp-field-label" for="exp-budget-currency-select">
            <span>Tiền tệ chi tiêu mặc định</span>
          </label>
          <select
            id="exp-budget-currency-select"
            data-expense-budget-field="currency"
            class="exp-select"
          >
            ${CURRENCY_CODES.map(
              (code) =>
                `<option value="${code}" ${code === currencyMeta.code ? 'selected' : ''}>${escapeHtml(
                  CURRENCIES[code].label
                )}</option>`
            ).join('')}
          </select>
        </div>

        <div class="exp-field">
          <label class="exp-field-label" for="exp-budget-rate-input">
            <span>${isForeign ? `Tỷ giá ${currencyMeta.code}/VNĐ mặc định` : 'Ghi chú ngân sách'}</span>
          </label>
          ${
            isForeign
              ? `<div class="exp-fx-rate-wrap">
                  <input
                    id="exp-budget-rate-input"
                    type="number"
                    inputmode="decimal"
                    min="0"
                    step="any"
                    value="${escapeHtml(draft.exchangeRate)}"
                    data-expense-budget-field="exchangeRate"
                    class="exp-fx-rate-input"
                  />
                  <span class="exp-fx-rate-suffix">đ</span>
                </div>`
              : `<input
                  id="exp-budget-notes-input"
                  type="text"
                  value="${escapeHtml(draft.notes)}"
                  data-expense-budget-field="notes"
                  placeholder="VD: Chưa tính vé máy bay..."
                  class="exp-input"
                />`
          }
        </div>
      </div>

      ${
        isForeign
          ? `<div class="exp-field">
              <label class="exp-field-label" for="exp-budget-notes-input">Ghi chú ngân sách (Tùy chọn)</label>
              <input
                id="exp-budget-notes-input"
                type="text"
                value="${escapeHtml(draft.notes)}"
                data-expense-budget-field="notes"
                placeholder="VD: Ngân sách chung 2 người, đã trừ vé máy bay..."
                class="exp-input"
              />
            </div>`
          : ''
      }

      <div style="display:flex;justify-content:flex-end;gap:0.55rem;flex-wrap:wrap;">
        <button type="button" data-expense-action="close-budget-editor" class="tp-btn-secondary">Hủy</button>
        <button
          type="button"
          data-expense-action="save-budget"
          class="exp-primary-cta"
          ${plannerState.sheet.isBusy ? 'disabled' : ''}
        >
          Lưu ngân sách vào Google Sheets
        </button>
      </div>
    </section>
  `;
}

function renderExpenseModalHtml(trip) {
  const modal = plannerState.expenses.modal;
  if (!modal || !trip) {
    return '';
  }

  const currencyMeta = getCurrencyMeta(modal.currency);
  const isForeign = currencyMeta.code !== 'VND';
  const convertedVnd = computeConvertedVnd(modal.amountOriginal, modal.currency, modal.exchangeRate);
  const isEdit = modal.mode === 'edit';

  const fxStatusText = modal.rateLoading
    ? `Đang cập nhật tỷ giá ${currencyMeta.code}/VNĐ...`
    : modal.rateSource === 'live'
    ? `Tỷ giá trực tuyến`
    : modal.rateSource === 'saved'
    ? `Tỷ giá đã lưu`
    : `Tỷ giá tham khảo`;

  return `
    <div class="exp-modal-backdrop" data-exp-backdrop="true" data-expense-action="close-expense-modal" role="presentation">
      <div class="exp-modal" role="dialog" aria-modal="true" aria-labelledby="exp-modal-heading">
        <div class="exp-modal-head">
          <div class="exp-modal-title-wrap">
            <div class="exp-modal-icon" aria-hidden="true">
              <svg class="w-4 h-4" fill="none" viewBox="0 0 24 24" stroke="currentColor" stroke-width="2.2">
                <path stroke-linecap="round" stroke-linejoin="round" d="M12 4.5v15m7.5-7.5h-15" />
              </svg>
            </div>
            <div class="min-w-0">
              <h3 id="exp-modal-heading" class="exp-modal-title">${
                isEdit ? 'Chỉnh sửa khoản chi' : 'Ghi nhận chi tiêu'
              }</h3>
              <p class="exp-modal-sub">
                <span class="tp-trip-flag tp-trip-flag-sm" aria-hidden="true">${getTripFlagSvg(trip)}</span>
                <span class="truncate">${escapeHtml(appendTripYear(trip.title, trip))} · ${escapeHtml(trip.destinationName)}</span>
              </p>
            </div>
          </div>
          <button
            type="button"
            data-expense-action="close-expense-modal"
            class="exp-modal-close"
            aria-label="Đóng hộp ghi nhận chi tiêu"
          >×</button>
        </div>

        <div class="exp-modal-body">
          ${
            modal.error
              ? `
                <div class="tp-notice tp-notice-error" role="alert">
                  <span>${escapeHtml(modal.error)}</span>
                  <button type="button" data-expense-action="dismiss-modal-error" class="tp-text-btn" aria-label="Đóng thông báo lỗi">Đóng</button>
                </div>
              `
              : ''
          }

          <div class="exp-amount-panel">
            <div class="exp-field">
              <label class="exp-field-label" for="exp-currency-select">
                <span>Loại tiền tệ <span class="exp-req-mark" aria-hidden="true">*</span></span>
              </label>
              <select
                id="exp-currency-select"
                data-expense-field="currency"
                aria-label="Chọn loại tiền tệ"
                class="exp-select"
              >
                ${CURRENCY_CODES.map(
                  (code) =>
                    `<option value="${code}" ${code === currencyMeta.code ? 'selected' : ''}>${escapeHtml(
                      `${CURRENCIES[code].label} · ${CURRENCIES[code].symbol}`
                    )}</option>`
                ).join('')}
              </select>
            </div>

            <div class="exp-field">
              <label class="exp-field-label" for="exp-amount-input">
                <span>Số tiền <span class="exp-req-mark" aria-hidden="true">*</span></span>
                <span class="exp-field-hint">Chọn nhanh bên dưới</span>
              </label>

              <div class="exp-amount-group">
                <span class="exp-amount-prefix" aria-hidden="true">${escapeHtml(currencyMeta.symbol)}</span>
                <input
                  id="exp-amount-input"
                  type="number"
                  inputmode="decimal"
                  min="0"
                  step="any"
                  value="${escapeHtml(modal.amountOriginal)}"
                  data-expense-field="amountOriginal"
                  placeholder="0"
                  class="exp-amount-input"
                />
              </div>
            </div>

            <div class="exp-quick-row">
              ${currencyMeta.quickChips
                .map(
                  (chip) =>
                    `<button type="button" data-expense-action="quick-add-amount" data-add="${chip.add}" class="exp-quick-btn">${escapeHtml(
                      chip.label
                    )}</button>`
                )
                .join('')}
              <button type="button" data-expense-action="clear-amount" class="exp-quick-btn is-clear">Xóa</button>
            </div>

            ${
              isForeign
                ? `
                  <div class="exp-fx-box">
                    <div class="exp-fx-grid">
                      <div class="exp-field">
                        <label class="exp-field-label" for="exp-fx-rate-input">
                          <span>Tỷ giá ${escapeHtml(currencyMeta.code)}/VNĐ</span>
                          <button type="button" data-expense-action="refresh-fx-rate" class="tp-text-btn" style="font-size:0.68rem;">
                            Cập nhật
                          </button>
                        </label>
                        <div class="exp-fx-rate-wrap">
                          <input
                            id="exp-fx-rate-input"
                            type="number"
                            inputmode="decimal"
                            min="0"
                            step="any"
                            value="${escapeHtml(modal.exchangeRate)}"
                            data-expense-field="exchangeRate"
                            class="exp-fx-rate-input"
                          />
                          <span class="exp-fx-rate-suffix">đ</span>
                        </div>
                      </div>

                      <div class="exp-field">
                        <span class="exp-field-label">
                          <span>Quy đổi tiền Việt</span>
                          <span id="exp-fx-status-text" class="exp-field-hint">${escapeHtml(fxStatusText)}</span>
                        </span>
                        <div class="exp-fx-result">
                          <span class="exp-fx-result-label">≈</span>
                          <span id="exp-converted-vnd" class="exp-fx-result-val">${VND_FORMATTER.format(convertedVnd)} đ</span>
                        </div>
                      </div>
                    </div>
                  </div>
                `
                : ''
            }
          </div>

          <div class="exp-field">
            <label class="exp-field-label" for="exp-title-input">
              <span>Khoản chi / Nội dung <span class="exp-req-mark" aria-hidden="true">*</span></span>
            </label>
            <input
              id="exp-title-input"
              type="text"
              value="${escapeHtml(modal.title)}"
              data-expense-field="title"
              placeholder="Nhập tên khoản chi"
              class="exp-input"
            />
          </div>

          <div class="exp-form-row-2">
            <div class="exp-field">
              <label class="exp-field-label" for="exp-date-input">
                <span>Ngày chi <span class="exp-req-mark" aria-hidden="true">*</span></span>
              </label>
              <input
                id="exp-date-input"
                type="date"
                value="${escapeHtml(modal.date)}"
                data-expense-field="date"
                class="exp-input"
              />
            </div>

            <div class="exp-field">
              <label class="exp-field-label" for="exp-category-select">
                <span>Danh mục <span class="exp-req-mark" aria-hidden="true">*</span></span>
              </label>
              <select
                id="exp-category-select"
                data-expense-field="category"
                class="exp-select"
              >
                ${EXPENSE_CATEGORIES.map(
                  (cat) => `<option value="${escapeHtml(cat)}" ${cat === modal.category ? 'selected' : ''}>${escapeHtml(cat)}</option>`
                ).join('')}
              </select>
            </div>
          </div>

          <div class="exp-form-row-2">
            <div class="exp-field">
              <label class="exp-field-label" for="exp-payment-select">
                <span>Thanh toán <span class="exp-req-mark" aria-hidden="true">*</span></span>
              </label>
              <select
                id="exp-payment-select"
                data-expense-field="paymentMethod"
                class="exp-select"
              >
                <option value="" ${!modal.paymentMethod ? 'selected' : ''}>Chọn hình thức</option>
                ${PAYMENT_METHODS.map(
                  (method) =>
                    `<option value="${escapeHtml(method)}" ${method === modal.paymentMethod ? 'selected' : ''}>${escapeHtml(
                      method
                    )}</option>`
                ).join('')}
              </select>
            </div>

            <div class="exp-field">
              <label class="exp-field-label" for="exp-notes-input">
                <span>Ghi chú</span>
                <span class="exp-field-hint">Tùy chọn</span>
              </label>
              <input
                id="exp-notes-input"
                type="text"
                value="${escapeHtml(modal.notes)}"
                data-expense-field="notes"
                placeholder="Thêm ghi chú nếu cần"
                class="exp-input"
              />
            </div>
          </div>
        </div>

        <div class="exp-modal-foot">
          <button
            type="button"
            data-expense-action="close-expense-modal"
            class="tp-btn-secondary exp-modal-cancel"
          >Hủy</button>
          <button
            type="button"
            data-expense-action="submit-expense"
            class="exp-modal-submit"
            ${plannerState.sheet.isBusy ? 'disabled' : ''}
          >
            <span>${isEdit ? 'Cập nhật khoản chi' : 'Lưu vào Google Sheets'}</span>
          </button>
        </div>
      </div>
    </div>
  `;
}

function renderExpensesPage() {
  const root = document.getElementById('expense-tracker-root');
  if (!root) {
    return;
  }

  if (!plannerState.expenses.isOpen) {
    root.innerHTML = '';
    return;
  }

  const savedTrips = plannerState.savedTrips || [];
  const selectedTrip = getSelectedExpenseTrip();

  const noticeHtml = plannerState.notice
    ? `
      <div id="tp-notice-banner" class="tp-notice tp-notice-${plannerState.notice.type}" role="status" aria-live="polite">
        <span>${escapeHtml(plannerState.notice.message)}</span>
        <button type="button" data-planner-action="dismiss-notice" class="tp-text-btn" aria-label="Đóng thông báo">Đóng</button>
      </div>
    `
    : '';

  if (!selectedTrip) {
    root.innerHTML = `
      <div class="exp-shell">
        ${renderSheetBarHtml({ hideSaveTripBtn: true })}
        ${noticeHtml}
        <section class="exp-empty-state">
          <p class="exp-empty-title">Chưa có chuyến đi nào được lưu trên Google Sheets</p>
          <p class="exp-empty-sub">
            Hãy đăng nhập Google và liên kết file Sheet ở trên (hoặc tạo và lưu ít nhất 1 chuyến đi trong tab Kế hoạch) để bắt đầu theo dõi ngân sách và chi tiêu thực tế.
          </p>
          <button type="button" data-expense-action="go-plans" class="exp-primary-cta">
            Mở tab Kế hoạch →
          </button>
        </section>
        ${renderConfirmModalHtml()}
      </div>
    `;
    return;
  }

  const expenses = selectedTrip.actualExpenses || [];
  const plannedCostTotal = getPlannedCostTotalForTrip(selectedTrip);
  const effectiveBudget = selectedTrip.budgetVnd > 0 ? selectedTrip.budgetVnd : 0;
  const totalSpentVnd = expenses.reduce((sum, item) => sum + (parseVndAmount(item.amountVnd) || 0), 0);
  const remainingVnd = effectiveBudget > 0 ? effectiveBudget - totalSpentVnd : 0;
  const isOverBudget = effectiveBudget > 0 && remainingVnd < 0;
  const usedPct = effectiveBudget > 0 ? Math.round((totalSpentVnd / effectiveBudget) * 100) : 0;
  const remainingPct = effectiveBudget > 0 && !isOverBudget ? Math.max(0, 100 - usedPct) : 0;
  const overPct = effectiveBudget > 0 && isOverBudget ? Math.max(0, usedPct - 100) : 0;
  const barWidthPct = Math.min(100, Math.max(0, usedPct));

  const tripCurrency =
    selectedTrip.budgetCurrency || getDefaultCurrencyForDestination(selectedTrip.destinationId, selectedTrip.destinationName);
  const tripCurrencyMeta = getCurrencyMeta(tripCurrency);
  const resolvedFx = getResolvedFxRate(tripCurrency, selectedTrip);
  const isForeignTrip = tripCurrencyMeta.code !== 'VND';
  const sumItemsInTripCurrency = (list) => {
    if (!isForeignTrip || resolvedFx.rate <= 0) return 0;
    const raw = list.reduce((sum, item) => {
      if (item.currency === tripCurrencyMeta.code) {
        return sum + parseDecimalAmount(item.amountOriginal);
      }
      return sum + parseVndAmount(item.amountVnd) / resolvedFx.rate;
    }, 0);
    return Math.round(raw * 100) / 100;
  };
  const vndToTripLocal = (vnd) => {
    if (!isForeignTrip || resolvedFx.rate <= 0) return 0;
    const raw = vnd / resolvedFx.rate;
    return raw >= 100 ? Math.round(raw) : Math.round(raw * 10) / 10;
  };
  const totalSpentLocal = sumItemsInTripCurrency(expenses);
  const effectiveBudgetLocal = effectiveBudget > 0 ? vndToTripLocal(effectiveBudget) : 0;
  const remainingLocal = effectiveBudget > 0 ? vndToTripLocal(Math.abs(remainingVnd)) : 0;

  const daysCount = selectedTrip.startDate
    ? countDays(selectedTrip.startDate, selectedTrip.endDate || selectedTrip.startDate)
    : 0;
  const tripMetaParts = [
    selectedTrip.destinationName,
    selectedTrip.startDate
      ? `${formatShortViDate(selectedTrip.startDate)}${
          selectedTrip.endDate && selectedTrip.endDate !== selectedTrip.startDate
            ? ` – ${formatShortViDate(selectedTrip.endDate)}`
            : ''
        }${daysCount > 0 ? ` (${daysCount} ngày)` : ''}`
      : '',
    isForeignTrip ? `Tiền tệ: ${tripCurrencyMeta.code} (${tripCurrencyMeta.symbol})` : 'Tiền tệ: VNĐ',
  ].filter(Boolean);

  // Category totals
  const catTotals = new Map();
  EXPENSE_CATEGORIES.forEach((cat) => {
    catTotals.set(cat, { category: cat, total: 0, count: 0, color: EXPENSE_CATEGORY_COLORS[cat] || '#6b7280' });
  });
  expenses.forEach((item) => {
    const cat = normalizeExpenseCategory(item.category);
    const bucket = catTotals.get(cat);
    if (bucket) {
      bucket.total += parseVndAmount(item.amountVnd);
      bucket.count += 1;
    }
  });
  const activeCategories = Array.from(catTotals.values())
    .filter((b) => b.total > 0)
    .sort((a, b) => b.total - a.total);

  // Filtered expense list grouped by date
  const activeFilter = plannerState.expenses.categoryFilter || 'all';
  const filteredExpenses =
    activeFilter === 'all'
      ? expenses
      : expenses.filter((item) => normalizeExpenseCategory(item.category) === activeFilter);

  const groupedByDate = new Map();
  filteredExpenses.forEach((item) => {
    const key = item.expenseDate || 'Chưa rõ ngày';
    if (!groupedByDate.has(key)) {
      groupedByDate.set(key, []);
    }
    groupedByDate.get(key).push(item);
  });

  const groupedHtml =
    filteredExpenses.length === 0
      ? `
        <div class="exp-empty-state">
          <p class="exp-empty-title">${
            expenses.length === 0 ? 'Chưa có khoản chi thực tế nào' : 'Không có khoản chi trong danh mục này'
          }</p>
          <p class="exp-empty-sub">${
            expenses.length === 0
              ? 'Nhấn "Ghi nhận chi tiêu" để nhập khoản ăn uống, di chuyển, mua sắm… và đồng bộ ngay về file Google Sheet của chuyến đi.'
              : 'Hãy chọn "Tất cả" để xem toàn bộ lịch sử chi tiêu của chuyến đi.'
          }</p>
          ${
            expenses.length === 0
              ? `<button type="button" data-expense-action="open-add-expense" class="exp-primary-cta">+ Ghi nhận chi tiêu đầu tiên</button>`
              : ''
          }
        </div>
      `
      : Array.from(groupedByDate.entries())
          .map(([dateKey, items]) => {
            const dayTotal = items.reduce((s, i) => s + parseVndAmount(i.amountVnd), 0);
            const dayTotalLocal = sumItemsInTripCurrency(items);
            const dateLabel = ISO_DATE_PATTERN.test(dateKey) ? formatViDate(dateKey) : dateKey;
            return `
              <div class="exp-day-group">
                <div class="exp-day-header">
                  <span>${escapeHtml(dateLabel)} (${items.length} khoản)</span>
                  <span class="exp-day-total">
                    ${
                      isForeignTrip && dayTotalLocal > 0
                        ? `<strong>${escapeHtml(formatOriginalAmount(dayTotalLocal, tripCurrencyMeta.code))}</strong> <span class="exp-day-total-sub">≈ ${formatVnd(dayTotal)}</span>`
                        : `<strong>${formatVnd(dayTotal)}</strong>`
                    }
                  </span>
                </div>
                <div class="exp-item-list">
                  ${items
                    .map((item) => {
                      const showOrig = item.currency && item.currency !== 'VND';
                      return `
                        <article class="exp-item-card">
                          <div class="exp-item-left">
                            <div class="exp-item-title-row">
                              <span class="exp-item-title">${escapeHtml(item.title)}</span>
                              <span class="exp-item-cat-tag">${escapeHtml(item.category)}</span>
                            </div>
                            <div class="exp-item-meta">
                              <span>${escapeHtml(item.paymentMethod || 'Chưa rõ hình thức')}</span>
                              ${
                                showOrig
                                  ? `<span>· Tỷ giá ${VND_FORMATTER.format(item.exchangeRate || 0)} đ</span>`
                                  : ''
                              }
                            </div>
                            ${item.notes ? `<p class="exp-item-note">${escapeHtml(item.notes)}</p>` : ''}
                          </div>
                          <div class="exp-item-right">
                            ${
                              showOrig
                                ? `
                                  <span class="exp-item-primary">${escapeHtml(
                                    formatOriginalAmount(item.amountOriginal, item.currency)
                                  )}</span>
                                  <span class="exp-item-secondary">≈ ${formatVnd(item.amountVnd)}</span>
                                `
                                : `<span class="exp-item-primary">${formatVnd(item.amountVnd)}</span>`
                            }
                            <div class="exp-item-actions">
                              <button
                                type="button"
                                data-expense-action="edit-expense"
                                data-expense-id="${escapeHtml(item.id)}"
                                class="tp-text-btn"
                              >Sửa</button>
                              <button
                                type="button"
                                data-expense-action="delete-expense"
                                data-expense-id="${escapeHtml(item.id)}"
                                class="tp-text-btn"
                                style="color:#b91c1c;"
                              >Xóa</button>
                            </div>
                          </div>
                        </article>
                      `;
                    })
                    .join('')}
                </div>
              </div>
            `;
          })
          .join('');

  const activeExpTab = ['history', 'breakdown'].includes(plannerState.expenses.activeTab)
    ? plannerState.expenses.activeTab
    : 'history';

  const stickySpentPrimary = isForeignTrip
    ? formatOriginalAmount(totalSpentLocal, tripCurrencyMeta.code)
    : formatVnd(totalSpentVnd);
  const stickySpentSub = isForeignTrip ? `≈ ${formatVnd(totalSpentVnd)}` : `${expenses.length} khoản chi`;

  const stickyRemPrimary =
    effectiveBudget > 0
      ? isForeignTrip
        ? `${isOverBudget ? '-' : ''}${formatOriginalAmount(remainingLocal, tripCurrencyMeta.code)}`
        : `${isOverBudget ? '-' : ''}${formatVnd(Math.abs(remainingVnd))}`
      : 'Chưa đặt';
  const stickyRemSub =
    effectiveBudget > 0
      ? isForeignTrip
        ? `≈ ${isOverBudget ? '-' : ''}${formatVnd(Math.abs(remainingVnd))}`
        : `Ngân sách ${formatVnd(effectiveBudget)}`
      : 'Nhấn để thiết lập ngân sách →';

  let workspacePanelHtml = '';
  if (activeExpTab === 'history') {
    workspacePanelHtml = `
      <div class="exp-tab-panel" role="tabpanel" aria-label="Lịch sử chi tiêu thực tế">
        ${
          expenses.length > 0
            ? `
              <div class="exp-filter-strip" role="tablist" aria-label="Lọc theo danh mục">
                <button
                  type="button"
                  data-expense-action="set-category-filter"
                  data-filter="all"
                  class="exp-filter-chip ${activeFilter === 'all' ? 'is-active' : ''}"
                >Tất cả (${expenses.length})</button>
                ${activeCategories
                  .map(
                    (b) => `
                      <button
                        type="button"
                        data-expense-action="set-category-filter"
                        data-filter="${escapeHtml(b.category)}"
                        class="exp-filter-chip ${activeFilter === b.category ? 'is-active' : ''}"
                      >${escapeHtml(b.category)} (${b.count})</button>
                    `
                  )
                  .join('')}
              </div>
            `
            : ''
        }
        ${groupedHtml}
      </div>
    `;
  } else if (activeExpTab === 'breakdown') {
    workspacePanelHtml = `
      <div class="exp-tab-panel" role="tabpanel" aria-label="Phân bổ theo danh mục">
        <div class="exp-panel-head">
          <div>
            <h3 class="exp-panel-title">Cơ cấu chi tiêu theo danh mục</h3>
            <p class="exp-field-hint">${
              activeCategories.length > 0
                ? 'Nhấn vào từng danh mục để lọc nhanh các khoản chi tương ứng'
                : 'Chưa có khoản chi thực tế nào cho chuyến đi này'
            }</p>
          </div>
        </div>
        ${
          activeCategories.length === 0
            ? `
              <div class="exp-empty-state">
                <p class="exp-empty-title">Chưa có dữ liệu cơ cấu chi tiêu</p>
                <p class="exp-empty-sub">Hãy ghi nhận các khoản chi trong chuyến đi để xem tỷ trọng ăn uống, di chuyển, lưu trú, mua sắm…</p>
                <button type="button" data-expense-action="open-add-expense" class="exp-primary-cta">+ Ghi nhận chi tiêu đầu tiên</button>
              </div>
            `
            : `
              <div class="exp-cat-list">
                ${activeCategories
                  .map((b) => {
                    const pct = totalSpentVnd > 0 ? Math.round((b.total / totalSpentVnd) * 100) : 0;
                    const catLocal = isForeignTrip ? vndToTripLocal(b.total) : 0;
                    return `
                      <button
                        type="button"
                        data-expense-action="filter-and-view-history"
                        data-filter="${escapeHtml(b.category)}"
                        class="exp-cat-row exp-cat-row-btn"
                      >
                        <div class="exp-cat-row-top">
                          <span class="exp-cat-name">
                            <span class="exp-cat-dot" style="background:${b.color};"></span>
                            <span class="truncate">${escapeHtml(b.category)} (${b.count})</span>
                          </span>
                          <span class="exp-cat-amount">
                            <strong class="exp-cat-amount-main">${
                              isForeignTrip && catLocal > 0
                                ? escapeHtml(formatOriginalAmount(catLocal, tripCurrencyMeta.code))
                                : formatVnd(b.total)
                            }</strong>
                            <span class="exp-cat-amount-sub">${
                              isForeignTrip && catLocal > 0
                                ? `≈ ${formatVnd(b.total)} · ${pct}%`
                                : `${pct}%`
                            }</span>
                          </span>
                        </div>
                        <div class="exp-cat-bar-track">
                          <div class="exp-cat-bar-fill" style="width:${pct}%;background:${b.color};"></div>
                        </div>
                      </button>
                    `;
                  })
                  .join('')}
              </div>
            `
        }
      </div>
    `;
  }

  root.innerHTML = `
    <div class="exp-shell">
      ${renderSheetBarHtml({ hideSaveTripBtn: true })}
      ${noticeHtml}

      <div class="exp-sticky-head">
        <section class="exp-sticky-top" aria-label="Chọn chuyến đi và ngân sách">
          <div class="exp-trip-picker-card">
            <div class="exp-sticky-card-head">
              <label for="exp-trip-selector" class="exp-sticky-card-label">Chuyến đi</label>
              <span class="exp-sticky-card-meta">${escapeHtml(isForeignTrip ? tripCurrencyMeta.code : 'VNĐ')}</span>
            </div>
            <div class="exp-trip-select-wrap">
              <span class="tp-trip-flag exp-trip-select-flag" aria-hidden="true">${getTripFlagSvg(selectedTrip)}</span>
              <select
                id="exp-trip-selector"
                data-expense-select="trip"
                aria-label="Chọn chuyến đi"
                class="exp-trip-select"
              >
                ${savedTrips
                  .map(
                    (t) =>
                      `<option value="${escapeHtml(t.tripId)}" ${t.tripId === selectedTrip.tripId ? 'selected' : ''}>${escapeHtml(
                        getTripCityDisplayLabel(t)
                      )}</option>`
                  )
                  .join('')}
              </select>
              <svg class="exp-trip-select-chevron" fill="none" viewBox="0 0 24 24" stroke="currentColor" stroke-width="2.4" aria-hidden="true">
                <path stroke-linecap="round" stroke-linejoin="round" d="M19.5 8.25l-7.5 7.5-7.5-7.5" />
              </svg>
            </div>
            <p class="exp-trip-meta">${escapeHtml(
              [
                selectedTrip.destinationName,
                selectedTrip.startDate
                  ? `${formatShortViDate(selectedTrip.startDate)}${
                      selectedTrip.endDate && selectedTrip.endDate !== selectedTrip.startDate
                        ? ` – ${formatShortViDate(selectedTrip.endDate)}`
                        : ''
                    }`
                  : '',
              ]
                .filter(Boolean)
                .join(' · ')
            )}</p>
          </div>

          <button
            type="button"
            data-expense-action="toggle-budget-editor"
            class="exp-sticky-budget-card ${effectiveBudget > 0 ? '' : 'is-unset'}"
            title="Nhấn để đặt hoặc chỉnh sửa ngân sách chuyến đi"
          >
            <div class="exp-sticky-card-head">
              <span class="exp-sticky-card-label">Ngân sách</span>
              <span class="exp-sticky-edit-hint">
                <svg viewBox="0 0 20 20" fill="none" stroke="currentColor" stroke-width="1.9" aria-hidden="true">
                  <path stroke-linecap="round" stroke-linejoin="round" d="M13.5 3.5l3 3L7 16H4v-3l9.5-9.5z" />
                </svg>
                <span>${effectiveBudget > 0 ? 'Sửa' : 'Đặt'}</span>
              </span>
            </div>
            <div class="exp-sticky-budget-vals">
              <strong class="exp-sticky-budget-primary">
                ${
                  effectiveBudget > 0
                    ? isForeignTrip
                      ? escapeHtml(formatOriginalAmount(effectiveBudgetLocal, tripCurrencyMeta.code))
                      : formatVnd(effectiveBudget)
                    : 'Chưa đặt'
                }
              </strong>
              <span class="exp-sticky-budget-sub">
                ${
                  effectiveBudget > 0
                    ? isForeignTrip
                      ? `≈ ${formatVnd(effectiveBudget)}`
                      : plannedCostTotal > 0
                      ? `Kế hoạch ${formatVnd(plannedCostTotal)}`
                      : 'Hạn mức chuyến đi'
                    : 'Nhấn để thiết lập →'
                }
              </span>
            </div>
          </button>
        </section>

        <div class="exp-wallet-wrap">
          <div class="exp-wallet-card ${isOverBudget ? 'is-over' : usedPct >= 80 && effectiveBudget > 0 ? 'is-warn' : ''}" aria-label="Tiến độ sử dụng ngân sách và số dư">
            ${
              effectiveBudget > 0
                ? `
                  <div class="exp-wallet-progress">
                    <div class="exp-wallet-prog-head">
                      <span class="exp-wallet-prog-label">Tiến độ sử dụng ngân sách</span>
                      <div class="exp-wallet-prog-figures">
                        <strong class="exp-wallet-prog-pct ${isOverBudget ? 'is-over' : usedPct >= 80 ? 'is-warn' : ''}">${usedPct}%</strong>
                        <span class="exp-wallet-prog-ratio">${formatVnd(totalSpentVnd)} / ${formatVnd(effectiveBudget)}</span>
                      </div>
                    </div>
                    <div
                      class="exp-wallet-track"
                      role="progressbar"
                      aria-label="Tiến độ sử dụng ngân sách"
                      aria-valuemin="0"
                      aria-valuemax="100"
                      aria-valuenow="${Math.min(100, Math.max(0, usedPct))}"
                    >
                      <span class="exp-wallet-tick" style="left:25%;" aria-hidden="true"></span>
                      <span class="exp-wallet-tick" style="left:50%;" aria-hidden="true"></span>
                      <span class="exp-wallet-tick" style="left:75%;" aria-hidden="true"></span>
                      <div
                        class="exp-wallet-fill ${isOverBudget ? 'is-over' : usedPct >= 80 ? 'is-warn' : ''} ${totalSpentVnd > 0 ? 'has-spend' : ''}"
                        style="width:${barWidthPct}%;"
                      ></div>
                    </div>
                  </div>
                `
                : ''
            }

            <div class="exp-wallet-metrics ${effectiveBudget > 0 ? 'has-progress' : ''}">
              <div class="exp-wallet-metric">
                <div class="exp-wallet-metric-head">
                  <span class="exp-wallet-metric-label">Đã chi</span>
                  <span class="exp-wallet-metric-note">${expenses.length} khoản</span>
                </div>
                <strong class="exp-wallet-metric-val">${escapeHtml(stickySpentPrimary)}</strong>
                <span class="exp-wallet-metric-sub">${escapeHtml(stickySpentSub)}</span>
              </div>

              ${
                effectiveBudget > 0
                  ? `
                    <button
                      type="button"
                      data-expense-action="toggle-budget-editor"
                      class="exp-wallet-metric exp-wallet-metric-btn ${isOverBudget ? 'is-over' : 'is-safe'}"
                    >
                      <div class="exp-wallet-metric-head">
                        <span class="exp-wallet-metric-label">${isOverBudget ? 'Vượt ngân sách' : 'Còn lại'}</span>
                        <span class="exp-wallet-metric-note">${isOverBudget ? `+${overPct}%` : `${remainingPct}%`}</span>
                      </div>
                      <strong class="exp-wallet-metric-val">${escapeHtml(stickyRemPrimary)}</strong>
                      <span class="exp-wallet-metric-sub">${escapeHtml(stickyRemSub)}</span>
                    </button>
                  `
                  : `
                    <button
                      type="button"
                      data-expense-action="toggle-budget-editor"
                      class="exp-wallet-metric exp-wallet-metric-btn is-unset"
                    >
                      <div class="exp-wallet-metric-head">
                        <span class="exp-wallet-metric-label">Còn lại</span>
                      </div>
                      <strong class="exp-wallet-metric-val">Chưa đặt</strong>
                      <span class="exp-wallet-metric-sub">Nhấn để đặt ngân sách →</span>
                    </button>
                  `
              }
            </div>
          </div>
        </div>

        <div class="exp-tabs-shell">
          <div class="exp-tabs" role="tablist" aria-label="Mục quản lý chi tiêu">
            <button
              type="button"
              role="tab"
              aria-selected="${activeExpTab === 'history'}"
              data-expense-action="set-tab"
              data-tab="history"
              class="exp-tab-btn ${activeExpTab === 'history' ? 'is-active' : ''}"
            >Lịch sử (${expenses.length})</button>
            <button
              type="button"
              role="tab"
              aria-selected="${activeExpTab === 'breakdown'}"
              data-expense-action="set-tab"
              data-tab="breakdown"
              class="exp-tab-btn ${activeExpTab === 'breakdown' ? 'is-active' : ''}"
            >Cơ cấu${activeCategories.length > 0 ? ` (${activeCategories.length})` : ''}</button>
          </div>
        </div>
      </div>

      ${renderBudgetEditorHtml(selectedTrip, plannedCostTotal)}

      <section class="exp-workspace">
        ${workspacePanelHtml}
      </section>

      ${renderExpenseModalHtml(selectedTrip)}
      ${renderConfirmModalHtml()}
    </div>
  `;
}

function setupExpenseEventListeners() {
  const expRoot = document.getElementById('expense-tracker-root');
  if (!expRoot) return;

  expRoot.addEventListener('click', (event) => {
    // 1. Shared Google Sheets & Confirmation Modal actions
    const plannerBtn = event.target.closest('[data-planner-action]');
    if (plannerBtn && !plannerBtn.disabled) {
      const action = plannerBtn.getAttribute('data-planner-action');
      switch (action) {
        case 'cancel-confirm': {
          if (plannerBtn.hasAttribute('data-modal-backdrop') && event.target !== plannerBtn) {
            break;
          }
          plannerState.confirmModal = null;
          renderPlanner();
          return;
        }
        case 'execute-confirm': {
          const fn = plannerState.confirmModal?.onConfirm;
          if (typeof fn === 'function') {
            fn();
          }
          return;
        }
        case 'dismiss-notice': {
          clearNoticeTimer();
          plannerState.notice = null;
          renderPlanner();
          return;
        }
        case 'google-signin': {
          handleGoogleSignIn();
          return;
        }
        case 'google-signout': {
          handleGoogleSignOut();
          return;
        }
        case 'prompt-create-sheet': {
          promptCreateSpreadsheet();
          return;
        }
        case 'copy-sync-link': {
          if (!plannerState.sheet.id) return;
          const syncUrl = `${window.location.origin}${window.location.pathname}?sheetId=${encodeURIComponent(
            plannerState.sheet.id
          )}`;
          copyTextWithFallback(syncUrl).then((copied) => {
            if (copied) {
              setNotice(
                'success',
                'Đã sao chép đường dẫn đồng bộ sang thiết bị khác! Mở đường dẫn này trên iPhone Safari để tự động liên kết đúng file Google Sheet này.'
              );
            } else {
              setNotice('info', `Đường dẫn đồng bộ sang máy khác: ${syncUrl}`);
            }
          });
          return;
        }
        case 'toggle-sheet-bar': {
          plannerState.sheet.isExpanded = !plannerState.sheet.isExpanded;
          renderPlanner();
          return;
        }
        case 'open-sheet-setup': {
          plannerState.sheet.id = '';
          plannerState.sheet.isExpanded = false;
          plannerState.sheet.needsCreationPrompt = true;
          plannerState.notice = null;
          renderPlanner();
          return;
        }
        case 'link-existing-sheet': {
          const parsedId = extractSpreadsheetId(plannerState.sheet.linkInput);
          if (!parsedId) {
            setNotice('error', 'Vui lòng dán đường dẫn Google Sheets hợp lệ (hoặc ID bảng tính).');
            return;
          }
          (async () => {
            if (!cachedAccessToken) {
              const ok = await refreshSheetsTokenInteractive();
              if (!ok) return;
            }
            await connectAndLoadSpreadsheet(parsedId);
          })();
          return;
        }
        case 'prompt-reload-sheet': {
          promptReloadFromSheet();
          return;
        }
      }
    }

    // 2. Expense Tracker specific actions
    const expBtn = event.target.closest('[data-expense-action]');
    if (!expBtn || expBtn.disabled) return;
    const expAction = expBtn.getAttribute('data-expense-action');

    switch (expAction) {
      case 'go-plans': {
        window.LichNeDongBridge?.navigateToPage?.('plans');
        break;
      }
      case 'set-tab': {
        const nextTab = expBtn.getAttribute('data-tab') || 'history';
        if (['history', 'breakdown'].includes(nextTab)) {
          plannerState.expenses.activeTab = nextTab;
          renderExpensesPage();
        }
        break;
      }
      case 'toggle-budget-editor': {
        if (plannerState.expenses.showBudgetEditor) {
          plannerState.expenses.showBudgetEditor = false;
          renderExpensesPage();
        } else {
          openBudgetEditorForSelectedTrip();
        }
        break;
      }
      case 'close-budget-editor': {
        plannerState.expenses.showBudgetEditor = false;
        renderExpensesPage();
        break;
      }
      case 'use-planned-budget': {
        const trip = getSelectedExpenseTrip();
        const planned = getPlannedCostTotalForTrip(trip);
        if (planned > 0) {
          plannerState.expenses.budgetDraft.budgetVnd = String(planned);
          const input = document.getElementById('exp-budget-vnd-input');
          if (input) input.value = String(planned);
        }
        break;
      }
      case 'save-budget': {
        promptSaveBudgetToSheet();
        break;
      }
      case 'open-add-expense': {
        openExpenseModal('add', '');
        break;
      }
      case 'edit-expense': {
        const id = expBtn.getAttribute('data-expense-id') || '';
        if (id) openExpenseModal('edit', id);
        break;
      }
      case 'delete-expense': {
        const id = expBtn.getAttribute('data-expense-id') || '';
        if (id) promptDeleteExpenseFromSheet(id);
        break;
      }
      case 'close-expense-modal': {
        if (expBtn.hasAttribute('data-exp-backdrop') && event.target !== expBtn) {
          break;
        }
        plannerState.expenses.modal = null;
        renderExpensesPage();
        break;
      }
      case 'dismiss-modal-error': {
        if (plannerState.expenses.modal) {
          plannerState.expenses.modal.error = '';
          renderExpensesPage();
        }
        break;
      }
      case 'quick-add-amount': {
        const modal = plannerState.expenses.modal;
        if (!modal) break;
        const delta = parseDecimalAmount(expBtn.getAttribute('data-add'));
        const current = parseDecimalAmount(modal.amountOriginal);
        const nextVal = Math.round((current + delta) * 100) / 100;
        modal.amountOriginal = String(nextVal);
        const amountInput = document.getElementById('exp-amount-input');
        if (amountInput) amountInput.value = modal.amountOriginal;
        updateExpenseModalLivePreview();
        break;
      }
      case 'clear-amount': {
        const modal = plannerState.expenses.modal;
        if (!modal) break;
        modal.amountOriginal = '';
        const amountInput = document.getElementById('exp-amount-input');
        if (amountInput) amountInput.value = '';
        updateExpenseModalLivePreview();
        break;
      }
      case 'refresh-fx-rate': {
        const modal = plannerState.expenses.modal;
        if (!modal || modal.currency === 'VND') break;
        modal.userEditedRate = false;
        syncModalRateFromLiveApi(modal.currency, true);
        break;
      }
      case 'submit-expense': {
        promptSaveExpenseToSheet();
        break;
      }
      case 'set-category-filter': {
        plannerState.expenses.categoryFilter = expBtn.getAttribute('data-filter') || 'all';
        renderExpensesPage();
        break;
      }
      case 'filter-and-view-history': {
        plannerState.expenses.categoryFilter = expBtn.getAttribute('data-filter') || 'all';
        plannerState.expenses.activeTab = 'history';
        renderExpensesPage();
        break;
      }
    }
  });

  expRoot.addEventListener('input', (event) => {
    const el = event.target;
    const plannerInput = el.getAttribute('data-planner-input');
    if (plannerInput === 'sheet-link') {
      plannerState.sheet.linkInput = el.value;
      return;
    }

    const budgetField = el.getAttribute('data-expense-budget-field');
    if (budgetField) {
      plannerState.expenses.budgetDraft[budgetField] = el.value;
      return;
    }

    const expField = el.getAttribute('data-expense-field');
    if (expField && plannerState.expenses.modal) {
      plannerState.expenses.modal[expField] = el.value;
      if (expField === 'exchangeRate') {
        plannerState.expenses.modal.userEditedRate = true;
      }
      if (expField === 'amountOriginal' || expField === 'exchangeRate') {
        updateExpenseModalLivePreview();
      }
    }
  });

  expRoot.addEventListener('change', (event) => {
    const el = event.target;
    if (el.getAttribute('data-expense-select') === 'trip') {
      plannerState.expenses.selectedTripId = el.value;
      plannerState.expenses.categoryFilter = 'all';
      plannerState.expenses.showBudgetEditor = false;
      plannerState.expenses.modal = null;
      const trip = getSelectedExpenseTrip();
      renderExpensesPage();
      if (trip) {
        const cur = trip.budgetCurrency || getDefaultCurrencyForDestination(trip.destinationId, trip.destinationName);
        if (cur !== 'VND') {
          fetchLiveExchangeRate(cur).then(() => {
            if (plannerState.expenses.isOpen) renderExpensesPage();
          });
        }
      }
      return;
    }

    const budgetField = el.getAttribute('data-expense-budget-field');
    if (budgetField) {
      plannerState.expenses.budgetDraft[budgetField] = el.value;
      if (budgetField === 'currency') {
        const nextCur = getCurrencyMeta(el.value).code;
        const resolved = getResolvedFxRate(nextCur, getSelectedExpenseTrip());
        plannerState.expenses.budgetDraft.exchangeRate = nextCur === 'VND' ? '1' : String(resolved.rate);
        renderExpensesPage();
        if (nextCur !== 'VND') {
          syncModalRateFromLiveApi(nextCur, false);
        }
      }
      return;
    }

    const expField = el.getAttribute('data-expense-field');
    if (expField && plannerState.expenses.modal) {
      const modal = plannerState.expenses.modal;
      modal[expField] = el.value;
      if (expField === 'currency') {
        const nextCur = getCurrencyMeta(el.value).code;
        const resolved = getResolvedFxRate(nextCur, getSelectedExpenseTrip());
        modal.currency = nextCur;
        modal.exchangeRate = nextCur === 'VND' ? '1' : String(resolved.rate);
        modal.rateSource = resolved.source;
        modal.userEditedRate = false;
        renderExpensesPage();
        if (nextCur !== 'VND') {
          syncModalRateFromLiveApi(nextCur, false);
        }
      }
    }
  });
}

function showExpensesPage() {
  plannerState.expenses.isOpen = true;
  plannerState.expenses.modal = null;
  plannerState.expenses.showBudgetEditor = false;

  const trip = getSelectedExpenseTrip();
  renderExpensesPage();
  initFirebaseAuth();

  if (trip) {
    const cur = trip.budgetCurrency || getDefaultCurrencyForDestination(trip.destinationId, trip.destinationName);
    if (cur !== 'VND') {
      fetchLiveExchangeRate(cur).then(() => {
        if (plannerState.expenses.isOpen && !plannerState.expenses.modal && !plannerState.expenses.showBudgetEditor) {
          renderExpensesPage();
        }
      });
    }
  }
}

function hideExpensesPage() {
  plannerState.expenses.isOpen = false;
  plannerState.expenses.modal = null;
  plannerState.expenses.showBudgetEditor = false;
  plannerState.confirmModal = null;
  renderExpensesPage();
}

captureSheetIdFromUrl();
setupEventListeners();
initFirebaseAuth();

window.TripPlannerApp = {
  open: openPlanner,
  close: closePlanner,
  onShow: showPlansPage,
  onHide: hidePlansPage,
  onShowExpenses: showExpensesPage,
  onHideExpenses: hideExpensesPage,
  openAddExpense: () => {
    const trip = getSelectedExpenseTrip();
    if (!trip) {
      setNotice('info', 'Hãy liên kết Google Sheet hoặc lưu ít nhất 1 chuyến đi trong tab Kế hoạch trước khi ghi chi tiêu.');
      return;
    }
    openExpenseModal('add', '');
  },
  startNewTrip,
  isOpen: () => plannerState.isOpen,
};

// If the user landed directly on #/ke-hoach, #/chi-tieu, or opened a ?sheetId=... sync link, render immediately
const initialBridgePage = window.LichNeDongBridge?.getActivePage?.();
if (initialBridgePage === 'plans') {
  showPlansPage(null);
} else if (initialBridgePage === 'expenses') {
  showExpensesPage();
}
