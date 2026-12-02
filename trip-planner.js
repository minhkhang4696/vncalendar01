import { initializeApp, getApps } from 'https://www.gstatic.com/firebasejs/11.6.1/firebase-app.js';
import {
  getAuth,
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
  };
}

function cloneTrip(trip) {
  return {
    ...trip,
    wallet: (trip.wallet || []).map((item) => ({ ...item })),
    itinerary: (trip.itinerary || []).map((item) => ({ ...item })),
    places: (trip.places || []).map((item) => ({ ...item })),
    handbook: (trip.handbook || []).map((item) => ({ ...item })),
  };
}

const plannerState = {
  isOpen: false,
  activeTab: 'wallet', // 'wallet' | 'itinerary' | 'places' | 'handbook'
  placeFilter: 'all',
  showSetupForm: true,
  isGeneratingPlan: false,
  isExtractingDoc: false,
  extractInputText: '',
  walletJsonInput: '',
  walletPromptCopied: false,
  planJsonInput: '',
  planPromptCopied: false,
  showPlanPromptPreview: false,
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
    linkInput: '',
    discoveredFiles: [],
  },

  savedTrips: [], // Array of full trip objects loaded from Google Sheet

  // Feedback banner / toast inside drawer
  notice: null, // { type: 'success' | 'error' | 'info', message: string }

  // Custom confirmation dialog (never window.confirm)
  confirmModal: null, // { title, description, details: string[], confirmLabel, danger?: boolean, onConfirm: async () => void }
};

function setNotice(type, message) {
  plannerState.notice = message ? { type, message } : null;
  renderPlanner();
  if (message && type === 'error') {
    requestAnimationFrame(() => {
      document.getElementById('tp-notice-banner')?.scrollIntoView({ behavior: 'smooth', block: 'nearest' });
    });
  }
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
      if (!config.apiKey || !config.projectId) {
        plannerState.authConfigError = 'Thiếu cấu hình Firebase để đăng nhập Google.';
        plannerState.authInitialized = true;
        renderPlanner();
        return null;
      }

      const app = getApps().length > 0 ? getApps()[0] : initializeApp(config);
      firebaseAuth = getAuth(app);
      googleProvider = new GoogleAuthProvider();
      SCOPES.forEach((scope) => googleProvider.addScope(scope));

      onAuthStateChanged(firebaseAuth, (user) => {
        if (user) {
          plannerState.user = {
            uid: user.uid,
            displayName: user.displayName || user.email || 'Tài khoản Google',
            email: user.email || '',
          };
          if (cachedAccessToken) {
            plannerState.needsAuth = false;
          } else if (!isSigningIn) {
            cachedAccessToken = null;
            plannerState.needsAuth = true;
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

async function handleGoogleSignIn() {
  if (isSigningIn) {
    return;
  }

  let auth = firebaseAuth;
  let provider = googleProvider;

  if (!auth || !provider) {
    plannerState.authLoading = true;
    plannerState.notice = null;
    renderPlanner();
    auth = await initFirebaseAuth();
    provider = googleProvider;
    if (!auth || !provider) {
      plannerState.authLoading = false;
      setNotice('error', plannerState.authConfigError || 'Chưa sẵn sàng đăng nhập Google.');
      return;
    }
  }

  isSigningIn = true;
  plannerState.authLoading = true;
  plannerState.notice = null;

  try {
    // Launch popup synchronously while click gesture is active (before re-rendering DOM)
    const popupPromise = signInWithPopup(auth, provider);
    renderPlanner();

    const result = await popupPromise;
    const credential = GoogleAuthProvider.credentialFromResult(result);
    if (!credential?.accessToken) {
      throw new Error('Không nhận được quyền truy cập Google Sheets từ phiên đăng nhập.');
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

    await discoverAppSpreadsheet();
  } catch (err) {
    const code = err?.code || '';
    if (code === 'auth/popup-closed-by-user' || code === 'auth/cancelled-popup-request') {
      setNotice(
        'info',
        'Cửa sổ đăng nhập Google đã được đóng trước khi hoàn tất. Hãy nhấn lại "Sign in with Google" khi bạn sẵn sàng.'
      );
    } else if (code === 'auth/popup-blocked') {
      setNotice(
        'error',
        'Trình duyệt đang chặn cửa sổ đăng nhập (popup). Hãy cho phép popup cho trang này rồi nhấn lại "Sign in with Google".'
      );
    } else if (code === 'auth/unauthorized-domain') {
      setNotice(
        'error',
        'Tên miền hiện tại chưa được cấp phép đăng nhập Google. Vui lòng mở ứng dụng qua đường dẫn chính thức của AI Studio.'
      );
    } else {
      console.warn('Google Sign-In failed:', code || err?.message || err);
      setNotice('error', err?.message || 'Đăng nhập Google chưa thành công. Vui lòng thử lại.');
    }
  } finally {
    isSigningIn = false;
    plannerState.authLoading = false;
    renderPlanner();
  }
}

async function handleGoogleSignOut() {
  try {
    if (firebaseAuth) {
      await signOut(firebaseAuth);
    }
  } catch (err) {
    console.error('Sign out error:', err);
  }
  cachedAccessToken = null;
  plannerState.user = null;
  plannerState.needsAuth = true;
  plannerState.sheet.needsCreationPrompt = false;
  plannerState.sheet.discoveredFiles = [];
  setNotice('info', 'Đã đăng xuất tài khoản Google. Dữ liệu đang mở vẫn được giữ trên màn hình.');
}

async function googleApiFetch(url, options = {}) {
  if (!cachedAccessToken) {
    plannerState.needsAuth = true;
    renderPlanner();
    throw new Error('Phiên Google Sheets cần đăng nhập lại. Vui lòng nhấn "Sign in with Google".');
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
    plannerState.needsAuth = true;
    renderPlanner();
    throw new Error('Phiên kết nối Google đã hết hạn. Vui lòng nhấn "Sign in with Google" để tiếp tục đồng bộ.');
  }

  const data = await response.json().catch(() => ({}));
  if (!response.ok) {
    const apiMsg = data?.error?.message || `Lỗi Google API (HTTP ${response.status})`;
    throw new Error(apiMsg);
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
  const uid = plannerState.user?.uid;
  if (uid) {
    const scoped = localStorage.getItem(`${LAST_SHEET_ID_PREFIX}${uid}`);
    if (scoped) return scoped;
  }
  return localStorage.getItem(LEGACY_SHEET_ID_KEY) || '';
}

function saveRememberedSheetId(spreadsheetId) {
  const uid = plannerState.user?.uid;
  if (uid) {
    localStorage.setItem(`${LAST_SHEET_ID_PREFIX}${uid}`, spreadsheetId);
  }
  localStorage.setItem(LEGACY_SHEET_ID_KEY, spreadsheetId);
}

function clearRememberedSheetId() {
  const uid = plannerState.user?.uid;
  if (uid) {
    localStorage.removeItem(`${LAST_SHEET_ID_PREFIX}${uid}`);
  }
  localStorage.removeItem(LEGACY_SHEET_ID_KEY);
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
    } catch {
      clearRememberedSheetId();
    }
  }

  // No linked spreadsheet yet — ask the user before creating a new one!
  plannerState.sheet.id = '';
  plannerState.sheet.title = '';
  plannerState.sheet.url = '';
  plannerState.sheet.existingTabNames = [];
  plannerState.sheet.needsCreationPrompt = true;
  plannerState.sheet.isBusy = false;
  plannerState.sheet.busyLabel = '';
  renderPlanner();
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
    setNotice(
      'success',
      `Đã tạo file "${plannerState.sheet.title}" gồm 5 tab trong Google Drive của bạn. Nhấn "Lưu lên Sheet" khi muốn đẩy chuyến đi hiện tại.`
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

  const byTripId = new Map();

  tripRows.forEach((row) => {
    if (!row.trip_id) {
      return;
    }
    byTripId.set(row.trip_id, {
      tripId: row.trip_id,
      title: row.title || row.city || row.destination_name || 'Chuyến đi chưa đặt tên',
      destinationId: row.destination_id || 'vn',
      destinationName: row.destination_name || 'Việt Nam',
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
    }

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
  };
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
    plannerState.isDirty = false;
    plannerState.sheet.lastSyncedAt = plannerState.trip.updatedAt;

    const freshValues = {};
    nextBatchData.forEach((entry, idx) => {
      freshValues[TAB_NAMES[idx]] = entry.values;
    });
    plannerState.savedTrips = parseSavedTripsFromBatch(freshValues);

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
      const bridgeCtx = window.LichNeDongBridge?.getTripContext?.() || {};
      plannerState.trip = createEmptyTrip(bridgeCtx);
      plannerState.isDirty = false;
      plannerState.showSetupForm = true;
    }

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
          dateTime: '10/05/2027 00:05 – 08:00',
          locationOrRoute: 'Tân Sơn Nhất T2 → Narita T1',
          notes: 'Hành lý ký gửi 23kg',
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

async function handleCopyPlanPrompt() {
  const trip = plannerState.trip;
  if (!ISO_DATE_PATTERN.test(trip.startDate)) {
    setNotice('error', 'Vui lòng chọn ngày khởi hành hợp lệ trước khi tạo prompt cho Gemini.');
    return;
  }

  const promptText = buildTripPlanPrompt(trip);
  const copied = await copyTextWithFallback(promptText);
  if (copied) {
    plannerState.planPromptCopied = true;
    setNotice(
      'success',
      'Đã sao chép prompt chuẩn! Hãy mở Gemini, dán và gửi, sau đó sao chép khối JSON Gemini trả về dán vào Bước 2 bên dưới.'
    );
    setTimeout(() => {
      if (plannerState.planPromptCopied) {
        plannerState.planPromptCopied = false;
        renderPlanner();
      }
    }, 2500);
  } else {
    plannerState.showPlanPromptPreview = true;
    setNotice(
      'info',
      'Trình duyệt không cho sao chép tự động. Khung prompt đã được mở bên dưới — hãy bôi đen sao chép rồi dán vào Gemini.'
    );
  }
}

function handleImportPlanJson() {
  try {
    const data = parseGeminiJsonResponse(plannerState.planJsonInput);
    if (!data || typeof data !== 'object' || Array.isArray(data)) {
      throw new Error('Kết quả kế hoạch cần là đối tượng JSON chứa itinerary, places hoặc handbook.');
    }

    const rawItinerary = Array.isArray(data.itinerary) ? data.itinerary : [];
    const rawPlaces = Array.isArray(data.places) ? data.places : [];
    const rawHandbook = Array.isArray(data.handbook) ? data.handbook : [];

    if (rawItinerary.length === 0 && rawPlaces.length === 0 && rawHandbook.length === 0) {
      throw new Error(
        'Khối JSON không chứa dữ liệu itinerary, places hoặc handbook. Hãy dùng prompt ở Bước 1 để Gemini trả về đúng định dạng.'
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

    plannerState.planJsonInput = '';
    plannerState.isDirty = true;
    plannerState.showSetupForm = false;
    plannerState.placeFilter = 'all';
    plannerState.activeTab =
      rawItinerary.length > 0 ? 'itinerary' : rawPlaces.length > 0 ? 'places' : 'handbook';

    setNotice(
      'success',
      `Đã nạp ${rawItinerary.length} mốc lịch trình, ${rawPlaces.length} địa điểm và ${rawHandbook.length} mục cẩm nang từ Gemini (Ví giấy tờ được giữ nguyên). Nhấn "Lưu lên Sheet" để đồng bộ.`
    );
    const bodyEl = document.querySelector('#trip-planner-root .tp-body');
    if (bodyEl) {
      bodyEl.scrollTop = 0;
    }
  } catch (err) {
    setNotice('error', err.message || 'Không thể đọc kết quả JSON từ Gemini.');
  }
}

async function handleCopyWalletPrompt() {
  const rawText = plannerState.extractInputText.trim();
  if (rawText.length < 10) {
    setNotice('error', 'Vui lòng dán nội dung vé máy bay hoặc xác nhận đặt phòng khách sạn (ít nhất 10 ký tự) trước khi tạo prompt.');
    return;
  }

  const promptText = buildWalletExtractPrompt(rawText, plannerState.trip);
  const copied = await copyTextWithFallback(promptText);
  if (copied) {
    plannerState.walletPromptCopied = true;
    setNotice(
      'success',
      'Đã sao chép prompt trích xuất giấy tờ! Hãy mở Gemini, dán và gửi, rồi dán khối JSON trả về vào Bước 2 bên dưới.'
    );
    setTimeout(() => {
      if (plannerState.walletPromptCopied) {
        plannerState.walletPromptCopied = false;
        renderPlanner();
      }
    }, 2500);
  } else {
    setNotice('error', 'Trình duyệt không cho phép sao chép tự động. Vui lòng thử lại hoặc bấm "+ Nhập tay giấy tờ".');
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

    docs.forEach((doc) => {
      const rawType = String(doc.docType ?? doc.doc_type ?? 'Khác').trim();
      plannerState.trip.wallet.push({
        id: createId('wal'),
        docType: DOC_TYPES.includes(rawType) ? rawType : 'Khác',
        title: String(doc.title ?? 'Giấy tờ chuyến đi').trim(),
        bookingCode: String(doc.bookingCode ?? doc.booking_code ?? '').trim(),
        provider: String(doc.provider ?? '').trim(),
        dateTime: String(doc.dateTime ?? doc.date_time ?? '').trim(),
        locationOrRoute: String(doc.locationOrRoute ?? doc.location_or_route ?? '').trim(),
        notes: String(doc.notes ?? doc.note ?? '').trim(),
      });
    });

    plannerState.extractInputText = '';
    plannerState.walletJsonInput = '';
    plannerState.isDirty = true;
    setNotice(
      'success',
      `Đã nạp ${docs.length} mục vào Ví giấy tờ. Bạn có thể bấm "Sửa" để tinh chỉnh hoặc "Lưu lên Sheet" để đồng bộ.`
    );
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
      'Gồm 5 tab chuẩn hóa: Trips, Wallet, Itinerary, Places, Handbook',
      'Bạn có thể mở trực tiếp trên Google Sheets để chỉnh sửa và đồng bộ lại vào ứng dụng bất cứ lúc nào.',
    ],
    confirmLabel: 'Xác nhận tạo Google Sheet',
    danger: false,
    onConfirm: async () => {
      plannerState.confirmModal = null;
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
  const missingTabs = TAB_NAMES.filter((t) => !plannerState.sheet.existingTabNames.includes(t));
  const details = [
    `File đích: ${plannerState.sheet.title}`,
    `Chuyến đi: ${trip.title} (Mã: ${trip.tripId})`,
    `Dữ liệu cập nhật: Ví giấy tờ (${trip.wallet.length} mục) · Lịch trình (${trip.itinerary.length} mốc) · Địa điểm (${trip.places.length} điểm) · Cẩm nang (${trip.handbook.length} mục)`,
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
      await saveCurrentTripToSheetConfirmed();
    },
  };
  renderPlanner();
}

function promptReloadFromSheet() {
  if (!plannerState.sheet.id) {
    return;
  }

  if (!plannerState.isDirty) {
    connectAndLoadSpreadsheet(plannerState.sheet.id);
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
      'Toàn bộ dòng dữ liệu thuộc chuyến đi này trên cả 5 tab của file Google Sheet sẽ bị xóa vĩnh viễn.',
    details: [
      `Chuyến đi: ${trip.title} (Mã: ${trip.tripId})`,
      `Phạm vi xóa: ${trip.wallet.length} giấy tờ · ${trip.itinerary.length} mốc lịch trình · ${trip.places.length} địa điểm · ${trip.handbook.length} mục cẩm nang`,
    ],
    confirmLabel: 'Xác nhận xóa khỏi Sheet',
    danger: true,
    onConfirm: async () => {
      plannerState.confirmModal = null;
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

  const normalized = { ...ed.draft };
  if (ed.tab === 'itinerary') {
    normalized.dayNumber = Math.max(1, Number.parseInt(normalized.dayNumber, 10) || 1);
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
  renderPlanner();
}

// --- Rendering ---
function renderGoogleSignInButtonHtml() {
  return `
    <button
      type="button"
      data-planner-action="google-signin"
      class="gsi-material-button"
      ${plannerState.authLoading ? 'disabled' : ''}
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
          plannerState.authLoading ? 'Đang kết nối Google...' : 'Sign in with Google'
        }</span>
      </div>
    </button>
  `;
}

function renderSheetBarHtml() {
  const { sheet, needsAuth, user, isDirty, savedTrips, trip } = plannerState;
  const isCurrentSavedOnSheet = savedTrips.some((t) => t.tripId === trip.tripId);

  if (needsAuth) {
    return `
      <section class="tp-sheet-bar" aria-label="Kết nối Google Sheets">
        <div class="tp-sheet-bar-info">
          <p class="tp-sheet-bar-title">Lưu & đồng bộ hai chiều với Google Sheets</p>
          <p class="tp-sheet-bar-meta">
            ${
              plannerState.authConfigError
                ? escapeHtml(plannerState.authConfigError)
                : 'Đăng nhập Google để tạo 1 file Sheet chung gồm 5 tab (hỏi trước khi tạo) và chỉnh sửa trực tiếp ngay trên Google Sheets.'
            }
          </p>
        </div>
        <div class="tp-sheet-bar-actions">
          ${renderGoogleSignInButtonHtml()}
        </div>
      </section>
    `;
  }

  if (sheet.needsCreationPrompt && !sheet.id) {
    return `
      <section class="tp-sheet-bar tp-sheet-bar-setup" aria-label="Khởi tạo Google Sheet">
        <div class="tp-sheet-bar-top">
          <div>
            <p class="tp-sheet-bar-title">Chưa có Google Sheet cho tài khoản ${escapeHtml(user?.email || user?.displayName || '')}</p>
            <p class="tp-sheet-bar-meta">Bạn muốn tạo mới file "${escapeHtml(DEFAULT_SHEET_TITLE)}" gồm 5 tab hay liên kết một file Sheet có sẵn?</p>
          </div>
          <button type="button" data-planner-action="google-signout" class="tp-text-btn">Đăng xuất</button>
        </div>

        <div class="tp-sheet-setup-actions">
          <button
            type="button"
            data-planner-action="prompt-create-sheet"
            class="tp-btn-primary"
            ${sheet.isBusy ? 'disabled' : ''}
          >
            ${sheet.isBusy ? escapeHtml(sheet.busyLabel || 'Đang xử lý...') : 'Tạo Google Sheet mới (5 tab)'}
          </button>

          <div class="tp-link-existing-row">
            <input
              type="text"
              value="${escapeHtml(sheet.linkInput)}"
              data-planner-input="sheet-link"
              placeholder="Hoặc dán link / ID Google Sheet có sẵn..."
              aria-label="Link hoặc ID Google Sheet có sẵn"
              class="tp-input"
            />
            <button
              type="button"
              data-planner-action="link-existing-sheet"
              class="tp-btn-secondary"
              ${sheet.isBusy ? 'disabled' : ''}
            >
              Liên kết
            </button>
          </div>
        </div>
      </section>
    `;
  }

  const syncSummaryParts = [
    user?.email || user?.displayName || '',
    sheet.lastSyncedAt ? `Đồng bộ lúc ${formatTimestamp(sheet.lastSyncedAt)}` : '',
    isDirty ? 'Có thay đổi chưa lưu lên Sheet' : isCurrentSavedOnSheet ? 'Đã khớp với Sheet' : 'Bản nháp mới',
  ].filter(Boolean);

  return `
    <section class="tp-sheet-bar" aria-label="Quản lý đồng bộ Google Sheets">
      <div class="tp-sheet-bar-info min-w-0">
        <div class="tp-sheet-title-row">
          <span class="tp-sheet-bar-title truncate">${escapeHtml(sheet.title || DEFAULT_SHEET_TITLE)}</span>
          ${
            sheet.url
              ? `<a
                  href="${escapeHtml(sanitizeHttpsUrl(sheet.url))}"
                  target="_blank"
                  rel="noopener noreferrer"
                  class="tp-sheet-open-link"
                >Mở Google Sheet ↗</a>`
              : ''
          }
        </div>
        <p class="tp-sheet-bar-meta">${escapeHtml(syncSummaryParts.join(' · '))}</p>
      </div>

      <div class="tp-sheet-bar-actions">
        <button
          type="button"
          data-planner-action="prompt-reload-sheet"
          class="tp-btn-secondary"
          ${sheet.isBusy ? 'disabled' : ''}
          title="Đọc lại thay đổi bạn vừa sửa trực tiếp trên Google Sheets"
        >
          Tải từ Sheet
        </button>
        <button
          type="button"
          data-planner-action="prompt-save-sheet"
          class="tp-btn-primary"
          ${sheet.isBusy ? 'disabled' : ''}
        >
          ${sheet.isBusy ? 'Đang đồng bộ...' : isDirty ? 'Lưu lên Sheet *' : 'Lưu lên Sheet'}
        </button>
        ${
          isCurrentSavedOnSheet
            ? `<button
                type="button"
                data-planner-action="prompt-delete-trip"
                class="tp-btn-danger-ghost"
                ${sheet.isBusy ? 'disabled' : ''}
              >Xóa chuyến</button>`
            : ''
        }
        <button type="button" data-planner-action="open-sheet-setup" class="tp-text-btn">Đổi Sheet</button>
        <button type="button" data-planner-action="google-signout" class="tp-text-btn">Đăng xuất</button>
      </div>
    </section>
  `;
}

function renderTripSwitcherHtml() {
  const { savedTrips, trip } = plannerState;
  const tripExistsInSaved = savedTrips.some((t) => t.tripId === trip.tripId);

  const options = [];
  if (!tripExistsInSaved) {
    options.push(
      `<option value="${escapeHtml(trip.tripId)}" selected>Bản nháp hiện tại · ${escapeHtml(trip.title)}</option>`
    );
  }
  savedTrips.forEach((item) => {
    const selected = item.tripId === trip.tripId ? 'selected' : '';
    const dateLabel = item.startDate
      ? `${formatShortViDate(item.startDate)}${item.endDate && item.endDate !== item.startDate ? `–${formatShortViDate(item.endDate)}` : ''}`
      : '';
    options.push(
      `<option value="${escapeHtml(item.tripId)}" ${selected}>${escapeHtml(item.title)}${dateLabel ? ` (${dateLabel})` : ''}</option>`
    );
  });
  options.push('<option value="__NEW__">+ Tạo chuyến đi mới từ lịch đang chọn</option>');

  return `
    <div class="tp-trip-switcher">
      <label for="tp-trip-select" class="sr-only">Chọn chuyến đi</label>
      <select id="tp-trip-select" data-planner-select="switch-trip" class="tp-select tp-trip-select">
        ${options.join('')}
      </select>
      <button
        type="button"
        data-planner-action="toggle-setup-form"
        class="tp-btn-secondary"
      >
        ${plannerState.showSetupForm ? 'Thu gọn form Gemini' : 'Tùy chỉnh & Tạo bằng Gemini'}
      </button>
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
            ${TRAVELER_OPTIONS.map(
              (opt) => `<option value="${escapeHtml(opt)}" ${trip.travelers === opt ? 'selected' : ''}>${escapeHtml(opt)}</option>`
            ).join('')}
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

      <div class="tp-gemini-steps">
        <div class="tp-step-block">
          <div class="tp-step-head">
            <span class="tp-step-title">Bước 1. Sao chép prompt chuẩn & gửi sang Google Gemini</span>
            <button type="button" data-planner-action="toggle-plan-prompt-preview" class="tp-text-btn">
              ${plannerState.showPlanPromptPreview ? 'Ẩn prompt' : 'Xem trước prompt'}
            </button>
          </div>
          <div class="tp-step-actions">
            <button type="button" data-planner-action="copy-plan-prompt" class="tp-btn-primary">
              ${plannerState.planPromptCopied ? 'Đã sao chép prompt ✓' : 'Sao chép prompt cho Gemini'}
            </button>
            <a
              href="https://gemini.google.com/app"
              target="_blank"
              rel="noopener noreferrer"
              class="tp-btn-secondary"
            >
              Mở Google Gemini ↗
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
              Nạp Lịch trình, Địa điểm & Cẩm nang
            </button>
            ${
              plannerState.planJsonInput
                ? `<button type="button" data-planner-action="clear-plan-json" class="tp-text-btn">Xóa ô dán</button>`
                : ''
            }
          </div>
        </div>
      </div>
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

function renderWalletTabHtml() {
  const items = plannerState.trip.wallet;
  return `
    <div class="tp-tab-section">
      <div class="tp-extract-box">
        <div class="tp-extract-head">
          <div>
            <h4 class="tp-sub-heading">Trích xuất Ví giấy tờ bằng Google Gemini (không cần API key)</h4>
            <p class="tp-panel-sub">Dán nội dung vé máy bay hoặc xác nhận khách sạn → sao chép prompt sang Gemini → dán kết quả JSON trở lại để tự tạo thẻ giấy tờ.</p>
          </div>
        </div>
        <textarea
          rows="3"
          data-planner-input="extract-text"
          placeholder="Bước 1: Dán email xác nhận vé máy bay / booking khách sạn vào đây (VD: Vietnam Airlines VN300, PNR K8M9P2, SGN → NRT...)"
          class="tp-textarea"
        >${escapeHtml(plannerState.extractInputText)}</textarea>
        <div class="tp-extract-actions">
          <button type="button" data-planner-action="copy-wallet-prompt" class="tp-btn-primary">
            ${plannerState.walletPromptCopied ? 'Đã sao chép prompt ✓' : '1. Sao chép prompt trích xuất'}
          </button>
          <a
            href="https://gemini.google.com/app"
            target="_blank"
            rel="noopener noreferrer"
            class="tp-btn-secondary"
          >
            Mở Gemini ↗
          </a>
          <button type="button" data-planner-action="open-editor" data-tab="wallet" class="tp-btn-secondary">
            + Nhập tay giấy tờ
          </button>
        </div>

        <div class="tp-wallet-import-row">
          <textarea
            rows="2"
            data-planner-input="wallet-json"
            placeholder="Bước 2: Dán khối JSON kết quả từ Gemini vào đây..."
            class="tp-textarea tp-mono"
          >${escapeHtml(plannerState.walletJsonInput)}</textarea>
          <div class="tp-extract-actions">
            <button type="button" data-planner-action="import-wallet-json" class="tp-btn-dark">
              2. Nạp vào Ví giấy tờ
            </button>
          </div>
        </div>
      </div>

      ${renderItemEditorHtml('wallet')}

      ${
        items.length === 0
          ? `
            <div class="tp-empty">
              <p class="tp-empty-title">Ví giấy tờ chưa có mục nào</p>
              <p class="tp-empty-sub">Sau khi đặt vé hoặc khách sạn, hãy dán nội dung xác nhận ở khung trên để Gemini trích xuất, hoặc bấm "+ Nhập tay giấy tờ".</p>
            </div>
          `
          : `
            <div class="tp-list">
              ${items
                .map((item) => {
                  const metaParts = [item.docType, item.provider, item.dateTime].filter(Boolean);
                  const isCopied = plannerState.copiedCodeId === item.id;
                  return `
                    <article class="tp-item-row">
                      <div class="tp-item-main">
                        <p class="tp-item-meta">${escapeHtml(metaParts.join(' · '))}</p>
                        <h4 class="tp-item-title">${escapeHtml(item.title)}</h4>
                        ${
                          item.locationOrRoute
                            ? `<p class="tp-item-detail">${escapeHtml(item.locationOrRoute)}</p>`
                            : ''
                        }
                        ${item.notes ? `<p class="tp-item-note">${escapeHtml(item.notes)}</p>` : ''}
                      </div>
                      <div class="tp-item-aside">
                        ${
                          item.bookingCode
                            ? `
                              <div class="tp-code-box">
                                <span class="tp-code-label">Mã đặt chỗ</span>
                                <div class="tp-code-row">
                                  <span class="tp-code-val">${escapeHtml(item.bookingCode)}</span>
                                  <button
                                    type="button"
                                    data-planner-action="copy-code"
                                    data-code="${escapeHtml(item.bookingCode)}"
                                    data-item-id="${escapeHtml(item.id)}"
                                    class="tp-text-btn"
                                  >${isCopied ? 'Đã chép' : 'Chép'}</button>
                                </div>
                              </div>
                            `
                            : ''
                        }
                        <div class="tp-row-actions">
                          <button type="button" data-planner-action="edit-item" data-tab="wallet" data-item-id="${escapeHtml(item.id)}" class="tp-text-btn">Sửa</button>
                          <button type="button" data-planner-action="delete-item" data-tab="wallet" data-item-id="${escapeHtml(item.id)}" class="tp-text-btn tp-text-danger">Xóa</button>
                        </div>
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

function renderItineraryTabHtml() {
  if (plannerState.isGeneratingPlan) {
    return renderLoadingSkeletonHtml('Google Gemini đang xây dựng lịch trình theo từng ngày...');
  }

  const items = plannerState.trip.itinerary;
  const groups = new Map();
  items.forEach((item) => {
    const key = `${item.dayNumber || 1}|${item.date || ''}`;
    if (!groups.has(key)) {
      groups.set(key, { dayNumber: item.dayNumber || 1, date: item.date || '', items: [] });
    }
    groups.get(key).items.push(item);
  });
  const sortedGroups = Array.from(groups.values()).sort((a, b) => a.dayNumber - b.dayNumber);

  return `
    <div class="tp-tab-section">
      <div class="tp-section-toolbar">
        <p class="tp-panel-sub">
          ${
            plannerState.trip.summary
              ? escapeHtml(plannerState.trip.summary)
              : 'Sắp xếp hoạt động từng ngày theo cụm địa lý và khung giờ né đông.'
          }
        </p>
        <button type="button" data-planner-action="open-editor" data-tab="itinerary" class="tp-btn-secondary">
          + Thêm hoạt động
        </button>
      </div>

      ${renderItemEditorHtml('itinerary')}

      ${
        sortedGroups.length === 0
          ? `
            <div class="tp-empty">
              <p class="tp-empty-title">Chưa có lịch trình chi tiết</p>
              <p class="tp-empty-sub">Sao chép prompt ở mục phía trên sang Google Gemini rồi dán kết quả JSON vào ứng dụng để tự điền Lịch trình, Địa điểm và Cẩm nang.</p>
              <button type="button" data-planner-action="focus-plan-setup" class="tp-btn-primary">
                Sao chép prompt cho Gemini
              </button>
            </div>
          `
          : `
            <div class="tp-day-groups">
              ${sortedGroups
                .map(
                  (group) => `
                    <div class="tp-day-group">
                      <div class="tp-day-header">
                        <span class="tp-day-title">Ngày ${group.dayNumber}</span>
                        ${group.date ? `<span class="tp-day-date">${escapeHtml(formatViDate(group.date))}</span>` : ''}
                      </div>
                      <div class="tp-list">
                        ${group.items
                          .map((item) => {
                            const meta = [item.timeSlot, item.location, item.estimatedCost].filter(Boolean);
                            return `
                              <article class="tp-item-row">
                                <div class="tp-item-main">
                                  <p class="tp-item-meta">${escapeHtml(meta.join(' · '))}</p>
                                  <h4 class="tp-item-title">${escapeHtml(item.activity)}</h4>
                                  ${item.notes ? `<p class="tp-item-note">${escapeHtml(item.notes)}</p>` : ''}
                                </div>
                                <div class="tp-row-actions">
                                  <button type="button" data-planner-action="edit-item" data-tab="itinerary" data-item-id="${escapeHtml(item.id)}" class="tp-text-btn">Sửa</button>
                                  <button type="button" data-planner-action="delete-item" data-tab="itinerary" data-item-id="${escapeHtml(item.id)}" class="tp-text-btn tp-text-danger">Xóa</button>
                                </div>
                              </article>
                            `;
                          })
                          .join('')}
                      </div>
                    </div>
                  `
                )
                .join('')}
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

function renderPlanner() {
  const root = document.getElementById('trip-planner-root');
  if (!root) {
    return;
  }

  if (!plannerState.isOpen) {
    root.innerHTML = '';
    return;
  }

  const existingBody = root.querySelector('.tp-body');
  const wasAlreadyOpen = Boolean(existingBody);
  const prevScrollTop = existingBody ? existingBody.scrollTop : 0;

  const trip = plannerState.trip;
  const dateRange = trip.startDate
    ? `${formatViDate(trip.startDate)}${trip.endDate && trip.endDate !== trip.startDate ? ` – ${formatViDate(trip.endDate)}` : ''}`
    : 'Chưa chọn ngày';

  const tabs = [
    { id: 'wallet', label: `Ví giấy tờ (${trip.wallet.length})` },
    { id: 'itinerary', label: `Lịch trình (${trip.itinerary.length})` },
    { id: 'places', label: `Địa điểm (${trip.places.length})` },
    { id: 'handbook', label: `Cẩm nang (${trip.handbook.length})` },
  ];

  let tabContentHtml = '';
  if (plannerState.activeTab === 'wallet') {
    tabContentHtml = renderWalletTabHtml();
  } else if (plannerState.activeTab === 'itinerary') {
    tabContentHtml = renderItineraryTabHtml();
  } else if (plannerState.activeTab === 'places') {
    tabContentHtml = renderPlacesTabHtml();
  } else {
    tabContentHtml = renderHandbookTabHtml();
  }

  root.innerHTML = `
    <div class="tp-backdrop" data-backdrop="true" data-planner-action="close-planner" role="presentation">
      <aside class="tp-drawer ${wasAlreadyOpen ? '' : 'is-entering'}" role="dialog" aria-modal="true" aria-labelledby="tp-drawer-heading">
        <header class="tp-header">
          <div class="min-w-0">
            <h2 id="tp-drawer-heading" class="tp-title">${escapeHtml(trip.title || 'Lập kế hoạch chuyến đi')}</h2>
            <p class="tp-meta">
              ${escapeHtml(
                [trip.destinationName, dateRange, trip.travelers, trip.budgetLevel].filter(Boolean).join(' · ')
              )}
            </p>
          </div>
          <button
            type="button"
            data-planner-action="close-planner"
            class="flight-close-btn"
            aria-label="Đóng không gian lập kế hoạch"
          >
            <svg class="w-4 h-4" fill="none" viewBox="0 0 24 24" stroke="currentColor" stroke-width="2.2" aria-hidden="true">
              <path stroke-linecap="round" stroke-linejoin="round" d="M6 18L18 6M6 6l12 12" />
            </svg>
          </button>
        </header>

        <div class="tp-body">
          ${renderSheetBarHtml()}
          ${renderTripSwitcherHtml()}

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

          ${renderSetupFormHtml()}

          <section class="tp-workspace" aria-label="Nội dung kế hoạch chuyến đi">
            <div class="tp-tabs" role="tablist" aria-label="Các phân khu kế hoạch">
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

            <div class="tp-tab-panel">
              ${tabContentHtml}
            </div>
          </section>
        </div>

        ${renderConfirmModalHtml()}
      </aside>
    </div>
  `;

  if (wasAlreadyOpen) {
    const nextBody = root.querySelector('.tp-body');
    if (nextBody) {
      nextBody.scrollTop = prevScrollTop;
    }
  }
}

// --- Open / Close Public API ---
function openPlanner(context = {}) {
  const bridgeContext = window.LichNeDongBridge?.getTripContext?.() || {};
  const merged = { ...bridgeContext, ...context };

  // Check if an existing saved trip matches the selected dates & destination
  const existingMatch =
    merged.startDate && plannerState.savedTrips.length > 0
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

  plannerState.isOpen = true;
  plannerState.editor = null;
  plannerState.notice = null;
  document.body.classList.add('flight-drawer-open');
  renderPlanner();
  initFirebaseAuth();
}

function closePlanner() {
  plannerState.isOpen = false;
  plannerState.confirmModal = null;
  document.body.classList.remove('flight-drawer-open');
  renderPlanner();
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
      case 'close-planner': {
        if (target.hasAttribute('data-backdrop') && event.target !== target) {
          break;
        }
        closePlanner();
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
      case 'open-sheet-setup': {
        plannerState.sheet.id = '';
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
        connectAndLoadSpreadsheet(parsedId);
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
      case 'copy-plan-prompt': {
        handleCopyPlanPrompt();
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
        handleCopyPlanPrompt();
        break;
      }
      case 'copy-wallet-prompt': {
        handleCopyWalletPrompt();
        break;
      }
      case 'import-wallet-json': {
        handleImportWalletJson();
        break;
      }
      case 'switch-tab': {
        const nextTab = target.getAttribute('data-tab');
        if (nextTab) {
          plannerState.activeTab = nextTab;
          plannerState.editor = null;
          renderPlanner();
        }
        break;
      }
      case 'set-place-filter': {
        plannerState.placeFilter = target.getAttribute('data-filter') || 'all';
        renderPlanner();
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
      if (tripField === 'title') {
        const heading = document.getElementById('tp-drawer-heading');
        if (heading) heading.textContent = el.value || 'Lập kế hoạch chuyến đi';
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
    if (selectAction === 'switch-trip') {
      const val = el.value;
      if (val === '__NEW__') {
        const bridgeCtx = window.LichNeDongBridge?.getTripContext?.() || {};
        plannerState.trip = createEmptyTrip(bridgeCtx);
        plannerState.isDirty = false;
        plannerState.showSetupForm = true;
        plannerState.editor = null;
        renderPlanner();
      } else {
        const found = plannerState.savedTrips.find((t) => t.tripId === val);
        if (found) {
          plannerState.trip = cloneTrip(found);
          plannerState.isDirty = false;
          plannerState.showSetupForm = plannerState.trip.itinerary.length === 0;
          plannerState.editor = null;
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
      plannerState.isDirty = true;
      renderPlanner();
      return;
    }

    const editorField = el.getAttribute('data-editor-field');
    if (editorField && plannerState.editor) {
      plannerState.editor.draft[editorField] = el.value;
    }
  });

  document.addEventListener('keydown', (event) => {
    if (event.key !== 'Escape' || !plannerState.isOpen) {
      return;
    }
    event.preventDefault();
    if (plannerState.confirmModal) {
      plannerState.confirmModal = null;
      renderPlanner();
    } else {
      closePlanner();
    }
  });
}

setupEventListeners();
initFirebaseAuth();

window.TripPlannerApp = {
  open: openPlanner,
  close: closePlanner,
  isOpen: () => plannerState.isOpen,
};
