// ===== GAS設定 =====
// ↓ GASウェブアプリURLをここに貼り付け ↓
const GAS_URL = 'https://script.google.com/macros/s/AKfycbzf3iBSe2IFIeJJgaGxd4_MeFVErRnKdS2Y9C4xkPA1d6If5dgKhm-rjRAwqtYE6CotCA/exec';

// お客様アプリの行き先。**2026-09-22 に GAS からサーバーへ向けた。**
//
// それまでは アプリ → GAS → サーバー の2段だった。GAS を窓口に残したのは、
// 管理アプリも同じ GAS を見ていて、片方だけ移すと「正」が2つできるため
// （2026-09-05 に実際にお知らせが 91件 と 88件 でずれていた）。
// 管理画面を Django に移し終えたので、その理由が無くなった。
//
// **2段だと、Google の中の名前引きが失敗するとお客様が入れない。**
// 9/15 に90分、9/17〜21 も続けて起きた。9/20 の夜はお客様の書き込みも2回落ちている。
// ブラウザから直に呼べば、その道を通らない。速くもなる（1.6秒 → 1秒以下）。
//
// 住所も札も変えていないので、**お客様の入れ直し・ログインし直しは要らない。**
const API_URL = 'https://mayumi-api.tail8efe0d.ts.net/api';

// サーバーに届かないときだけ、前の道（GAS）で読む。
// **読むときだけ。**書き込みで二度送ると、注文が重なるおそれがある。
// GAS は読みに失敗しても「6時間以内の前回の答え」を返すので、真っ白よりましになる。
const 読みの予備 = GAS_URL;
const CURRENT_WEB_BUNDLE_VERSION = '2026.04.27.78';
const APP_RUNTIME_CONFIG_STORAGE_KEY = 'mayumi_app_runtime_config';
const DEFAULT_APP_RUNTIME_CONFIG = Object.freeze({
  latestAppVersion: '1.1.1',
  minimumSupportedVersion: '0.0.0',
  iosStoreUrl: '',
  updateTitle: 'アップデートが必要です',
  updateMessage: 'このアプリを引き続き利用するには、最新版へアップデートしてください。',
  webBundleVersion: CURRENT_WEB_BUNDLE_VERSION
});
let currentAppRuntimeConfig = { ...DEFAULT_APP_RUNTIME_CONFIG };
let currentInstalledAppInfo = { version: '', build: '', bundleId: '', isNative: false, source: 'unknown' };
let currentRequiredUpdateUrl = '';

let USER_MENUS = [];

// 別の方がこの端末でお入りになったときに片付ける、個人のものだけの一覧。
// 1か所にまとめておかないと足し忘れる（スタンプ履歴の取りこぼしがあった）。
// 消えるのは端末の控えだけで、サーバーの記録には触らない。
const 前の方の持ち物_ = [
  'mayumi_profile', 'member_id',
  'mayumi_stamp', 'mayumi_stamp_card', 'mayumi_stamp_history',
  'mayumi_last_stamp_date', 'mayumi_last_stamp_at', 'mayumi_stamp_10_date',
  'mayumi_earned_rewards',
  'mayumi_avatar', 'mayumi_avatar_url', 'mayumi_banner',
  'mayumi_support_chat_history', 'mayumi_support_chat_topic',
  'last_seen_blog_hash', 'last_seen_calendar_hash',
  'last_seen_notices_hash', 'last_seen_product_hash'
];

let _profile = null;
try { _profile = JSON.parse(localStorage.getItem('mayumi_profile') || 'null'); } catch (e) { }
// 入口の画面でログインした方に、ここでもう一度会員登録をお願いしない。
// 入口が預かっているお名前と会員IDから、この端末の記録を用意しておく。
// 電話番号などの残りは、マイページを開いたときに本体から取り直す。
//
// 端末に残っている記録が、いま入口にお入りの方のものとは限らない。
// 以前は「記録が無いときだけ」入口から用意していたため、前にこの端末で
// 使われた方（テスト用の会員など）の記録がそのまま残り、その方の
// スタンプやお名前が出てしまっていた。会員IDが違えば捨てる。
// この端末の記録がどなたのものかを覚えておく印。
// プロフィールの会員IDだけを見ていたが、スタンプの個数などは
// プロフィールとは別のところに入っており、持ち主が分からなかった。
// 分からないものを画面に出すと、開いた瞬間に別の方の個数が見えてしまう。
const 記録の持ち主の印_ = 'mayumi_records_owner';

try {
  const launcher = JSON.parse(localStorage.getItem('mayumi_launcher_session') || 'null');
  const 入口の会員 = launcher && launcher.memberId ? String(launcher.memberId) : '';
  const 記録の持ち主 = String(localStorage.getItem(記録の持ち主の印_) || '');
  // 持ち主が分からない記録も捨てる。印を付け始めたのが途中からなので、
  // それ以前からある端末は「不明」になる。素通りさせると前の方の個数が出る。
  // 捨てても、サーバーからご本人の記録がすぐ入るので失われるものはない。
  if (入口の会員 && 記録の持ち主 !== 入口の会員) {
    前の方の持ち物_.forEach(function (key) {
      try { localStorage.removeItem(key); } catch (e) { /* 消せなくても続ける */ }
    });
    _profile = null;
    try { localStorage.setItem(記録の持ち主の印_, 入口の会員); } catch (e) { }
  }
} catch (e) { /* プライベートモードでは読めない */ }

if (!_profile) {
  try {
    const launcher = JSON.parse(localStorage.getItem('mayumi_launcher_session') || 'null');
    if (launcher && launcher.name && launcher.memberId) {
      _profile = {
        name: launcher.name,
        kana: launcher.kana || '',
        phone: '',
        birthday: '',
        address: '',
        regDate: '',
        memberId: launcher.memberId
      };
      localStorage.setItem('mayumi_profile', JSON.stringify(_profile));
      localStorage.setItem('member_id', launcher.memberId);
    }
  } catch (e) { /* プライベートモードでは読み書きできない */ }
}
let CUSTOMER_NAME = _profile && _profile.name ? _profile.name : '';
let stampCount = 0;
try { stampCount = parseInt(localStorage.getItem('mayumi_stamp') || '0') || 0; } catch (e) { }
let stampCardNum = 1;
try { stampCardNum = parseInt(localStorage.getItem('mayumi_stamp_card') || '1') || 1; } catch (e) { }
let STAMP_REWARD_CONFIG = [];
let CURRENT_MONTHLY_REWARD = null;
const STAMP_HISTORY_STORAGE_KEY = 'mayumi_stamp_history';
const LAST_STAMP_AT_STORAGE_KEY = 'mayumi_last_stamp_at';
let EARNED_REWARDS = [];
try { EARNED_REWARDS = JSON.parse(localStorage.getItem('mayumi_earned_rewards') || '[]'); } catch (e) { }
let STAMP_HISTORY = [];
try { STAMP_HISTORY = JSON.parse(localStorage.getItem(STAMP_HISTORY_STORAGE_KEY) || '[]'); } catch (e) { }
let cart = [], orders = [];
let isOrderSubmitting = false;
let isCancelSubmitting = false;
let isReceiptSubmitting = false;
let selectedPay = null, currentProdIdx = null, modalQty = 1;
let cancelOrderId = null;
let receiptSubmittingOrderId = null;
let blogItems = [];
let allBlogCategories = [];
let pushNotices = [];
let isDataLoaded = false;
let supportFaqItems = [];
let supportChatHistory = [];
let isSupportChatSending = false;
try { supportChatHistory = JSON.parse(localStorage.getItem('mayumi_support_chat_history') || '[]'); } catch (e) { }
let lastSupportTopic = '';
if (supportChatHistory.length) {
  try { lastSupportTopic = localStorage.getItem('mayumi_support_chat_topic') || ''; } catch (e) { }
}
let activeAppDialogResolver = null;
let lastSyncedRewardStatus = null;
let isRewardGachaDrawing = false;
let lastRewardGachaResult = null;
let calendarData = [];
let calendarLoaded = false;
let currentMonthDate = new Date();
let selectedDate = new Date();
const PASSCODE_SET_STORAGE_KEY = 'mayumi_passcode_set';
const LOCAL_PASSCODE_HASH_STORAGE_KEY = 'mayumi_local_passcode_hash';
const PASSCODE_LOGIN_ENABLED_STORAGE_KEY = 'mayumi_passcode_login_enabled';
const PASSCODE_SKIP_ONCE_SESSION_KEY = 'mayumi_passcode_skip_once';
const UPDATE_RESTORE_PAGE_SESSION_KEY = 'mayumi_update_restore_page';
const UPDATE_RELOAD_TARGET_SESSION_KEY = 'mayumi_update_reload_target';
const PASSCODE_RESUME_LOCK_DELAY_MS = 1500;
const SECURE_STORE_DB_NAME = 'mayumi_secure_store';
const SECURE_STORE_NAME = 'kv';
const SECURE_STORE_VERSION = 1;
const SECURE_PASSCODE_HASH_KEY = 'local_passcode_hash';
const DEVICE_SESSION_ID_STORAGE_KEY = 'mayumi_device_session_id';
const RETRY_QUEUE_STORAGE_KEY = 'mayumi_retry_queue';
const FAVORITES_STORAGE_KEY = 'mayumi_favorites';
const ITEM_SEEN_STORAGE_KEY = 'mayumi_seen_items';
const ITEM_SEEN_BASELINE_STORAGE_KEY = 'mayumi_seen_items_initialized';
const ACCESSIBILITY_STORAGE_KEY = 'mayumi_accessibility';
const UPDATE_BANNER_DISMISSED_AT_STORAGE_KEY = 'mayumi_update_banner_dismissed_at';
const APP_INSTALL_CONTEXT_STORAGE_KEY = 'mayumi_install_context';
const DEVICE_SESSIONS_CACHE_STORAGE_KEY = 'mayumi_device_sessions_cache';
const RETRY_QUEUE_MAX = 30;
const RETRYABLE_ACTIONS = {
  order: true,
  updateUser: true,
  syncUserRewardStatus: true,
  syncUserDeviceSession: true,
  removeUserDeviceSession: true,
  unsubscribePush: true
};
let isPasscodeAuthenticated = false;
let initAppStarted = false;
let appHiddenAt = 0;
let currentUserDevices = [];
let currentDeviceSessionId = '';
let secureStoreDbPromise = null;
let cachedLocalPasscodeHash = '';
let retryQueueBusy = false;
let appUpdateContext = {
  needsReload: false,
  waitingServiceWorker: false,
  message: '',
  webBundleVersion: '',
  reloadStarted: false,
  reloadTimerId: 0
};
let itemSeenState = readJsonStorage(ITEM_SEEN_STORAGE_KEY, {});
let favoriteEntries = readJsonStorage(FAVORITES_STORAGE_KEY, []);
let accessibilitySettings = Object.assign({
  textSize: 'standard',
  highContrast: false
}, readJsonStorage(ACCESSIBILITY_STORAGE_KEY, {}));
const DEFAULT_REWARD_GACHA_PRIZE_POOL = Object.freeze([
  { key: 'A', rankLabel: 'A賞', rewardName: 'A賞プレゼント', capsuleColor: '#f5cb6c', accentColor: '#b0791b', message: 'お楽しみプレゼントをご用意しています。', weight: 5 },
  { key: 'B', rankLabel: 'B賞', rewardName: 'B賞プレゼント', capsuleColor: '#f3b7c9', accentColor: '#b86282', message: 'お楽しみプレゼントをご用意しています。', weight: 15 },
  { key: 'C', rankLabel: 'C賞', rewardName: 'C賞プレゼント', capsuleColor: '#b9d8a7', accentColor: '#628f58', message: 'お楽しみプレゼントをご用意しています。', weight: 30 },
  { key: 'D', rankLabel: 'D賞', rewardName: 'D賞プレゼント', capsuleColor: '#b9d9f3', accentColor: '#547fa2', message: 'お楽しみプレゼントをご用意しています。', weight: 50 }
]);
const REWARD_GACHA_RANK_KEYS = ['A', 'B', 'C', 'D'];
let REWARD_GACHA_PRIZE_POOL = cloneRewardGachaPrizePool(DEFAULT_REWARD_GACHA_PRIZE_POOL);
let lastHandledIncomingUrl = '';
let lastHandledIncomingUrlAt = 0;
let nativeDeepLinkListenerReady = false;
let pendingIncomingStampAction = null;

function readJsonStorage(key, fallbackValue) {
  try {
    const raw = localStorage.getItem(key);
    if (!raw) return fallbackValue;
    const parsed = JSON.parse(raw);
    return parsed == null ? fallbackValue : parsed;
  } catch (e) {
    return fallbackValue;
  }
}

function writeJsonStorage(key, value) {
  try {
    localStorage.setItem(key, JSON.stringify(value));
  } catch (e) { }
}

function removeStoredValue(key) {
  try {
    localStorage.removeItem(key);
  } catch (e) { }
}

function readSessionValue(key) {
  try {
    return sessionStorage.getItem(key) || '';
  } catch (e) {
    return '';
  }
}

function writeSessionValue(key, value) {
  try {
    sessionStorage.setItem(key, String(value || ''));
  } catch (e) { }
}

function removeSessionValue(key) {
  try {
    sessionStorage.removeItem(key);
  } catch (e) { }
}

function openSecureStoreDb() {
  if (!('indexedDB' in window)) return Promise.resolve(null);
  if (secureStoreDbPromise) return secureStoreDbPromise;
  secureStoreDbPromise = new Promise(function (resolve) {
    try {
      const request = indexedDB.open(SECURE_STORE_DB_NAME, SECURE_STORE_VERSION);
      request.onupgradeneeded = function () {
        const db = request.result;
        if (!db.objectStoreNames.contains(SECURE_STORE_NAME)) {
          db.createObjectStore(SECURE_STORE_NAME);
        }
      };
      request.onsuccess = function () {
        resolve(request.result);
      };
      request.onerror = function () {
        resolve(null);
      };
    } catch (e) {
      resolve(null);
    }
  });
  return secureStoreDbPromise;
}

async function secureStoreGet(key) {
  const db = await openSecureStoreDb();
  if (!db) return '';
  return new Promise(function (resolve) {
    try {
      const tx = db.transaction(SECURE_STORE_NAME, 'readonly');
      const store = tx.objectStore(SECURE_STORE_NAME);
      const request = store.get(key);
      request.onsuccess = function () {
        resolve(String(request.result || ''));
      };
      request.onerror = function () {
        resolve('');
      };
    } catch (e) {
      resolve('');
    }
  });
}

async function secureStoreSet(key, value) {
  const db = await openSecureStoreDb();
  if (!db) return false;
  return new Promise(function (resolve) {
    try {
      const tx = db.transaction(SECURE_STORE_NAME, 'readwrite');
      tx.objectStore(SECURE_STORE_NAME).put(String(value || ''), key);
      tx.oncomplete = function () { resolve(true); };
      tx.onerror = function () { resolve(false); };
    } catch (e) {
      resolve(false);
    }
  });
}

async function initSecureLocalStore() {
  const storedHash = await secureStoreGet(SECURE_PASSCODE_HASH_KEY);
  if (storedHash) {
    cachedLocalPasscodeHash = storedHash;
    return cachedLocalPasscodeHash;
  }
  try {
    const legacyHash = String(localStorage.getItem(LOCAL_PASSCODE_HASH_STORAGE_KEY) || '');
    if (legacyHash) {
      cachedLocalPasscodeHash = legacyHash;
      await secureStoreSet(SECURE_PASSCODE_HASH_KEY, legacyHash);
      localStorage.removeItem(LOCAL_PASSCODE_HASH_STORAGE_KEY);
    }
  } catch (e) { }
  return cachedLocalPasscodeHash;
}

function getCurrentPlatformName() {
  try {
    if (window.Capacitor && typeof Capacitor.getPlatform === 'function') {
      return Capacitor.getPlatform();
    }
  } catch (e) { }
  if (window.Capacitor && Capacitor.Plugins && Capacitor.Plugins.PushNotifications) {
    return 'ios';
  }
  return 'web';
}

function isLikelyCapacitorRuntime() {
  const href = window.location && window.location.href ? String(window.location.href) : '';
  const ua = navigator && navigator.userAgent ? String(navigator.userAgent) : '';
  // capacitor:// は確実にネイティブアプリ。Capacitor文字列はUAに含まれる場合がある。
  // window.Capacitor が存在し、かつ window.Capacitor.isNative が true なら確実に実機。
  return href.startsWith('capacitor://') ||
    ua.includes('Capacitor') ||
    (window.Capacitor && window.Capacitor.isNative === true);
}

async function waitForCapacitorPushPlugin(timeoutMs) {
  if (!isLikelyCapacitorRuntime()) return null;
  const deadline = Date.now() + Math.max(0, timeoutMs || 0);
  do {
    if (window.Capacitor && Capacitor.Plugins && Capacitor.Plugins.PushNotifications) {
      return Capacitor.Plugins.PushNotifications;
    }
    if (Date.now() >= deadline) break;
    await new Promise(function (resolve) { setTimeout(resolve, 100); });
  } while (true);
  return null;
}

function isNativeAppRuntime() {
  return getCurrentPlatformName() !== 'web';
}

function getCameraPermissionDeviceLabel() {
  const ua = navigator && navigator.userAgent ? String(navigator.userAgent) : '';
  const platform = getCurrentPlatformName();
  if (platform === 'ios' || /iPhone|iPad|iPod/i.test(ua)) return 'iPhone';
  if (platform === 'android' || /Android/i.test(ua)) return 'Android';
  return '端末';
}

function getCameraPermissionTargetLabel() {
  if (isLikelyCapacitorRuntime()) {
    return 'アプリ';
  }
  const ua = navigator && navigator.userAgent ? String(navigator.userAgent) : '';
  if (/iPhone|iPad|iPod/i.test(ua)) return 'Safari';
  if (/Android/i.test(ua)) return 'Chrome';
  return 'ブラウザ';
}

async function getCameraPermissionState() {
  try {
    if (!navigator.permissions || typeof navigator.permissions.query !== 'function') {
      return 'unknown';
    }
    const status = await navigator.permissions.query({ name: 'camera' });
    if (status && typeof status.state === 'string') {
      return status.state;
    }
  } catch (e) {
    console.log('camera permission query unsupported:', e);
  }
  return 'unknown';
}

async function openCameraPermissionSettings() {
  try {
    const appPlugin = window.Capacitor && Capacitor.Plugins ? Capacitor.Plugins.App : null;
    if (appPlugin && typeof appPlugin.openSettings === 'function') {
      await appPlugin.openSettings();
      return true;
    }
  } catch (e) {
    console.error('openCameraPermissionSettings App.openSettings error:', e);
  }

  const ua = navigator && navigator.userAgent ? String(navigator.userAgent) : '';
  const canAttemptScheme = isLikelyCapacitorRuntime() || /iPhone|iPad|iPod|Android/i.test(ua);
  if (!canAttemptScheme) return false;

  try {
    window.location.href = 'app-settings:';
    return true;
  } catch (e) {
    console.error('openCameraPermissionSettings app-settings error:', e);
  }
  return false;
}

async function showCameraPermissionRecoveryDialog(permissionState) {
  const deviceLabel = getCameraPermissionDeviceLabel();
  const targetLabel = getCameraPermissionTargetLabel();
  const isDenied = permissionState === 'denied';

  if (!isDenied) {
    return showAppConfirm(
      'スタンプ取得にはカメラの許可が必要です。\nこのあと表示される確認画面で「許可」を選んでください。',
      {
        title: 'カメラの許可が必要です',
        confirmLabel: '許可を確認する',
        cancelLabel: '閉じる'
      }
    );
  }

  const shouldOpenSettings = await showAppConfirm(
    deviceLabel + 'でカメラの許可がオフになっています。\n「設定を開く」を押して、' + targetLabel + 'のカメラを許可してください。',
    {
      title: 'カメラの許可がオフです',
      confirmLabel: '設定を開く',
      cancelLabel: '閉じる'
    }
  );

  if (!shouldOpenSettings) return false;

  const opened = await openCameraPermissionSettings();
  if (opened) {
    await showAppAlert(
      '設定画面を開いています。\nカメラを許可したあと、もう一度「カメラを起動して読み取る」を押してください。',
      {
        title: '設定で許可してください',
        confirmLabel: 'OK'
      }
    );
    return false;
  }

  await showAppAlert(
    targetLabel + 'または' + deviceLabel + 'の設定でカメラを許可したあと、もう一度お試しください。',
    {
      title: 'カメラの許可が必要です',
      confirmLabel: 'OK'
    }
  );
  return false;
}

function getVersionParts(version) {
  const parts = String(version || '')
    .split(/[^0-9]+/)
    .filter(Boolean)
    .map(function (part) { return parseInt(part, 10) || 0; });
  return parts.length ? parts : [0];
}

function compareVersionStrings(left, right) {
  const a = getVersionParts(left);
  const b = getVersionParts(right);
  const maxLength = Math.max(a.length, b.length);
  for (let i = 0; i < maxLength; i++) {
    const leftPart = a[i] || 0;
    const rightPart = b[i] || 0;
    if (leftPart > rightPart) return 1;
    if (leftPart < rightPart) return -1;
  }
  return 0;
}

function normalizePasscodeInput(value) {
  return String(value == null ? '' : value).trim();
}

function normalizePhoneInput(value) {
  return String(value == null ? '' : value).replace(/\D/g, '');
}

// 氏名は空白を残さない。「山田 太郎」と「山田太郎」が別人として登録され、
// 同じ方が二重に登録されてしまうため。照合側も空白を無視している。
function normalizeNameInput(value) {
  return String(value == null ? '' : value).replace(/[\s\u3000]+/g, '');
}

// カタカナで入力されてもひらがなへ寄せる。
// ふりがなは「ひらがな」で登録していただく方針。以前の登録はカタカナのまま残っているため、
// 保存も照合もひらがなに統一して、同じ方が別人にならないようにする。
function toHiraganaValue(value) {
  return String(value == null ? '' : value).replace(/[\u30A1-\u30F6]/g, function (ch) {
    return String.fromCharCode(ch.charCodeAt(0) - 0x60);
  });
}

function normalizeKanaInput(value) {
  let text = String(value == null ? '' : value);
  try {
    text = text.normalize('NFKC');
  } catch (e) { }
  // ふりがなも氏名と同じ理由で空白を残さない。
  return toHiraganaValue(text.replace(/[\s　]+/g, ''));
}

// ひらがな（ぁ〜ゖ）と長音記号のみを許可する。
// カタカナで入れられても、上で寄せてから確かめるので通る。
function isValidKanaValue(value) {
  const kana = normalizeKanaInput(value);
  if (!kana) return false;
  return /^[ぁ-ゖー]+$/.test(kana);
}

function normalizeDateOnlyInput(value) {
  return String(value == null ? '' : value).trim();
}

function getUserActivityProfilePayload() {
  const profile = _profile || {};
  return {
    name: normalizeNameInput(profile.name || CUSTOMER_NAME || ''),
    phone: normalizePhoneInput(profile.phone || ''),
    birthday: normalizeDateOnlyInput(profile.birthday || ''),
    address: String(profile.address || '').trim()
  };
}

function normalizeTransferCodeInput(value) {
  return String(value == null ? '' : value).replace(/\D/g, '').slice(0, 8);
}

function isValidPasscodeValue(value) {
  return /^(?:\d{4}|\d{6})$/.test(normalizePasscodeInput(value));
}

function isValidTransferCodeValue(value) {
  return /^\d{8}$/.test(normalizeTransferCodeInput(value));
}

function getStoredLocalPasscodeHash() {
  if (cachedLocalPasscodeHash) return cachedLocalPasscodeHash;
  try {
    return String(localStorage.getItem(LOCAL_PASSCODE_HASH_STORAGE_KEY) || '');
  } catch (e) {
    return '';
  }
}

function getStoredPasscodeLoginPreference() {
  try {
    const value = String(localStorage.getItem(PASSCODE_LOGIN_ENABLED_STORAGE_KEY) || '').trim();
    return value === 'true' || value === 'false' ? value : '';
  } catch (e) {
    return '';
  }
}

function hasConfiguredLocalPasscode() {
  return !!getStoredLocalPasscodeHash();
}

function ensurePasscodeLoginPreference(defaultEnabled) {
  const saved = getStoredPasscodeLoginPreference();
  if (saved) return saved === 'true';
  const nextEnabled = defaultEnabled !== false;
  try {
    localStorage.setItem(PASSCODE_LOGIN_ENABLED_STORAGE_KEY, nextEnabled ? 'true' : 'false');
  } catch (e) { }
  return nextEnabled;
}

function isPasscodeLoginEnabled() {
  if (!_profile || !hasConfiguredLocalPasscode()) return false;
  return ensurePasscodeLoginPreference(true);
}

function setPasscodeLoginEnabled(enabled) {
  const nextEnabled = enabled !== false;
  try {
    localStorage.setItem(PASSCODE_LOGIN_ENABLED_STORAGE_KEY, nextEnabled ? 'true' : 'false');
  } catch (e) { }
  updatePasscodeLoginUI();
  return nextEnabled;
}

function needsRequiredPasscodeSetup() {
  return !!(_profile && !hasConfiguredLocalPasscode());
}

// 復元に必要な項目（生年月日・フリガナ）のうち未登録のものを返す
function getMissingProfileRecoveryFields() {
  if (!_profile) return [];
  const missing = [];
  if (!normalizeDateOnlyInput(_profile.birthday || '')) missing.push('生年月日');
  if (!isValidKanaValue(_profile.kana || '')) missing.push('フリガナ');
  return missing;
}

// 起動ごとに1回だけ案内する（「あとで」を選んでも次回起動時にまた出す）
let profileRecoveryPromptShown = false;

async function promptProfileRecoveryInfo() {
  if (profileRecoveryPromptShown) return;
  const missing = getMissingProfileRecoveryFields();
  if (!missing.length) return;
  profileRecoveryPromptShown = true;

  const shouldEdit = await showAppConfirm(
    missing.join('と') + 'がまだご登録されていません。\n\n機種変更や再インストールのあとにデータを復元するために使いますので、ご登録をお願いします。',
    {
      title: 'ご登録のお願い',
      confirmLabel: '今すぐ登録する',
      cancelLabel: 'あとで'
    }
  );
  if (shouldEdit) openEditProfile();
}

// 起動直後のUI描画と重ならないよう少し遅らせて案内する
function scheduleProfileRecoveryPrompt() {
  if (profileRecoveryPromptShown || !getMissingProfileRecoveryFields().length) return;
  setTimeout(function () {
    promptProfileRecoveryInfo().catch(function (e) {
      console.error('promptProfileRecoveryInfo error:', e);
    });
  }, 900);
}

function fallbackHashString(text) {
  let hash = 2166136261;
  for (let i = 0; i < text.length; i++) {
    hash ^= text.charCodeAt(i);
    hash = Math.imul(hash, 16777619);
  }
  return 'fallback:' + String(hash >>> 0).padStart(10, '0');
}

async function hashPasscodeValue(passcode) {
  const source = 'mayumi-lock:' + normalizePasscodeInput(passcode);
  if (window.crypto && window.crypto.subtle && typeof TextEncoder !== 'undefined') {
    try {
      const encoded = new TextEncoder().encode(source);
      const digest = await window.crypto.subtle.digest('SHA-256', encoded);
      return Array.from(new Uint8Array(digest)).map(function (byte) {
        return byte.toString(16).padStart(2, '0');
      }).join('');
    } catch (e) { }
  }
  return fallbackHashString(source);
}

async function storeLocalPasscode(passcode) {
  const hash = await hashPasscodeValue(passcode);
  cachedLocalPasscodeHash = hash;
  try {
    localStorage.setItem(PASSCODE_SET_STORAGE_KEY, 'true');
  } catch (e) { }
  await secureStoreSet(SECURE_PASSCODE_HASH_KEY, hash);
  removeStoredValue(LOCAL_PASSCODE_HASH_STORAGE_KEY);
  ensurePasscodeLoginPreference(true);
  return hash;
}

async function verifyLocalPasscode(passcode) {
  const storedHash = getStoredLocalPasscodeHash();
  if (!storedHash) return false;
  return storedHash === await hashPasscodeValue(passcode);
}

function markPasscodeUnlockSkippedOnce() {
  try {
    sessionStorage.setItem(PASSCODE_SKIP_ONCE_SESSION_KEY, 'true');
  } catch (e) { }
}

function consumePasscodeUnlockSkippedOnce() {
  try {
    if (sessionStorage.getItem(PASSCODE_SKIP_ONCE_SESSION_KEY) === 'true') {
      sessionStorage.removeItem(PASSCODE_SKIP_ONCE_SESSION_KEY);
      return true;
    }
  } catch (e) { }
  return false;
}

function getInstallModeLabel() {
  const isStandalone = window.matchMedia && window.matchMedia('(display-mode: standalone)').matches;
  const isIosStandalone = window.navigator && window.navigator.standalone === true;
  if (isLikelyCapacitorRuntime()) return 'アプリ';
  if (isStandalone || isIosStandalone) return 'ホーム画面';
  return 'ブラウザ';
}

function getCurrentDeviceSessionId() {
  if (currentDeviceSessionId) return currentDeviceSessionId;
  try {
    currentDeviceSessionId = String(localStorage.getItem(DEVICE_SESSION_ID_STORAGE_KEY) || '').trim();
  } catch (e) { }
  if (currentDeviceSessionId) return currentDeviceSessionId;
  currentDeviceSessionId = (window.crypto && typeof window.crypto.randomUUID === 'function')
    ? window.crypto.randomUUID()
    : ('device-' + Date.now() + '-' + Math.random().toString(36).slice(2, 10));
  try {
    localStorage.setItem(DEVICE_SESSION_ID_STORAGE_KEY, currentDeviceSessionId);
  } catch (e) { }
  return currentDeviceSessionId;
}

function buildCurrentDeviceLabel() {
  const ua = navigator && navigator.userAgent ? String(navigator.userAgent) : '';
  const deviceKind = /iPhone/i.test(ua) ? 'iPhone'
    : /iPad/i.test(ua) ? 'iPad'
      : /Android/i.test(ua) ? 'Android'
        : /Macintosh/i.test(ua) ? 'Mac'
          : /Windows/i.test(ua) ? 'Windows'
            : 'この端末';
  return deviceKind + ' / ' + getInstallModeLabel();
}

function buildCurrentDeviceSessionPayload() {
  return {
    deviceId: getCurrentDeviceSessionId(),
    label: buildCurrentDeviceLabel(),
    platform: getCurrentPlatformName(),
    appVersion: CURRENT_WEB_BUNDLE_VERSION,
    passcodeEnabled: !!(_profile && hasConfiguredLocalPasscode() && isPasscodeLoginEnabled()),
    pushEnabled: isPushEnabled()
  };
}

function cacheDeviceSessions(devices) {
  currentUserDevices = Array.isArray(devices) ? devices.slice() : [];
  writeJsonStorage(DEVICE_SESSIONS_CACHE_STORAGE_KEY, currentUserDevices);
}

function getCachedDeviceSessions() {
  if (Array.isArray(currentUserDevices) && currentUserDevices.length) return currentUserDevices.slice();
  currentUserDevices = readJsonStorage(DEVICE_SESSIONS_CACHE_STORAGE_KEY, []);
  return currentUserDevices.slice();
}

function getRetryQueue() {
  return readJsonStorage(RETRY_QUEUE_STORAGE_KEY, []).filter(function (entry) {
    return entry && entry.payload && entry.payload.type;
  });
}

function saveRetryQueue(queue) {
  writeJsonStorage(RETRY_QUEUE_STORAGE_KEY, (queue || []).slice(0, RETRY_QUEUE_MAX));
  renderRetryQueueStatus();
}

function getRetryPayloadKey(payload) {
  const action = String(payload && payload.type || '');
  if (!action) return '';
  if (action === 'order') return action + ':' + String(payload.orderId || '');
  if (action === 'updateUser') return action + ':' + String(payload.memberId || '');
  if (action === 'syncUserRewardStatus') return action + ':' + String(payload.memberId || '');
  if (action === 'syncUserDeviceSession' || action === 'removeUserDeviceSession') {
    return action + ':' + String(payload.memberId || '') + ':' + String(payload.deviceId || '');
  }
  if (action === 'unsubscribePush') return action + ':' + String(payload.memberId || '') + ':' + String(payload.playerId || payload.pushToken || '');
  return action + ':' + JSON.stringify(payload);
}

function enqueueRetryPayload(payload) {
  const key = getRetryPayloadKey(payload);
  if (!key) return;
  const queue = getRetryQueue();
  const existingIndex = queue.findIndex(function (entry) {
    return entry.key === key;
  });
  const nextEntry = {
    key: key,
    payload: payload,
    createdAt: Date.now(),
    retryCount: existingIndex >= 0 ? Number(queue[existingIndex].retryCount || 0) : 0
  };
  if (existingIndex >= 0) queue.splice(existingIndex, 1, nextEntry);
  else queue.unshift(nextEntry);
  saveRetryQueue(queue);
}

function isRetryableAction(action) {
  return !!RETRYABLE_ACTIONS[String(action || '').trim()];
}

async function flushRetryQueue() {
  if (retryQueueBusy || !navigator.onLine) return;
  const queue = getRetryQueue();
  if (!queue.length) {
    renderRetryQueueStatus();
    return;
  }
  retryQueueBusy = true;
  try {
    let remaining = queue.slice();
    for (let i = 0; i < queue.length; i++) {
      const entry = queue[i];
      const result = await postToGAS(entry.payload, {
        skipRetryQueue: true,
        silent: true
      });
      if (result && (result.status === 'ok' || result.duplicate === true)) {
        remaining = remaining.filter(function (queued) {
          return queued.key !== entry.key;
        });
        saveRetryQueue(remaining);
      } else {
        remaining = remaining.map(function (queued) {
          if (queued.key !== entry.key) return queued;
          queued.retryCount = Number(queued.retryCount || 0) + 1;
          return queued;
        });
        saveRetryQueue(remaining);
        break;
      }
    }
  } finally {
    retryQueueBusy = false;
    renderRetryQueueStatus();
  }
}

function getItemSeenMap() {
  return itemSeenState && typeof itemSeenState === 'object' ? itemSeenState : {};
}

function saveItemSeenMap(map) {
  itemSeenState = map || {};
  writeJsonStorage(ITEM_SEEN_STORAGE_KEY, itemSeenState);
}

function buildContentItemKey(kind, item) {
  if (item && item.sourceKey) return String(item.sourceKey);
  return [
    String(kind || '').trim(),
    String(item && (item.rowIdx || item.originalIndex || item.memberId || item.id || item.name || item.title) || '').trim(),
    String(item && (item.updatedAt || item.date || item.publishAt || item.time || '') || '').trim()
  ].join('::');
}

function getContentItemTimestamp(item) {
  return parseLooseDateToTimestamp(item && (item.updatedAt || item.date || item.publishAt || item.time || ''));
}

function isContentItemUnread(kind, item) {
  const key = buildContentItemKey(kind, item);
  if (!key) return false;
  const seenAt = Number(getItemSeenMap()[key] || 0);
  const updatedAt = getContentItemTimestamp(item);
  return updatedAt > 0 && seenAt < updatedAt;
}

function markContentItemSeen(kind, item) {
  const key = buildContentItemKey(kind, item);
  if (!key) return;
  const map = Object.assign({}, getItemSeenMap());
  map[key] = Math.max(Date.now(), getContentItemTimestamp(item) || 0);
  saveItemSeenMap(map);
}

function ensureSeenBaselineInitialized() {
  try {
    if (localStorage.getItem(ITEM_SEEN_BASELINE_STORAGE_KEY) === 'true') return false;
  } catch (e) { }
  const map = Object.assign({}, getItemSeenMap());
  (blogItems || []).forEach(function (item) { map[buildContentItemKey('blog', item)] = getContentItemTimestamp(item) || Date.now(); });
  (calendarData || []).forEach(function (item) { map[buildContentItemKey('calendar', item)] = getContentItemTimestamp(item) || Date.now(); });
  (PRODUCTS || []).forEach(function (item) { map[buildContentItemKey('product', item)] = getContentItemTimestamp(item) || Date.now(); });
  (USER_MENUS || []).forEach(function (item) { map[buildContentItemKey('menu', item)] = getContentItemTimestamp(item) || Date.now(); });
  saveItemSeenMap(map);
  try {
    localStorage.setItem(ITEM_SEEN_BASELINE_STORAGE_KEY, 'true');
  } catch (e) { }
  return true;
}

function getFavoriteEntries() {
  if (!Array.isArray(favoriteEntries)) favoriteEntries = [];
  return favoriteEntries;
}

function saveFavoriteEntries(entries) {
  favoriteEntries = Array.isArray(entries) ? entries.slice(0, 100) : [];
  writeJsonStorage(FAVORITES_STORAGE_KEY, favoriteEntries);
  renderFavoriteList();
}

function isFavoriteKey(key) {
  return getFavoriteEntries().some(function (entry) {
    return entry && entry.key === key;
  });
}

function toggleFavoriteEntry(entry) {
  if (!entry || !entry.key) return false;
  const current = getFavoriteEntries();
  const next = current.filter(function (item) {
    return item.key !== entry.key;
  });
  const existed = next.length !== current.length;
  if (!existed) {
    next.unshift(Object.assign({
      savedAt: Date.now()
    }, entry));
  }
  saveFavoriteEntries(next);
  return !existed;
}

function getTextSizeScale() {
  if (accessibilitySettings.textSize === 'large') return 'large';
  if (accessibilitySettings.textSize === 'xlarge') return 'xlarge';
  return 'standard';
}

function applyAccessibilitySettings() {
  document.body.classList.toggle('high-contrast', accessibilitySettings.highContrast === true);
  document.body.dataset.textScale = getTextSizeScale();
  writeJsonStorage(ACCESSIBILITY_STORAGE_KEY, accessibilitySettings);
  renderAccessibilitySettings();
}

function cycleTextSizeSetting() {
  const order = ['standard', 'large', 'xlarge'];
  const current = order.indexOf(getTextSizeScale());
  accessibilitySettings.textSize = order[(current + 1) % order.length];
  applyAccessibilitySettings();
}

function toggleHighContrastSetting() {
  accessibilitySettings.highContrast = accessibilitySettings.highContrast !== true;
  applyAccessibilitySettings();
}

function renderAccessibilitySettings() {
  const sizeLabel = document.getElementById('textSizeStatus');
  const contrastLabel = document.getElementById('highContrastStatus');
  if (sizeLabel) {
    sizeLabel.textContent = accessibilitySettings.textSize === 'xlarge' ? '大きめ' : accessibilitySettings.textSize === 'large' ? '少し大きめ' : '標準';
  }
  if (contrastLabel) {
    contrastLabel.textContent = accessibilitySettings.highContrast ? 'オン' : 'オフ';
  }
}

function showAppUpdateBanner(message, webBundleVersion) {
  appUpdateContext.needsReload = true;
  appUpdateContext.message = message || '最新版があります。再読み込みして最新の内容を反映します。';
  appUpdateContext.webBundleVersion = webBundleVersion || '';
  setTimeout(function () {
    applyPendingAppUpdate().catch(function (e) {
      console.error('applyPendingAppUpdate auto error:', e);
    });
  }, 50);
}

function hideAppUpdateBanner(persistDismiss) {
  if (persistDismiss) {
    try {
      localStorage.setItem(UPDATE_BANNER_DISMISSED_AT_STORAGE_KEY, String(Date.now()));
    } catch (e) { }
  }
}

function normalizeAppPageName(value) {
  const raw = String(value || '').trim().toLowerCase();
  const allowed = {
    home: 'home',
    'menu-list': 'menu-list',
    menu: 'menu-list',
    shop: 'shop',
    blog: 'blog',
    news: 'blog',
    cart: 'cart',
    calendar: 'calendar',
    mypage: 'mypage',
    profile: 'mypage',
    notices: 'notices',
    notice: 'notices'
  };
  return allowed[raw] || '';
}

function getActivePageName() {
  const activePage = document.querySelector('.page.active');
  if (!activePage || !activePage.id) return 'home';
  return normalizeAppPageName(activePage.id.replace('page-', '')) || 'home';
}

function activatePageSilently(name) {
  const pageName = normalizeAppPageName(name) || 'home';
  document.querySelectorAll('.page').forEach(function (page) {
    page.classList.remove('active');
  });
  document.querySelectorAll('.nav-btn').forEach(function (button) {
    button.classList.remove('active');
  });
  const targetPage = document.getElementById('page-' + pageName);
  if (targetPage) targetPage.classList.add('active');
  const targetNav = document.getElementById('nav-' + pageName);
  if (targetNav) targetNav.classList.add('active');
}

function getPendingUpdateRestorePage() {
  return normalizeAppPageName(readSessionValue(UPDATE_RESTORE_PAGE_SESSION_KEY));
}

function setPendingUpdateRestorePage(pageName) {
  const normalized = normalizeAppPageName(pageName);
  if (!normalized) return '';
  writeSessionValue(UPDATE_RESTORE_PAGE_SESSION_KEY, normalized);
  return normalized;
}

function clearPendingUpdateRestorePage() {
  removeSessionValue(UPDATE_RESTORE_PAGE_SESSION_KEY);
}

function buildAppUpdateReloadUrl(targetPage) {
  const url = new URL(window.location.href);
  const normalizedPage = normalizeAppPageName(targetPage);
  url.searchParams.set('upd', Date.now());
  if (normalizedPage) {
    url.searchParams.set('restorePage', normalizedPage);
  } else {
    url.searchParams.delete('restorePage');
  }
  return url.toString();
}

function setPendingAppReloadTarget(url, pageName) {
  if (url) writeSessionValue(UPDATE_RELOAD_TARGET_SESSION_KEY, url);
  setPendingUpdateRestorePage(pageName);
}

function getPendingAppReloadTarget() {
  return readSessionValue(UPDATE_RELOAD_TARGET_SESSION_KEY);
}

function clearPendingAppReloadTarget() {
  removeSessionValue(UPDATE_RELOAD_TARGET_SESSION_KEY);
}

function getPreferredStartupPage() {
  try {
    const params = new URLSearchParams(window.location.search);
    const openPage = normalizeOpenPageTarget(params.get('open'));
    if (openPage) return openPage;
    const restorePage = normalizeAppPageName(params.get('restorePage'));
    if (restorePage) return restorePage;
  } catch (e) { }
  return getPendingUpdateRestorePage() || 'home';
}

function waitForWaitingServiceWorker(registration, timeoutMs) {
  return new Promise(function (resolve) {
    let settled = false;
    let timerId = 0;

    function finish(value) {
      if (settled) return;
      settled = true;
      if (timerId) clearTimeout(timerId);
      resolve(!!value);
    }

    function watch(worker) {
      if (!worker) return;
      if (worker.state === 'installed' || worker.state === 'activated' || worker.state === 'redundant') {
        finish(!!registration.waiting);
        return;
      }
      worker.addEventListener('statechange', function () {
        if (worker.state === 'installed' || worker.state === 'activated' || worker.state === 'redundant') {
          finish(!!registration.waiting);
        }
      });
    }

    if (registration.waiting) {
      finish(true);
      return;
    }
    if (registration.installing) watch(registration.installing);
    registration.addEventListener('updatefound', function () {
      watch(registration.installing);
    }, { once: true });
    timerId = setTimeout(function () {
      finish(!!registration.waiting);
    }, Math.max(800, Number(timeoutMs) || 3500));
  });
}

async function syncLatestAppShell() {
  if (!('serviceWorker' in navigator)) return false;
  let shouldReloadForCodeUpdate = false;
  try {
    const registrations = await navigator.serviceWorker.getRegistrations();
    for (const registration of registrations) {
      const waitingPromise = waitForWaitingServiceWorker(registration, 3500);
      await registration.update();
      if (registration.waiting) {
        appUpdateContext.waitingServiceWorker = true;
        registration.waiting.postMessage({ type: 'SKIP_WAITING' });
        shouldReloadForCodeUpdate = true;
        continue;
      }
      const foundWaiting = registration.installing
        ? await waitingPromise
        : await Promise.race([
          waitingPromise,
          new Promise(function (resolve) {
            setTimeout(function () { resolve(false); }, 450);
          })
        ]);
      if (foundWaiting && registration.waiting) {
        appUpdateContext.waitingServiceWorker = true;
        registration.waiting.postMessage({ type: 'SKIP_WAITING' });
        shouldReloadForCodeUpdate = true;
      }
    }
  } catch (e) {
    console.error('[更新] サービスワーカー更新失敗:', e);
  }
  return shouldReloadForCodeUpdate;
}

async function applyPendingAppUpdate() {
  if (appUpdateContext.reloadStarted) return;
  appUpdateContext.reloadStarted = true;
  appUpdateContext.needsReload = true;
  const restorePage = setPendingUpdateRestorePage(getActivePageName()) || 'home';
  const targetUrl = buildAppUpdateReloadUrl(restorePage);
  setPendingAppReloadTarget(targetUrl, restorePage);
  if ('serviceWorker' in navigator) {
    try {
      const registrations = await navigator.serviceWorker.getRegistrations();
      let waiting = null;
      registrations.forEach(function (registration) {
        if (registration.waiting) waiting = registration.waiting;
      });
      if (waiting) {
        appUpdateContext.waitingServiceWorker = true;
        waiting.postMessage({ type: 'SKIP_WAITING' });
        if (appUpdateContext.reloadTimerId) {
          clearTimeout(appUpdateContext.reloadTimerId);
        }
        appUpdateContext.reloadTimerId = setTimeout(function () {
          window.location.href = targetUrl;
        }, 1200);
        return;
      }
    } catch (e) {
      console.error('applyPendingAppUpdate waiting worker error:', e);
    }
  }
  window.location.href = targetUrl;
}

function renderRetryQueueStatus() {
  const count = getRetryQueue().length;
  const el = document.getElementById('retryQueueStatus');
  if (!el) return;
  if (!count) {
    el.innerHTML = '<b>同期状況:</b> すべて最新です';
    return;
  }
  el.innerHTML = '<b>同期状況:</b> ' + count + '件の送信待ちがあります。通信が戻ると自動で再送します。';
}

function renderCurrentDeviceGuidance() {
  const el = document.getElementById('deviceGuidanceContent');
  if (!el) return;
  const platform = getCurrentPlatformName();
  const installMode = getInstallModeLabel();
  let lines = [];
  if (platform === 'ios') {
    lines = [
      'iPhone版をご利用中です。カメラや通知が反応しない時は、iPhoneの「設定」からまゆみ助産院アプリの権限をご確認ください。',
      '再インストールや機種変更の前に、マイページで引き継ぎコードを発行しておくと復元しやすくなります。'
    ];
  } else if (platform === 'android') {
    lines = [
      'Android版をご利用中です。カメラや通知が反応しない時は、Androidの「設定」からアプリの権限と電池最適化をご確認ください。',
      'ホーム画面から開いている場合でも、まず以前登録した方の復元を使うと会員IDの重複を防げます。'
    ];
  } else if (installMode === 'ホーム画面') {
    lines = [
      'ホーム画面追加版をご利用中です。端末設定でSafariまたはChromeのカメラ・通知権限が必要です。',
      '再インストールや端末変更の際は、新規登録ではなく復元を選んでください。'
    ];
  } else {
    lines = [
      'ブラウザ版をご利用中です。カメラや通知はSafariまたはChromeの権限設定に影響されます。',
      'よく使う場合はホーム画面に追加すると、次回以降すぐ開けます。'
    ];
  }
  el.innerHTML = '<div class="device-guidance-chip">' + escapeHtml(buildCurrentDeviceLabel()) + '</div><ul class="device-guidance-list">' + lines.map(function (line) {
    return '<li>' + escapeHtml(line) + '</li>';
  }).join('') + '</ul>';
}

function triggerConfetti() {
  const container = document.createElement('div');
  container.className = 'confetti-container';
  document.body.appendChild(container);

  const colors = ['#a2b4a1', '#e8dace', '#d4a373', '#ccd5ae', '#faedcd', '#fefae0', '#e9edc9'];
  const count = 80;

  for (let i = 0; i < count; i++) {
    const piece = document.createElement('div');
    piece.className = 'confetti-piece';

    // ランダムな配置
    const left = Math.random() * 100 + '%';
    const delay = Math.random() * 3 + 's';
    const color = colors[Math.floor(Math.random() * colors.length)];
    const size = (Math.random() * 6 + 4) + 'px';
    const rotation = Math.random() * 360 + 'deg';

    piece.style.left = left;
    piece.style.animationDelay = delay;
    piece.style.backgroundColor = color;
    piece.style.width = size;
    piece.style.height = size;
    piece.style.transform = `rotate(${rotation})`;

    container.appendChild(piece);
  }

  // 演出が終わったら要素を削除
  setTimeout(function () {
    if (container.parentNode) {
      container.parentNode.removeChild(container);
    }
  }, 6000);
}

function updateStampModalPresentation(isMilestone) {
  const title = document.getElementById('stampModalTitle');
  const wrap = document.getElementById('stampPopWrap');
  const badge = document.getElementById('stampAchievementBadge');
  const icon = document.getElementById('stampPopIcon');
  const note = document.getElementById('stampCelebrateNote');
  const actionBtn = document.getElementById('stampMilestoneActionBtn');
  if (!title || !wrap || !badge || !icon || !note) return;

  const rewardDrawn = hasCurrentCardReward();

  title.textContent = isMilestone ? 'スタンプ10個達成です！' : 'スタンプを取得しました！';
  wrap.classList.toggle('milestone', !!isMilestone);
  badge.style.display = isMilestone ? 'inline-flex' : 'none';
  note.style.display = isMilestone ? 'block' : 'none';
  note.innerHTML = isMilestone
    ? (rewardDrawn
      ? 'おめでとうございます。<br>このカードのルーレットの結果は保存済みです。次のスタンプカードを始められます。'
      : 'おめでとうございます。<br>特典ルーレットを回して、ごほうびを受け取ってください。')
    : 'おめでとうございます。<br>マイページの「スタンプ・特典履歴」で特典をご確認いただけます。';
  // ふだんのスタンプは来院スタンプの絵（2026-11-16）。10個の節目は 🎉 のまま
  if (isMilestone) icon.textContent = '🎉';
  else icon.innerHTML = '<img src="img/visit-stamp.png?v=20261116-01" alt="" style="width:1.3em;height:1.3em;display:inline-block;vertical-align:middle">';
  icon.classList.toggle('milestone', !!isMilestone);
  if (actionBtn) {
    actionBtn.style.display = isMilestone ? 'block' : 'none';
    actionBtn.textContent = rewardDrawn ? '🌸 新しいスタンプカードを取得' : '🎯 特典ルーレットを回す';
  }
}

function sanitizeAppRuntimeConfig(raw) {
  const input = raw && typeof raw === 'object' ? raw : {};
  const config = {
    latestAppVersion: String(input.latestAppVersion || DEFAULT_APP_RUNTIME_CONFIG.latestAppVersion).trim() || DEFAULT_APP_RUNTIME_CONFIG.latestAppVersion,
    minimumSupportedVersion: String(input.minimumSupportedVersion || DEFAULT_APP_RUNTIME_CONFIG.minimumSupportedVersion).trim() || DEFAULT_APP_RUNTIME_CONFIG.minimumSupportedVersion,
    iosStoreUrl: String(input.iosStoreUrl || DEFAULT_APP_RUNTIME_CONFIG.iosStoreUrl).trim(),
    updateTitle: String(input.updateTitle || DEFAULT_APP_RUNTIME_CONFIG.updateTitle).trim() || DEFAULT_APP_RUNTIME_CONFIG.updateTitle,
    updateMessage: String(input.updateMessage || DEFAULT_APP_RUNTIME_CONFIG.updateMessage).trim() || DEFAULT_APP_RUNTIME_CONFIG.updateMessage,
    webBundleVersion: String(input.webBundleVersion || DEFAULT_APP_RUNTIME_CONFIG.webBundleVersion).trim() || DEFAULT_APP_RUNTIME_CONFIG.webBundleVersion
  };
  if (compareVersionStrings(config.latestAppVersion, config.minimumSupportedVersion) < 0) {
    config.latestAppVersion = config.minimumSupportedVersion;
  }
  if (config.iosStoreUrl && !/^https?:\/\//i.test(config.iosStoreUrl)) {
    config.iosStoreUrl = '';
  }
  return config;
}

function readCachedAppRuntimeConfig() {
  try {
    const raw = localStorage.getItem(APP_RUNTIME_CONFIG_STORAGE_KEY);
    if (!raw) return null;
    return sanitizeAppRuntimeConfig(JSON.parse(raw));
  } catch (e) {
    return null;
  }
}

function cacheAppRuntimeConfig(config) {
  try {
    localStorage.setItem(APP_RUNTIME_CONFIG_STORAGE_KEY, JSON.stringify(sanitizeAppRuntimeConfig(config)));
  } catch (e) { }
}

function withTimeout(promise, timeoutMs) {
  return Promise.race([
    promise,
    new Promise(function (resolve) {
      setTimeout(function () { resolve(null); }, timeoutMs);
    })
  ]);
}

async function fetchAppRuntimeConfig() {
  const cached = readCachedAppRuntimeConfig();
  try {
    const res = await withTimeout(getFromGAS('getAppRuntimeConfig'), 4000);
    if (res && res.status === 'ok' && res.config) {
      currentAppRuntimeConfig = sanitizeAppRuntimeConfig(res.config);
      cacheAppRuntimeConfig(currentAppRuntimeConfig);
      return currentAppRuntimeConfig;
    }
  } catch (e) {
    console.error('fetchAppRuntimeConfig error:', e);
  }
  currentAppRuntimeConfig = cached || { ...DEFAULT_APP_RUNTIME_CONFIG };
  return currentAppRuntimeConfig;
}

async function getInstalledAppInfo() {
  const isNative = isNativeAppRuntime();
  const base = {
    version: isNative ? '0.0.0' : DEFAULT_APP_RUNTIME_CONFIG.latestAppVersion,
    build: '',
    bundleId: '',
    isNative: isNative,
    source: isNative ? 'fallback' : 'web'
  };
  if (!isNative) {
    currentInstalledAppInfo = base;
    return base;
  }
  try {
    if (window.Capacitor && Capacitor.Plugins && Capacitor.Plugins.NativeAppInfo &&
      typeof Capacitor.Plugins.NativeAppInfo.getInfo === 'function') {
      const info = await Capacitor.Plugins.NativeAppInfo.getInfo();
      currentInstalledAppInfo = {
        version: String(info && info.version || '').trim() || '0.0.0',
        build: String(info && info.build || '').trim(),
        bundleId: String(info && info.bundleId || '').trim(),
        isNative: true,
        source: 'native-plugin'
      };
      return currentInstalledAppInfo;
    }
  } catch (e) {
    console.error('NativeAppInfo getInfo failed:', e);
  }
  currentInstalledAppInfo = base;
  return base;
}

function fillRequiredUpdateModal(config, appInfo) {
  const title = document.getElementById('requiredUpdateTitle');
  const message = document.getElementById('requiredUpdateMessage');
  const meta = document.getElementById('requiredUpdateMeta');
  const primary = document.getElementById('requiredUpdatePrimaryBtn');
  const secondary = document.getElementById('requiredUpdateSecondaryBtn');
  const latestLabel = config.latestAppVersion ? '\n最新版: ' + config.latestAppVersion : '';
  title.textContent = config.updateTitle || DEFAULT_APP_RUNTIME_CONFIG.updateTitle;
  message.textContent = config.updateMessage || DEFAULT_APP_RUNTIME_CONFIG.updateMessage;
  meta.textContent =
    '現在のアプリ版: ' + (appInfo.version || '不明') +
    '\n必要なアプリ版: ' + (config.minimumSupportedVersion || '未設定') +
    latestLabel;
  currentRequiredUpdateUrl = config.iosStoreUrl || '';
  if (currentRequiredUpdateUrl) {
    primary.textContent = 'アップデートする';
    secondary.style.display = 'none';
  } else {
    primary.textContent = '閉じる';
    secondary.style.display = 'none';
  }
}

function openRequiredUpdateModal() {
  const modal = document.getElementById('requiredUpdateModal');
  if (modal) modal.classList.add('open');
}

function closeRequiredUpdateModal() {
  const modal = document.getElementById('requiredUpdateModal');
  if (modal) modal.classList.remove('open');
}

function openRequiredUpdateLink() {
  if (!currentRequiredUpdateUrl) {
    closeRequiredUpdateModal();
    return;
  }
  window.location.href = currentRequiredUpdateUrl;
}

async function ensureSupportedAppVersion() {
  const config = await fetchAppRuntimeConfig();
  const appInfo = await getInstalledAppInfo();
  currentAppRuntimeConfig = config;
  currentInstalledAppInfo = appInfo;

  // 1. ネイティブアプリの強制アップデート判定
  const needsNativeUpdate = appInfo.isNative &&
    compareVersionStrings(appInfo.version || '0.0.0', config.minimumSupportedVersion || '0.0.0') < 0;

  // 2. Webプログラム（HTML/JS）の更新判定
  // GAS側の指定バージョンのほうが新しい時だけ更新を要求する
  const needsWebUpdate = compareVersionStrings(config.webBundleVersion || '0.0.0', CURRENT_WEB_BUNDLE_VERSION) > 0;

  if (needsNativeUpdate && config.iosStoreUrl) {
    fillRequiredUpdateModal(config, appInfo);
    openRequiredUpdateModal();
    return { blocked: true, needsWebUpdate: needsWebUpdate, config: config, appInfo: appInfo };
  }

  closeRequiredUpdateModal();
  return { blocked: false, needsWebUpdate: needsWebUpdate, config: config, appInfo: appInfo };
}

// ===== GET応答のクライアントキャッシュ =====
// 狙いは2つ。
//  1. 通信が失敗・遅延したときに画面を空にせず、前回取得した内容を出す
//  2. 短時間に同じ画面を開き直したとき、通信を待たずに即描画する
// キャッシュしてよいのは、管理側が更新するまで内容が変わらない共通データだけ。
// 会員ごとの状態（注文・特典・端末）は古い内容を出すと誤解を招くので必ず通信する。
const API_CACHE_SHARED_ACTIONS = {
  getNews: true,
  getProducts: true,
  getCalendar: true,
  getPushNotices: true,
  getMenus: true,
  getSupportFaq: true,
  getCategories: true
};
const API_CACHE_PREFIX = 'mayumi-app-api-cache:';
const API_CACHE_FRESH_MS = 60 * 1000;               // これ以内なら通信を待たずキャッシュを返す
const API_CACHE_FALLBACK_MS = 24 * 60 * 60 * 1000;  // 通信失敗時に許容する最大の古さ
const API_GET_TIMEOUT_MS = 20000;
const apiGetInflight = new Map();
const apiRevalidatedAt = new Map();

function buildApiCacheKey(action, params) {
  return API_CACHE_PREFIX + action + '::' + JSON.stringify(params || {});
}

function readApiCache(key) {
  if (!key) return null;
  try {
    const raw = localStorage.getItem(key);
    if (!raw) return null;
    const entry = JSON.parse(raw);
    if (!entry || typeof entry.savedAt !== 'number' || !entry.payload) return null;
    return entry;
  } catch (e) { return null; }
}

function listApiCacheKeysOldestFirst(exceptKey) {
  const entries = [];
  for (let i = 0; i < localStorage.length; i++) {
    const key = localStorage.key(i);
    if (!key || key.indexOf(API_CACHE_PREFIX) !== 0 || key === exceptKey) continue;
    const entry = readApiCache(key);
    entries.push({ key: key, savedAt: entry ? entry.savedAt : 0 });
  }
  entries.sort(function (a, b) { return a.savedAt - b.savedAt; });
  return entries;
}

// 同一オリジンに管理者アプリの localStorage も同居しているため、容量は共有。
// 保存しきれないときは自分の古いキャッシュから捨てる（他の保存を巻き添えにしない）。
function writeApiCache(key, payload) {
  const record = JSON.stringify({ savedAt: Date.now(), payload: payload });
  try {
    localStorage.setItem(key, record);
    return;
  } catch (e) { /* 容量超過。古いものを捨てて空きを作る */ }
  const older = listApiCacheKeysOldestFirst(key);
  for (let i = 0; i < older.length; i++) {
    try {
      localStorage.removeItem(older[i].key);
      localStorage.setItem(key, record);
      return;
    } catch (e2) { /* まだ足りない。次を捨てる */ }
  }
  try { localStorage.removeItem(key); } catch (e3) { }
}

function 読みに行く_(基点, action, params) {
  let url = 基点 + '?action=' + action + '&t=' + Date.now();
  if (params) url += '&data=' + encodeURIComponent(JSON.stringify(params));
  const controller = typeof AbortController !== 'undefined' ? new AbortController() : null;
  const timeoutId = controller
    ? setTimeout(function () { controller.abort(); }, API_GET_TIMEOUT_MS)
    : null;
  return fetch(url, controller ? { signal: controller.signal } : undefined)
    .then(function (res) { return res.json(); })
    .finally(function () { if (timeoutId) clearTimeout(timeoutId); });
}

function fetchFromGAS(action, params) {
  // まずサーバー。届かないときだけ前の道（GAS）で読む。
  // 家のサーバーが止まっているときでも、GAS なら前回の答えを返せる。
  return 読みに行く_(API_URL, action, params).catch(function (e) {
    console.warn('サーバーに届きません。前の道で読みます:', action, e);
    return 読みに行く_(読みの予備, action, params);
  });
}

// 同じ action/params の通信が重ならないようにまとめる
function requestFromGAS(action, params, cacheKey) {
  const inflight = cacheKey ? apiGetInflight.get(cacheKey) : null;
  if (inflight) return inflight;
  const promise = fetchFromGAS(action, params).then(function (json) {
    if (cacheKey && json && json.status === 'ok') {
      apiRevalidatedAt.set(cacheKey, Date.now());
      writeApiCache(cacheKey, json);
    }
    return json;
  }).finally(function () {
    if (cacheKey) apiGetInflight.delete(cacheKey);
  });
  if (cacheKey) apiGetInflight.set(cacheKey, promise);
  return promise;
}

// GASからデータ取得（doGet対応）
// action: 'getNews' | 'getProducts'
async function getFromGAS(action, params) {
  if (!API_URL) return null;
  const cacheKey = API_CACHE_SHARED_ACTIONS[action] ? buildApiCacheKey(action, params) : null;
  const cached = cacheKey ? readApiCache(cacheKey) : null;
  const now = Date.now();

  // 直近に取得済みなら待たずに返し、裏で取り直してキャッシュを新しくしておく
  if (cached && now - cached.savedAt < API_CACHE_FRESH_MS) {
    if (now - (apiRevalidatedAt.get(cacheKey) || 0) >= API_CACHE_FRESH_MS) {
      apiRevalidatedAt.set(cacheKey, now);
      requestFromGAS(action, params, cacheKey).catch(function () { });
    }
    return cached.payload;
  }

  try {
    return await requestFromGAS(action, params, cacheKey);
  } catch (e) {
    console.log('getFromGAS error:', action, e);
    if (cached && now - cached.savedAt < API_CACHE_FALLBACK_MS) {
      console.log('getFromGAS: 前回取得した内容で代替します:', action);
      return cached.payload;
    }
    return null;
  }
}

// GASへデータ送信（GET/POST自動切り替え）
// payload: { type:'order|updateUser|uploadImage|...', ... }
async function postToGAS(payload, options) {
  if (!API_URL) return;
  const opts = options || {};
  try {
    const action = payload.type;
    let res;

    // 認証系や更新系は必ずPOSTで送る
    if (
      action === 'updateUser' ||
      action === 'uploadImage' ||
      action === 'askSupportChat' ||
      action === 'syncUserRewardStatus' ||
      action === 'syncUserDeviceSession' ||
      action === 'removeUserDeviceSession' ||
      action === 'unsubscribePush' ||
      action === 'drawRewardGacha' ||
      action === 'recoverAccount' ||
      action === 'resetForgottenPasscode' ||
      action === 'issueTransferCode'
    ) {
      res = await fetch(API_URL, {
        method: 'POST',
        body: JSON.stringify(payload),
        headers: { 'Content-Type': 'text/plain' }, // CORS回避のため text/plain
        redirect: 'follow'
      });
    } else {
      // それ以外（注文など）は従来通りGETで送る（POST不達問題の回避）
      const data = encodeURIComponent(JSON.stringify(payload));
      const url = API_URL + '?action=' + action + '&data=' + data + '&t=' + Date.now();
      res = await fetch(url);
    }

    const json = await res.json();
    console.log('postToGAS response:', json);
    if (opts.skipRetryQueue !== true && (!json || json.status === 'error') && isRetryableAction(action)) {
      enqueueRetryPayload(payload);
      return {
        status: 'queued',
        queued: true,
        message: '通信が不安定なため、送信待ちにしました。'
      };
    }
    if (json && (json.status === 'ok' || json.duplicate === true) && opts.skipRetryQueue !== true) {
      flushRetryQueue().catch(function (error) {
        console.error('flushRetryQueue after success error:', error);
      });
    }
    return json;
  } catch (e) {
    console.log('postToGAS error:', e);
    if (opts.skipRetryQueue !== true && isRetryableAction(payload && payload.type)) {
      enqueueRetryPayload(payload);
      if (!opts.silent) {
        showToast('通信が不安定なため、送信待ちにしました');
      }
      return {
        status: 'queued',
        queued: true,
        message: '通信が不安定なため、送信待ちにしました。'
      };
    }
    return null;
  }
}

function getTodayStampKey() {
  const now = new Date();
  const year = now.getFullYear();
  const month = String(now.getMonth() + 1).padStart(2, '0');
  const day = String(now.getDate()).padStart(2, '0');
  return `${year}-${month}-${day}`;
}

function normalizeStampDateKey(value) {
  if (!value) return '';
  if (/^\d{4}-\d{2}-\d{2}$/.test(String(value))) {
    return String(value);
  }
  const parsed = new Date(value);
  if (Number.isNaN(parsed.getTime())) return '';
  const year = parsed.getFullYear();
  const month = String(parsed.getMonth() + 1).padStart(2, '0');
  const day = String(parsed.getDate()).padStart(2, '0');
  return `${year}-${month}-${day}`;
}

function normalizeRewardDateTime(value) {
  if (!value) return '';
  const parsed = new Date(value);
  if (Number.isNaN(parsed.getTime())) return '';
  return parsed.toISOString();
}

function normalizeSingleReward(reward, index) {
  const earnedDate = normalizeRewardDateTime(reward && reward.earnedDate) || new Date().toISOString();
  let expiryDate = normalizeRewardDateTime(reward && reward.expiryDate);
  if (!expiryDate) {
    const expiry = new Date(earnedDate);
    expiry.setMonth(expiry.getMonth() + 1);
    expiryDate = expiry.toISOString();
  }
  return {
    id: reward && reward.id ? String(reward.id) : `reward-${index + 1}`,
    cardNum: Math.max(1, Number(reward && reward.cardNum) || 1),
    rewardName: reward && reward.rewardName ? String(reward.rewardName) : '特典プレゼント',
    rewardNote: reward && (reward.rewardNote !== undefined || reward.note !== undefined)
      ? String(reward.rewardNote !== undefined ? reward.rewardNote : reward.note)
      : '',
    earnedDate: earnedDate,
    expiryDate: expiryDate,
    used: reward && (
      reward.used === true ||
      String(reward.used || '').toLowerCase() === 'true' ||
      !!normalizeRewardDateTime(reward.usedAt)
    ),
    usedAt: normalizeRewardDateTime(reward && reward.usedAt),
    // 当たった景品の写真（院長 2026-12-14）。ここで落とすと、同期で送り返したときにサーバーからも消える
    rewardImage: safeRewardGachaImageUrl(reward && reward.rewardImage)
  };
}

function buildRewardMergeKey(reward) {
  return [
    String(reward && reward.cardNum || ''),
    String(reward && reward.rewardName || ''),
    String(reward && reward.earnedDate || '')
  ].join('|');
}

function normalizeRewardList(rewards) {
  if (!Array.isArray(rewards)) return [];
  const merged = {};
  rewards.map(function (reward, index) {
    return normalizeSingleReward(reward, index);
  }).forEach(function (reward) {
    const key = buildRewardMergeKey(reward);
    if (!merged[key]) {
      merged[key] = reward;
      return;
    }
    if (reward.rewardNote && !merged[key].rewardNote) {
      merged[key] = Object.assign({}, merged[key], { rewardNote: reward.rewardNote });
    }
    if (reward.used && !merged[key].used) {
      merged[key] = reward;
      return;
    }
    if (reward.usedAt && !merged[key].usedAt) {
      merged[key] = reward;
    }
  });
  return Object.keys(merged).map(function (key) {
    return merged[key];
  }).sort(function (a, b) {
    return new Date(b.earnedDate).getTime() - new Date(a.earnedDate).getTime();
  });
}

function normalizeSingleStampHistoryEntry(entry, index) {
  const cardNum = Math.max(1, Number(entry && entry.cardNum) || 1);
  const stampNumber = Math.max(1, Math.min(10, Number(entry && (entry.stampNumber !== undefined ? entry.stampNumber : entry.stampCount)) || 1));
  const acquiredDate = normalizeRewardDateTime(entry && (entry.acquiredDate || entry.earnedDate || entry.date)) || new Date().toISOString();
  return {
    id: entry && entry.id ? String(entry.id) : `stamp-${cardNum}-${stampNumber}-${index + 1}`,
    cardNum: cardNum,
    stampNumber: stampNumber,
    acquiredDate: acquiredDate,
    dateKey: normalizeStampDateKey(entry && (entry.dateKey || entry.acquiredDate || entry.earnedDate || entry.date))
  };
}

function normalizeStampHistoryList(history) {
  if (!Array.isArray(history)) return [];
  const merged = {};
  history.forEach(function (entry, index) {
    const normalized = normalizeSingleStampHistoryEntry(entry, index);
    const key = `${normalized.cardNum}:${normalized.stampNumber}`;
    if (!merged[key] || new Date(normalized.acquiredDate).getTime() >= new Date(merged[key].acquiredDate).getTime()) {
      merged[key] = normalized;
    }
  });
  return Object.keys(merged).map(function (key) {
    return merged[key];
  }).sort(function (a, b) {
    const diff = new Date(b.acquiredDate).getTime() - new Date(a.acquiredDate).getTime();
    if (diff !== 0) return diff;
    if (Number(b.cardNum) !== Number(a.cardNum)) return Number(b.cardNum) - Number(a.cardNum);
    return Number(b.stampNumber) - Number(a.stampNumber);
  });
}

function selectLatestRewardDateTime(values) {
  return (Array.isArray(values) ? values : []).reduce(function (latest, value) {
    const normalized = normalizeRewardDateTime(value);
    if (!normalized) return latest;
    if (!latest) return normalized;
    return new Date(normalized).getTime() >= new Date(latest).getTime() ? normalized : latest;
  }, '');
}

function getLatestStampHistoryDateTime(history) {
  const normalizedHistory = normalizeStampHistoryList(history);
  return normalizedHistory.length ? normalizedHistory[0].acquiredDate : '';
}

function deriveLastStampAt(statusLike, normalizedHistory) {
  const source = statusLike || {};
  const history = normalizedHistory || normalizeStampHistoryList(source.stampHistory);
  return selectLatestRewardDateTime([
    source.lastStampAt,
    history.length ? history[0].acquiredDate : '',
    source.lastStampDate
  ]);
}

function mergeRewardLists(leftRewards, rightRewards) {
  return normalizeRewardList([].concat(leftRewards || [], rightRewards || []));
}

// 管理者がスタンプ・特典を直接編集した時刻。端末ごとに「どこまで反映したか」を覚えておく。
const ADMIN_REWARD_EDIT_STORAGE_KEY = 'mayumi_admin_reward_edit_at';

function hasUnappliedAdminRewardEdit(adminSetAt) {
  const stamp = String(adminSetAt || '').trim();
  if (!stamp) return false;
  let applied = '';
  try { applied = localStorage.getItem(ADMIN_REWARD_EDIT_STORAGE_KEY) || ''; } catch (e) { }
  return stamp !== applied;
}

function markAdminRewardEditApplied(adminSetAt) {
  try { localStorage.setItem(ADMIN_REWARD_EDIT_STORAGE_KEY, String(adminSetAt || '')); } catch (e) { }
}

function mergeRewardStatuses(primaryStatus, secondaryStatus) {
  const primary = getComparableRewardStatus(primaryStatus);
  const secondary = getComparableRewardStatus(secondaryStatus);
  const mergedStampHistory = normalizeStampHistoryList([].concat(primary.stampHistory || [], secondary.stampHistory || []));
  const mergedLastStampAt = selectLatestRewardDateTime([
    deriveLastStampAt(primary, primary.stampHistory),
    deriveLastStampAt(secondary, secondary.stampHistory),
    mergedStampHistory.length ? mergedStampHistory[0].acquiredDate : ''
  ]);
  return {
    stampCount: Math.max(Number(primary.stampCount || 0), Number(secondary.stampCount || 0)),
    stampCardNum: Math.max(Number(primary.stampCardNum || 1), Number(secondary.stampCardNum || 1)),
    rewards: mergeRewardLists(primary.rewards, secondary.rewards),
    stampHistory: mergedStampHistory,
    lastStampDate: normalizeStampDateKey(primary.lastStampDate || secondary.lastStampDate || mergedLastStampAt),
    lastStampAt: mergedLastStampAt,
    stampAchievedDate: [primary.stampAchievedDate, secondary.stampAchievedDate].sort().pop() || ''
  };
}

function recordStampHistoryEntry(cardNum, stampNumber, acquiredDate) {
  STAMP_HISTORY = normalizeStampHistoryList([{
    id: `stamp-${cardNum}-${stampNumber}`,
    cardNum: Math.max(1, Number(cardNum) || 1),
    stampNumber: Math.max(1, Math.min(10, Number(stampNumber) || 1)),
    acquiredDate: normalizeRewardDateTime(acquiredDate) || new Date().toISOString()
  }].concat(STAMP_HISTORY));
  try {
    localStorage.setItem(STAMP_HISTORY_STORAGE_KEY, JSON.stringify(STAMP_HISTORY));
  } catch (e) { }
  return STAMP_HISTORY;
}

function getRewardGachaPrizeMeta(rewardName) {
  const normalized = String(rewardName || '').trim();
  const matched = REWARD_GACHA_PRIZE_POOL.find(function (prize) {
    return prize.rewardName === normalized ||
      prize.rankLabel === normalized ||
      (normalized && normalized.indexOf(prize.rankLabel) === 0);
  });
  if (matched) {
    return Object.assign({}, matched);
  }
  return {
    key: 'SPECIAL',
    rankLabel: 'ごほうび獲得',
    rewardName: normalized || '特典プレゼント',
    capsuleColor: '#d9c5a2',
    accentColor: '#8d6c46',
    message: '受付でその時の特典をお受け取りください。',
    note: ''
  };
}

function cloneRewardGachaPrizePool(pool) {
  return (Array.isArray(pool) ? pool : DEFAULT_REWARD_GACHA_PRIZE_POOL).map(function (prize) {
    return Object.assign({}, prize);
  });
}

function normalizeRewardGachaProbability(value, fallback) {
  const numeric = Number(value);
  if (!isFinite(numeric)) return Math.max(0, Number(fallback) || 0);
  return Math.max(0, Math.min(100, Math.round(numeric * 10) / 10));
}

function normalizeRewardGachaMonthKey(value) {
  const normalized = String(value || '').trim();
  return /^\d{4}-\d{2}$/.test(normalized) ? normalized : '';
}

function getCurrentRewardGachaMonthKey() {
  const now = new Date();
  return now.getFullYear() + '-' + String(now.getMonth() + 1).padStart(2, '0');
}

function getRewardGachaPrizeNote(prizeMeta) {
  const prize = prizeMeta && typeof prizeMeta === 'object'
    ? prizeMeta
    : getRewardGachaPrizeMeta(prizeMeta);
  const rewardNote = prize && prize.rewardNote;
  const fallbackNote = prize && prize.note;
  return String((String(rewardNote || '').trim() ? rewardNote : fallbackNote) || '').trim();
}

function getRewardGachaPrizeContent(prizeMeta) {
  const prize = prizeMeta && typeof prizeMeta === 'object'
    ? prizeMeta
    : getRewardGachaPrizeMeta(prizeMeta);
  const rewardName = String(prize && prize.rewardName || '').trim();
  const rankLabel = String(prize && prize.rankLabel || '').trim();
  if (rankLabel && rewardName.indexOf(rankLabel) === 0) {
    const content = rewardName.slice(rankLabel.length).trim();
    if (content) return content;
  }
  return rewardName || 'プレゼント';
}

// 景品の写真（院長 2026-12-14）。管理画面の月別ガチャ特典設定で上げた写真の住所だけを通す
function safeRewardGachaImageUrl(value) {
  const url = String(value || '').trim();
  return /^https?:\/\//.test(url) ? url : '';
}

function normalizeRewardGachaPrizeConfig(prizes) {
  const fallbackByKey = {};
  DEFAULT_REWARD_GACHA_PRIZE_POOL.forEach(function (prize) {
    fallbackByKey[prize.key] = prize;
  });
  const sortedProbabilities = REWARD_GACHA_RANK_KEYS.map(function (key) {
    const prize = prizes && prizes[key] || {};
    const fallbackPrize = fallbackByKey[key] || {};
    return normalizeRewardGachaProbability(prize.probability, fallbackPrize.weight);
  }).sort(function (a, b) {
    return a - b;
  });
  const normalized = {};
  REWARD_GACHA_RANK_KEYS.forEach(function (key, index) {
    const prize = prizes && prizes[key] || {};
    normalized[key] = {
      content: String(prize.content || '').trim(),
      note: String(prize.note || '').trim(),
      image: safeRewardGachaImageUrl(prize.image),
      probability: sortedProbabilities[index]
    };
  });
  return normalized;
}

function buildRewardGachaPrizePoolFromConfig(configEntry) {
  const normalizedPrizes = normalizeRewardGachaPrizeConfig(configEntry && configEntry.prizes);
  return DEFAULT_REWARD_GACHA_PRIZE_POOL.map(function (basePrize) {
    const savedPrize = normalizedPrizes[basePrize.key] || {};
    return {
      key: basePrize.key,
      rankLabel: basePrize.rankLabel,
      rewardName: savedPrize.content
        ? basePrize.rankLabel + ' ' + savedPrize.content
        : basePrize.rankLabel + 'プレゼント',
      capsuleColor: basePrize.capsuleColor,
      accentColor: basePrize.accentColor,
      message: basePrize.message,
      note: String(savedPrize.note || '').trim(),
      image: safeRewardGachaImageUrl(savedPrize.image),
      weight: normalizeRewardGachaProbability(savedPrize.probability, basePrize.weight)
    };
  });
}

function buildRewardGachaMonthEntry(monthKey, prizes) {
  return {
    month: normalizeRewardGachaMonthKey(monthKey) || getCurrentRewardGachaMonthKey(),
    prizes: normalizeRewardGachaPrizeConfig(prizes)
  };
}

function getActiveRewardGachaConfigEntry(config, monthKey) {
  const normalizedMonth = normalizeRewardGachaMonthKey(monthKey) || getCurrentRewardGachaMonthKey();
  const monthlyPrizes = Array.isArray(config && config.monthlyPrizes) ? config.monthlyPrizes : [];
  if (!monthlyPrizes.length) {
    return null;
  }
  let exactMatch = null;
  let latestPrevious = null;
  for (let i = 0; i < monthlyPrizes.length; i++) {
    const entry = monthlyPrizes[i];
    const entryMonth = normalizeRewardGachaMonthKey(entry && entry.month);
    if (!entryMonth) continue;
    if (entryMonth === normalizedMonth) {
      exactMatch = entry;
      break;
    }
    if (entryMonth <= normalizedMonth) {
      latestPrevious = entry;
    }
  }
  return exactMatch || latestPrevious || monthlyPrizes[monthlyPrizes.length - 1] || null;
}

function resolveRewardGachaResultEntry(prizeMeta, prize) {
  if (prizeMeta && typeof prizeMeta === 'object' && prizeMeta.rewardName && prizeMeta.expiryDate) {
    return prizeMeta;
  }
  const currentReward = getCurrentCardReward();
  if (!currentReward) return prizeMeta && typeof prizeMeta === 'object' ? prizeMeta : null;
  const currentPrize = getRewardGachaPrizeMeta(currentReward.rewardName);
  if (currentPrize.key === (prize && prize.key)) {
    return Object.assign({}, currentReward, prizeMeta && typeof prizeMeta === 'object' ? prizeMeta : {});
  }
  return prizeMeta && typeof prizeMeta === 'object' ? prizeMeta : null;
}

function buildRewardGachaOtherPrizesHtml(activePrizeKey) {
  const otherPrizes = REWARD_GACHA_PRIZE_POOL.filter(function (prize) {
    return prize.key !== activePrizeKey;
  });
  if (!otherPrizes.length) return '';
  return [
    '<div class="gacha-result-lineup-title">今回の他の賞品</div>',
    '<div class="gacha-result-lineup-list">',
    otherPrizes.map(function (prize) {
      return `
        <div class="gacha-result-lineup-item">
          ${prize.image ? `<img src="${escapeHtml(prize.image)}" alt="" loading="lazy" style="display:block;width:64px;height:64px;object-fit:cover;border-radius:10px;margin:0 auto 6px;">` : ''}
          <span class="gacha-result-lineup-rank" style="color:${prize.accentColor};">${escapeHtml(prize.rankLabel)}</span>
          <span class="gacha-result-lineup-name">${escapeHtml(getRewardGachaPrizeContent(prize))}</span>
        </div>
      `;
    }).join(''),
    '</div>'
  ].join('');
}

function getCurrentCardReward(cardNum) {
  const targetCardNum = Math.max(1, Number(cardNum || stampCardNum) || 1);
  return normalizeRewardList(EARNED_REWARDS).find(function (reward) {
    return Math.max(1, Number(reward && reward.cardNum) || 1) === targetCardNum;
  }) || null;
}

function hasCurrentCardReward(cardNum) {
  return !!getCurrentCardReward(cardNum);
}

function drawRewardGachaWeightedPrize() {
  const totalWeight = REWARD_GACHA_PRIZE_POOL.reduce(function (sum, prize) {
    return sum + Math.max(0, Number(prize.weight) || 0);
  }, 0);
  if (totalWeight <= 0) {
    return Object.assign({}, REWARD_GACHA_PRIZE_POOL[REWARD_GACHA_PRIZE_POOL.length - 1] || DEFAULT_REWARD_GACHA_PRIZE_POOL[DEFAULT_REWARD_GACHA_PRIZE_POOL.length - 1]);
  }
  let roll = Math.random() * totalWeight;
  for (let i = 0; i < REWARD_GACHA_PRIZE_POOL.length; i++) {
    roll -= Math.max(0, Number(REWARD_GACHA_PRIZE_POOL[i].weight) || 0);
    if (roll < 0) {
      return Object.assign({}, REWARD_GACHA_PRIZE_POOL[i]);
    }
  }
  return Object.assign({}, REWARD_GACHA_PRIZE_POOL[REWARD_GACHA_PRIZE_POOL.length - 1]);
}

function buildLocalGachaReward(prizeMeta) {
  const achievedAt = normalizeRewardDateTime(localStorage.getItem('mayumi_stamp_10_date')) || new Date().toISOString();
  const expiryDate = new Date(achievedAt);
  expiryDate.setMonth(expiryDate.getMonth() + 1);
  return normalizeSingleReward({
    id: 'reward-' + Date.now() + '-' + Math.floor(Math.random() * 1000),
    cardNum: stampCardNum,
    rewardName: prizeMeta.rewardName,
    rewardNote: String(prizeMeta && prizeMeta.note || ''),
    earnedDate: achievedAt,
    expiryDate: expiryDate.toISOString(),
    used: false
  }, 0);
}

// ルーレット盤の区切り（院長の依頼 2026-11-16）。区切りの大きさは当たりやすさ（weight）に合わせる。
// 見た目と実際の当たりやすさがずれないように。当たりやすさがすべて 0 のときは同じ大きさ。
function getRewardRouletteSegments() {
  const pool = REWARD_GACHA_PRIZE_POOL;
  const weights = pool.map(function (prize) { return Math.max(0, Number(prize.weight) || 0); });
  const total = weights.reduce(function (a, b) { return a + b; }, 0);
  let start = 0;
  return pool.map(function (prize, i) {
    const size = total > 0 ? (weights[i] / total) * 360 : 360 / pool.length;
    const seg = { prize: prize, start: start, end: start + size };
    start += size;
    return seg;
  }).filter(function (seg) { return seg.end - seg.start > 0.01; });
}

function renderRewardGachaCapsules(activePrizeKey) {
  const wheel = document.getElementById('rewardGachaCapsules');
  const label = document.getElementById('rewardGachaSlotWindow');
  if (!wheel || !label) return;
  const segments = getRewardRouletteSegments();
  wheel.style.background = 'conic-gradient(' + segments.map(function (seg) {
    return `${seg.prize.capsuleColor} ${seg.start}deg ${seg.end}deg`;
  }).join(', ') + ')';
  wheel.innerHTML = segments.map(function (seg) {
    const mid = (seg.start + seg.end) / 2;
    const isActive = activePrizeKey && seg.prize.key === activePrizeKey;
    // 細すぎる区切り（20度未満）は字を小さく
    const small = seg.end - seg.start < 20 ? ' small' : '';
    return `<span class="roulette-label${small}${isActive ? ' active' : ''}" style="transform: rotate(${mid}deg) translateY(-72px); color:${seg.prize.accentColor};">${escapeHtml(seg.prize.rankLabel)}</span>`;
  }).join('') + segments.map(function (seg) {
    return `<span class="roulette-divider" style="transform: rotate(${seg.start}deg);"></span>`;
  }).join('');

  const slotPrize = activePrizeKey
    ? (REWARD_GACHA_PRIZE_POOL.find(function (prize) { return prize.key === activePrizeKey; }) || null)
    : null;
  label.textContent = slotPrize ? `${slotPrize.rankLabel}！` : '';
  label.style.color = slotPrize ? slotPrize.accentColor : '';
}

// いま盤が何度回っているか（回っている途中の CSS の回転から読む）
function getRewardRouletteAngle(wheel) {
  const t = getComputedStyle(wheel).transform;
  if (!t || t === 'none') return 0;
  const m = t.match(/matrix\(([^)]+)\)/);
  if (!m) return 0;
  const v = m[1].split(',').map(Number);
  const deg = Math.atan2(v[1], v[0]) * 180 / Math.PI;
  return (deg + 360) % 360;
}

// 当たった特典の区切りの中で止める。上の▼が指すのは、盤の (360 - 回転) 度の場所
function stopRewardRouletteAt(prizeKey) {
  const wheel = document.getElementById('rewardGachaCapsules');
  if (!wheel) return Promise.resolve();
  const seg = getRewardRouletteSegments().find(function (s) { return s.prize.key === prizeKey; });
  const current = getRewardRouletteAngle(wheel);
  wheel.classList.remove('spinning');
  wheel.style.transition = 'none';
  wheel.style.transform = `rotate(${current}deg)`;
  void wheel.offsetWidth; // いまの角度から続けて回すため、いったん描き直させる
  let land = 0;
  if (seg) {
    // 区切りの端ぎりぎりで止まらないよう、まん中寄り（幅の 15%〜85%）のどこか
    const width = seg.end - seg.start;
    land = seg.start + width * (0.15 + Math.random() * 0.7);
  }
  const want = (360 - land) % 360;
  const delta = ((want - current) % 360 + 360) % 360;
  const target = current + 360 * 3 + delta;
  return new Promise(function (resolve) {
    let done = false;
    const finish = function () { if (!done) { done = true; resolve(); } };
    wheel.addEventListener('transitionend', finish, { once: true });
    setTimeout(finish, 4200);
    wheel.style.transition = 'transform 3.6s cubic-bezier(0.12, 0.6, 0.18, 1)';
    wheel.style.transform = `rotate(${target}deg)`;
  });
}

function showRewardGachaResult(prizeMeta, options) {
  const result = document.getElementById('rewardGachaResult');
  const badge = document.getElementById('rewardGachaResultBadge');
  const rank = document.getElementById('rewardGachaResultRank');
  const name = document.getElementById('rewardGachaResultName');
  const expiry = document.getElementById('rewardGachaResultExpiry');
  const message = document.getElementById('rewardGachaResultMessage');
  const note = document.getElementById('rewardGachaResultNote');
  const otherPrizes = document.getElementById('rewardGachaOtherPrizes');
  const gift = document.getElementById('rewardGachaResultGift');
  const drawBtn = document.getElementById('rewardGachaDrawBtn');
  const nextBtn = document.getElementById('rewardGachaNextBtn');
  const handleBtn = document.getElementById('rewardGachaHandleBtn');
  const status = document.getElementById('rewardGachaStatus');
  const machine = document.getElementById('rewardGachaMachine');
  const prize = getRewardGachaPrizeMeta(prizeMeta && prizeMeta.rewardName ? prizeMeta.rewardName : prizeMeta);
  const rewardEntry = resolveRewardGachaResultEntry(prizeMeta, prize);
  const alreadyDrawn = !!(options && options.alreadyDrawn);
  const prizeContent = getRewardGachaPrizeContent(rewardEntry || prize);
  const noteText = getRewardGachaPrizeNote(rewardEntry) || getRewardGachaPrizeNote(prizeMeta) || getRewardGachaPrizeNote(prize);
  const expiryText = rewardEntry && rewardEntry.expiryDate ? formatCustomerDateYmd(rewardEntry.expiryDate) : '';

  if (gift) {
    // 景品の写真があれば 🎁 の代わりに出す（院長 2026-12-14）。当たった時の写真（特典に残したもの）を先に使う
    const photo = safeRewardGachaImageUrl(rewardEntry && rewardEntry.rewardImage) || safeRewardGachaImageUrl(prize.image);
    if (photo) {
      gift.innerHTML = `<img src="${escapeHtml(photo)}" alt="${escapeHtml(prizeContent)}" style="display:block;width:100%;height:100%;object-fit:cover;border-radius:inherit;">`;
      gift.style.padding = '0';
      gift.style.overflow = 'hidden';
      // 写真は 🎁 の枠（.gacha-result-illust 110px）より大きめに（商品が分かるように）
      gift.style.width = '100%';
      gift.style.height = '100%';
      if (gift.parentElement) {
        gift.parentElement.style.width = '180px';
        gift.parentElement.style.height = '180px';
      }
    } else {
      gift.textContent = '🎁';
      gift.style.padding = '';
      gift.style.overflow = '';
      gift.style.width = '';
      gift.style.height = '';
      if (gift.parentElement) {
        gift.parentElement.style.width = '';
        gift.parentElement.style.height = '';
      }
    }
  }

  if (result) result.style.display = 'block';
  if (badge) {
    badge.textContent = alreadyDrawn ? `${prize.rankLabel} 獲得済み` : `${prize.rankLabel} が当たりました`;
    badge.style.color = prize.accentColor;
  }
  // ランク表示（○賞）
  if (rank) {
    rank.textContent = prize.rankLabel || prize.rewardName;
    rank.style.color = prize.accentColor;
  }
  if (name) {
    name.textContent = prizeContent;
    name.style.display = 'block';
  }
  if (expiry) {
    const showExpiry = !!expiryText;
    expiry.textContent = showExpiry ? `有効期限: ${expiryText}まで` : '';
    expiry.style.display = showExpiry ? 'inline-flex' : 'none';
  }
  if (message) {
    message.innerHTML = `${escapeHtml(prize.message)}<br>受け取りの際は受付へお声かけください。`;
  }
  if (note) {
    if (noteText) {
      note.innerHTML = `<strong>説明書き・注意書き</strong><br>${escapeHtml(noteText).replace(/\n/g, '<br>')}`;
      note.style.display = 'block';
    } else {
      note.innerHTML = '';
      note.style.display = 'none';
    }
  }
  if (otherPrizes) {
    const otherPrizesHtml = buildRewardGachaOtherPrizesHtml(prize.key);
    otherPrizes.innerHTML = otherPrizesHtml;
    otherPrizes.style.display = otherPrizesHtml ? 'block' : 'none';
  }
  if (drawBtn) drawBtn.style.display = 'none';
  if (nextBtn) nextBtn.style.display = 'block';
  if (handleBtn) handleBtn.disabled = true;
  if (status) {
    status.textContent = alreadyDrawn
      ? 'このカードのルーレットの結果は保存済みです。次のスタンプカードへ進めます。'
      : 'ルーレットの結果を保存しました。次のスタンプカードを始められます。';
  }
  if (machine) {
    machine.classList.remove('rolling');
    machine.classList.add('result-ready');
  }
  renderRewardGachaCapsules(prize.key);
  lastRewardGachaResult = prize;
}

function resetRewardGachaModal() {
  const machine = document.getElementById('rewardGachaMachine');
  const result = document.getElementById('rewardGachaResult');
  const drawBtn = document.getElementById('rewardGachaDrawBtn');
  const nextBtn = document.getElementById('rewardGachaNextBtn');
  const closeBtn = document.getElementById('rewardGachaCloseBtn');
  const handleBtn = document.getElementById('rewardGachaHandleBtn');
  const status = document.getElementById('rewardGachaStatus');
  const currentReward = getCurrentCardReward();

  if (machine) {
    machine.classList.remove('rolling', 'result-ready');
  }
  const rouletteWheel = document.getElementById('rewardGachaCapsules');
  if (rouletteWheel && !rewardRouletteState) {
    rouletteWheel.classList.remove('spinning');
    rouletteWheel.style.transition = 'none';
    rouletteWheel.style.transform = '';
    if (drawBtn) drawBtn.textContent = '🎯 スタート';
  }
  if (result) {
    result.style.display = 'none';
  }
  if (drawBtn) {
    drawBtn.style.display = currentReward ? 'none' : 'block';
    drawBtn.disabled = false;
  }
  if (nextBtn) {
    nextBtn.style.display = currentReward ? 'block' : 'none';
  }
  if (closeBtn) {
    closeBtn.disabled = false;
  }
  if (handleBtn) {
    handleBtn.disabled = !!currentReward;
  }
  if (status) {
    status.textContent = currentReward
      ? 'このカードのルーレットの結果は保存済みです。次のスタンプカードへ進めます。'
      : '「スタート」で回して、好きなところで「ストップ」を押してください。';
  }
  renderRewardGachaCapsules(currentReward ? getRewardGachaPrizeMeta(currentReward.rewardName).key : '');
  if (currentReward) {
    showRewardGachaResult(currentReward, { alreadyDrawn: true });
  } else {
    lastRewardGachaResult = null;
  }
}

function getLocalRewardStatus() {
  let lastStampDate = '';
  let lastStampAt = '';
  let stampAchievedDate = '';
  try {
    lastStampDate = normalizeStampDateKey(localStorage.getItem('mayumi_last_stamp_date') || '');
    lastStampAt = normalizeRewardDateTime(localStorage.getItem(LAST_STAMP_AT_STORAGE_KEY) || '');
    stampAchievedDate = normalizeRewardDateTime(localStorage.getItem('mayumi_stamp_10_date') || '');
  } catch (e) { }
  const normalizedStampHistory = normalizeStampHistoryList(STAMP_HISTORY);
  const normalizedLastStampAt = deriveLastStampAt({
    lastStampAt: lastStampAt,
    lastStampDate: lastStampDate,
    stampHistory: normalizedStampHistory
  }, normalizedStampHistory);
  return {
    stampCount: Math.max(0, Math.min(10, Number(stampCount) || 0)),
    stampCardNum: Math.max(1, Number(stampCardNum) || 1),
    rewards: normalizeRewardList(EARNED_REWARDS),
    stampHistory: normalizedStampHistory,
    lastStampDate: normalizeStampDateKey(lastStampDate || normalizedLastStampAt),
    lastStampAt: normalizedLastStampAt,
    stampAchievedDate: stampAchievedDate
  };
}

function hasMeaningfulRewardStatus(status) {
  if (!status) return false;
  return Number(status.stampCount || 0) > 0 ||
    Number(status.stampCardNum || 1) > 1 ||
    (Array.isArray(status.rewards) && status.rewards.length > 0) ||
    (Array.isArray(status.stampHistory) && status.stampHistory.length > 0) ||
    !!status.lastStampDate ||
    !!status.stampAchievedDate;
}

function getComparableRewardStatus(status) {
  const normalized = status || getLocalRewardStatus();
  const stampHistory = normalizeStampHistoryList(normalized.stampHistory);
  const lastStampAt = deriveLastStampAt(normalized, stampHistory);
  return {
    stampCount: Math.max(0, Math.min(10, Number(normalized.stampCount) || 0)),
    stampCardNum: Math.max(1, Number(normalized.stampCardNum) || 1),
    rewards: normalizeRewardList(normalized.rewards),
    stampHistory: stampHistory,
    lastStampDate: normalizeStampDateKey(normalized.lastStampDate || lastStampAt),
    lastStampAt: lastStampAt,
    stampAchievedDate: normalizeRewardDateTime(normalized.stampAchievedDate)
  };
}

function rewardStatusEquals(a, b) {
  return JSON.stringify(getComparableRewardStatus(a)) === JSON.stringify(getComparableRewardStatus(b));
}

function applyRewardStatusLocally(status) {
  const next = getComparableRewardStatus(status);
  stampCount = next.stampCount;
  stampCardNum = next.stampCardNum;
  EARNED_REWARDS = next.rewards;
  STAMP_HISTORY = next.stampHistory;
  try {
    localStorage.setItem('mayumi_stamp', String(stampCount));
    localStorage.setItem('mayumi_stamp_card', String(stampCardNum));
    localStorage.setItem('mayumi_earned_rewards', JSON.stringify(EARNED_REWARDS));
    localStorage.setItem(STAMP_HISTORY_STORAGE_KEY, JSON.stringify(STAMP_HISTORY));
    if (next.lastStampDate) localStorage.setItem('mayumi_last_stamp_date', next.lastStampDate);
    else localStorage.removeItem('mayumi_last_stamp_date');
    if (next.lastStampAt) localStorage.setItem(LAST_STAMP_AT_STORAGE_KEY, next.lastStampAt);
    else localStorage.removeItem(LAST_STAMP_AT_STORAGE_KEY);
    if (next.stampAchievedDate) localStorage.setItem('mayumi_stamp_10_date', next.stampAchievedDate);
    else localStorage.removeItem('mayumi_stamp_10_date');
  } catch (e) { }
  updateStampUI();
  renderEarnedRewards();
}

async function syncRewardStatus(force) {
  if (!_profile || !_profile.memberId) return null;
  const localStatus = getLocalRewardStatus();
  if (!force && lastSyncedRewardStatus && rewardStatusEquals(localStatus, lastSyncedRewardStatus)) {
    return lastSyncedRewardStatus;
  }
  const activityProfile = getUserActivityProfilePayload();
  const res = await postToGAS({
    type: 'syncUserRewardStatus',
    memberId: _profile.memberId,
    name: activityProfile.name,
    phone: activityProfile.phone,
    birthday: activityProfile.birthday,
    address: activityProfile.address,
    stampCount: localStatus.stampCount,
    stampCardNum: localStatus.stampCardNum,
    rewards: localStatus.rewards,
    stampHistory: localStatus.stampHistory,
    lastStampDate: localStatus.lastStampDate,
    lastStampAt: localStatus.lastStampAt,
    stampAchievedDate: localStatus.stampAchievedDate
  });
  if (res && res.status === 'ok' && res.rewardStatus) {
    lastSyncedRewardStatus = getComparableRewardStatus(res.rewardStatus);
    applyRewardStatusLocally(lastSyncedRewardStatus);
  }
  return res;
}

function renderStampGrid(id, count) {
  const grid = document.getElementById(id);
  if (!grid) return;
  grid.innerHTML = '';
  for (let i = 0; i < 10; i++) {
    const cell = document.createElement('div');
    cell.className = 'stamp-cell ' + (i < count ? 'filled' : 'empty');
    // 押したマスは、手とハートの丸いスタンプの絵（院長の依頼 2026-11-16。前は 🌿）
    if (i < count) cell.innerHTML = '<img class="stamp-cell-img" src="img/visit-stamp.png?v=20261116-01" alt="スタンプ">';
    grid.appendChild(cell);
  }
}

// スタンプが7〜9個の方に、今月の特典ルーレットの景品を小さく並べる（院長 2026-12-14）。
// 「あれが当たるかも」と思っていただき、次のご来院につなげる。10個そろったら出さない（ルーレットのボタンが出るため）
function renderStampPrizePreview(rem) {
  const footer = document.getElementById('homeStampMsg') && document.getElementById('homeStampMsg').closest('.stamp-footer');
  if (!footer) return;
  let box = document.getElementById('homeStampPrizePreview');
  const show = rem > 0 && rem <= 3 && Array.isArray(REWARD_GACHA_PRIZE_POOL) && REWARD_GACHA_PRIZE_POOL.length;
  if (!show) {
    if (box) box.remove();
    return;
  }
  if (!box) {
    box = document.createElement('div');
    box.id = 'homeStampPrizePreview';
    box.style.cssText = 'margin:10px 0 4px;padding:10px 12px;border-radius:14px;background:linear-gradient(135deg,#fffaf0,#fdf1e6);border:1px solid rgba(212,183,140,0.35);';
    footer.parentNode.insertBefore(box, footer.nextSibling);
  }
  const items = REWARD_GACHA_PRIZE_POOL.map(function (prize) {
    const photo = safeRewardGachaImageUrl(prize.image);
    const pic = photo
      ? `<img src="${escapeHtml(photo)}" alt="" loading="lazy" style="display:block;width:54px;height:54px;object-fit:cover;border-radius:10px;margin:0 auto 4px;">`
      : `<div style="width:54px;height:54px;border-radius:10px;margin:0 auto 4px;background:#fff;display:flex;align-items:center;justify-content:center;font-size:26px;">🎁</div>`;
    return `<div style="flex:1;min-width:0;text-align:center;">${pic}
      <div style="font-size:11px;font-weight:700;color:${prize.accentColor};">${escapeHtml(prize.rankLabel)}</div>
      <div style="font-size:10.5px;color:var(--text-light);line-height:1.35;overflow:hidden;display:-webkit-box;-webkit-line-clamp:2;-webkit-box-orient:vertical;">${escapeHtml(getRewardGachaPrizeContent(prize))}</div></div>`;
  }).join('');
  box.innerHTML = `<div style="font-size:12px;font-weight:700;color:var(--sage-dark);margin-bottom:8px;">🎯 あと${rem}回で特典ルーレット！今月の景品</div>
    <div style="display:flex;gap:6px;">${items}</div>`;
}

function updateStampUI() {
  renderStampGrid('homeStampGrid', stampCount);

  const rem = Math.max(0, 10 - stampCount);
  const elNum = document.getElementById('homeStampNum');
  if (elNum) elNum.textContent = stampCount;
  const elCount = document.getElementById('homeStampCount');
  if (elCount) elCount.textContent = stampCount;

  const currentReward = getCurrentCardReward();
  let msg = rem > 0
    ? `あと${rem}回でプレゼント🎁`
    : (currentReward
      ? '達成済み🎉 ルーレットの結果を受け取りました。新しいカードを始められます。'
      : '達成済み🎉 特典ルーレットを回せます！');

  if (rem === 0) {
    const achievedAt = localStorage.getItem('mayumi_stamp_10_date');
    if (achievedAt) {
      const achievedDate = new Date(achievedAt);
      const expiryDate = new Date(achievedDate);
      expiryDate.setMonth(expiryDate.getMonth() + 1);
      const diffMs = expiryDate - new Date();
      const diffDays = Math.ceil(diffMs / (1000 * 60 * 60 * 24));
      msg += diffDays > 0
        ? `<br><span style="font-size:12px; color:var(--danger); font-weight:bold;">受取期限: あと${diffDays}日</span>`
        : `<br><span style="font-size:12px; color:var(--danger); font-weight:bold;">受取期限: 本日まで</span>`;
    }
  }

  const elMsg = document.getElementById('homeStampMsg');
  if (elMsg) elMsg.innerHTML = msg;
  renderStampPrizePreview(rem);

  const cardLabel = document.getElementById('homeStampCardLabel');
  if (cardLabel) cardLabel.textContent = `${stampCardNum}枚目`;

  const newCardBtn = document.getElementById('stampNewCardBtn');
  if (newCardBtn) {
    newCardBtn.style.display = stampCount >= 10 ? 'block' : 'none';
    if (stampCount >= 10) {
      newCardBtn.textContent = currentReward ? '🌸 新しいスタンプカードを取得' : '🎯 特典ルーレットを回す';
      newCardBtn.onclick = currentReward ? startNewCard : openRewardGachaModal;
    }
  }
}

function addStamp() {
  const today = getTodayStampKey();
  const acquiredAt = new Date().toISOString();
  let lastStampDate = '';
  try {
    lastStampDate = normalizeStampDateKey(localStorage.getItem('mayumi_last_stamp_date'));
  } catch (e) { }

  if (lastStampDate === today) {
    showToast('本日はすでにスタンプを取得済みです。来院スタンプは1日1回までです！');
    return;
  }
  if (stampCount >= 10) {
    showToast(hasCurrentCardReward() ? '達成済みです。新しいスタンプカードを始めてください。' : '達成済みです。特典ルーレットを回してください。');
    return;
  }

  stampCount += 1;
  recordStampHistoryEntry(stampCardNum, stampCount, acquiredAt);
  try {
    localStorage.setItem('mayumi_stamp', String(stampCount));
    localStorage.setItem('mayumi_last_stamp_date', today);
    localStorage.setItem(LAST_STAMP_AT_STORAGE_KEY, acquiredAt);
    if (stampCount === 10) {
      localStorage.setItem('mayumi_stamp_10_date', acquiredAt);
    }
  } catch (e) { }

  updateStampUI();
  renderEarnedRewards();
  const reachedMilestone = stampCount === 10;
  if (reachedMilestone) {
    triggerConfetti();
  }
  updateStampModalPresentation(reachedMilestone);
  document.getElementById('stampPopMsg').textContent = reachedMilestone
    ? 'ご来院ありがとうございます！10個達成です。特典ルーレットを回せます。'
    : 'ご来院ありがとうございます！スタンプを1つ追加しました！';
  document.getElementById('stampPopCount').textContent = `現在 ${stampCount} / 10`;

  openModal('stampModal');
  syncRewardStatus();
}

function handleStampMilestoneAction() {
  if (hasCurrentCardReward()) {
    startNewCard();
    return;
  }
  openRewardGachaModal();
}

async function openRewardGachaModal() {
  if (stampCount < 10) {
    showToast('スタンプが10個たまると特典ルーレットを回せます。');
    return;
  }
  await loadCurrentMonthlyReward();
  closeModal('stampModal');
  resetRewardGachaModal();
  openModal('rewardGachaModal');
}

// ルーレットの状態: '' → 'spinning'（スタートを押した。ストップ待ち）→ 'stopping'（止まるのを待つ）
let rewardRouletteState = '';
let rewardRouletteRequest = null;

// 当たりを決める（サーバー）。通じないときは、これまでどおり端末で決めて記録する
async function requestRewardGachaResult() {
  let res = null;
  if (_profile && _profile.memberId) {
    res = await postToGAS({
      type: 'drawRewardGacha',
      memberId: _profile.memberId
    });
  }

  if (!res || res.status !== 'ok') {
    const fallbackPrize = drawRewardGachaWeightedPrize();
    const localReward = buildLocalGachaReward(fallbackPrize);
    const nextStatus = getComparableRewardStatus({
      stampCount: stampCount,
      stampCardNum: stampCardNum,
      rewards: [localReward].concat(normalizeRewardList(EARNED_REWARDS)),
      lastStampDate: normalizeStampDateKey(localStorage.getItem('mayumi_last_stamp_date') || ''),
      lastStampAt: normalizeRewardDateTime(localStorage.getItem(LAST_STAMP_AT_STORAGE_KEY) || ''),
      stampAchievedDate: normalizeRewardDateTime(localStorage.getItem('mayumi_stamp_10_date') || '')
    });
    applyRewardStatusLocally(nextStatus);
    lastSyncedRewardStatus = nextStatus;
    res = {
      status: 'ok',
      rewardStatus: nextStatus,
      drawnReward: Object.assign({}, fallbackPrize)
    };
  } else if (res.rewardStatus) {
    lastSyncedRewardStatus = getComparableRewardStatus(res.rewardStatus);
    applyRewardStatusLocally(lastSyncedRewardStatus);
  }
  return res;
}

// 「スタート」と「ストップ」は同じボタン。
// **当たりはスタートを押したときにサーバーが決める。**ストップを押す時点では結果は変わらない
// （押し方で当たりを狙えると、管理画面で決めた当たりやすさが崩れるため）。盤はその特典の区切りで止まる。
async function drawRewardGacha() {
  if (rewardRouletteState === 'spinning') return stopRewardRoulette();
  if (isRewardGachaDrawing) return;
  if (stampCount < 10) {
    showToast('スタンプが10個たまると特典ルーレットを回せます。');
    return;
  }

  const currentReward = getCurrentCardReward();
  if (currentReward) {
    showRewardGachaResult(currentReward, { alreadyDrawn: true });
    return;
  }

  const drawBtn = document.getElementById('rewardGachaDrawBtn');
  const closeBtn = document.getElementById('rewardGachaCloseBtn');
  const wheel = document.getElementById('rewardGachaCapsules');
  const status = document.getElementById('rewardGachaStatus');

  isRewardGachaDrawing = true;
  rewardRouletteState = 'spinning';
  renderRewardGachaCapsules();
  if (wheel) {
    wheel.style.transition = 'none';
    wheel.style.transform = '';
    wheel.classList.add('spinning');
  }
  if (closeBtn) closeBtn.disabled = true;
  if (status) status.textContent = '好きなところで「ストップ」を押してください。';
  if (drawBtn) {
    drawBtn.textContent = '✋ ストップ';
    // 押してすぐ止められないよう、少しだけ回してからストップを押せるようにする
    drawBtn.disabled = true;
    setTimeout(function () { if (rewardRouletteState === 'spinning') drawBtn.disabled = false; }, 900);
  }
  rewardRouletteRequest = requestRewardGachaResult();
  // 先に失敗が分かったら、回すのをやめて元に戻す
  rewardRouletteRequest.catch(function (err) { failRewardRoulette(err); });
}

async function stopRewardRoulette() {
  if (rewardRouletteState !== 'spinning') return;
  rewardRouletteState = 'stopping';
  const drawBtn = document.getElementById('rewardGachaDrawBtn');
  const closeBtn = document.getElementById('rewardGachaCloseBtn');
  const status = document.getElementById('rewardGachaStatus');
  if (drawBtn) drawBtn.disabled = true;
  if (status) status.textContent = 'ルーレットが止まります…';
  try {
    const res = await rewardRouletteRequest;
    const drawnReward = (res && res.drawnReward) || getCurrentCardReward();
    const prize = getRewardGachaPrizeMeta(drawnReward && drawnReward.rewardName ? drawnReward.rewardName : drawnReward);
    await stopRewardRouletteAt(prize.key);
    rewardRouletteState = '';
    isRewardGachaDrawing = false;
    showRewardGachaResult(drawnReward, { alreadyDrawn: !!(res && res.alreadyDrawn) });
    triggerConfetti();
    if (closeBtn) closeBtn.disabled = false;
  } catch (err) {
    failRewardRoulette(err);
  }
}

function failRewardRoulette(err) {
  if (!rewardRouletteState) return;
  console.log('drawRewardGacha error:', err);
  rewardRouletteState = '';
  isRewardGachaDrawing = false;
  const drawBtn = document.getElementById('rewardGachaDrawBtn');
  const closeBtn = document.getElementById('rewardGachaCloseBtn');
  const wheel = document.getElementById('rewardGachaCapsules');
  const status = document.getElementById('rewardGachaStatus');
  if (wheel) wheel.classList.remove('spinning');
  showToast('特典ルーレットの結果を受け取れませんでした。');
  if (status) status.textContent = '通信に失敗しました。もう一度「スタート」を押してください。';
  if (drawBtn) { drawBtn.disabled = false; drawBtn.textContent = '🎯 スタート'; }
  if (closeBtn) closeBtn.disabled = false;
}

async function startNewCard() {
  if (stampCount < 10) {
    showToast('スタンプが10個たまると新しいカードを開始できます。');
    return;
  }
  if (!hasCurrentCardReward()) {
    showAppAlert('新しいスタンプカードを始める前に、特典ルーレットを回してください。', {
      title: '特典ルーレットのご案内',
      confirmLabel: '閉じる'
    });
    return;
  }

  stampCount = 0;
  stampCardNum += 1;
  try {
    localStorage.setItem('mayumi_stamp', String(stampCount));
    localStorage.setItem('mayumi_stamp_card', String(stampCardNum));
    localStorage.removeItem('mayumi_stamp_10_date');
  } catch (e) { }
  updateStampUI();
  triggerConfetti();
  closeModal('stampModal');
  closeModal('rewardGachaModal');
  showToast(`🌸 ${stampCardNum}枚目のスタンプカードを開始しました！`);
  await syncRewardStatus(true);
}

function renderEarnedRewards() {
  const container = document.getElementById('earnedRewardsList');
  if (!container) return;

  const rewardHistoryItems = normalizeRewardList(EARNED_REWARDS).filter(function (reward) {
    return !reward.used;
  }).map(function (reward) {
    return {
      occurredAt: reward.earnedDate,
      entry: reward
    };
  });
  const historyItems = rewardHistoryItems.sort(function (a, b) {
    return new Date(b.occurredAt).getTime() - new Date(a.occurredAt).getTime();
  });

  if (!historyItems.length) {
    container.innerHTML = '<div style="text-align:center;font-size:13px;color:var(--text-light);padding:26px 0">未使用の特典はありません</div>';
    return;
  }

  const now = new Date();
  let html = '';
  historyItems.forEach(function (item) {
    const reward = item.entry;
    const expiry = new Date(reward.expiryDate);
    const isExpired = now > expiry;
    let statusHtml = '';
    let btnHtml = '';
    let cardStyle = 'background:#fff; border:1px solid var(--primary); opacity:1;';

    if (reward.used) {
      statusHtml = '<span style="font-size:11px; padding:3px 8px; border-radius:12px; background:#e0e0e0; color:#555;">使用済み</span>';
      cardStyle = 'background:#f9f9f9; border:1px solid #ddd; opacity:0.6;';
    } else if (isExpired) {
      statusHtml = '<span style="font-size:11px; padding:3px 8px; border-radius:12px; background:#ffebee; color:#d32f2f;">期限切れ</span>';
      cardStyle = 'background:#f9f9f9; border:1px solid #ddd; opacity:0.6;';
    } else {
      statusHtml = '<span style="font-size:11px; padding:3px 8px; border-radius:12px; background:var(--primary); color:#fff;">🎁 未使用</span>';
      btnHtml = `<button class="btn primary" style="padding:6px 12px; font-size:12px; margin-top:10px;" onclick='useReward(${JSON.stringify(reward.id)})'>使用する</button>
        <div style="font-size:11px; color:var(--text-light); text-align:center; margin-top:6px;">受付のスタッフの前で押してください</div>`;
    }

    const earnedStr = formatCustomerDateYmd(reward.earnedDate);
    const expiryStr = formatCustomerDateYmd(reward.expiryDate);
    const rewardTitle = escapeHtml(String(reward.rewardName || '特典プレゼント'));
    const rewardNoteText = getRewardGachaPrizeNote(reward);
    const rewardNoteHtml = rewardNoteText
      ? `<div style="font-size:12px; color:var(--text-main); line-height:1.7; margin-bottom:12px; padding:10px; background:#f7f3eb; border:1px solid rgba(141,108,70,0.16); border-radius:10px;">
          <strong style="display:block; margin-bottom:4px; color:var(--text-dark);">説明書き・注意書き</strong>
          ${escapeHtml(rewardNoteText).replace(/\n/g, '<br>')}
        </div>`
      : '';
    let countdownHtml = '';
    if (!reward.used && !isExpired) {
      const diffMs = expiry - now;
      const diffDays = Math.ceil(diffMs / (1000 * 60 * 60 * 24));
      countdownHtml = diffDays > 0
        ? `<div style="font-size:12px; font-weight:bold; color:var(--danger); margin-bottom:8px;">期限まで あと${diffDays}日</div>`
        : `<div style="font-size:12px; font-weight:bold; color:var(--danger); margin-bottom:8px;">期限まで 本日まで</div>`;
    }

    html += `
      <div style="padding:16px; border-radius:16px; margin-bottom:12px; display:flex; flex-direction:column; box-shadow: 0 4px 12px rgba(0,0,0,0.05); ${cardStyle}">
        <div style="display:flex; justify-content:space-between; align-items:center; margin-bottom:10px;">
          <span style="font-weight:600; font-size:12px; color:var(--text-main); background:rgba(181, 201, 168, 0.2); padding:4px 10px; border-radius:100px;">スタンプ ${reward.cardNum}枚目 特典</span>
          ${statusHtml}
        </div>
        ${safeRewardGachaImageUrl(reward.rewardImage) ? `<img src="${escapeHtml(safeRewardGachaImageUrl(reward.rewardImage))}" alt="" loading="lazy" style="display:block;width:100%;max-width:220px;aspect-ratio:1/1;object-fit:cover;border-radius:14px;margin:0 auto 12px;">` : ''}
        <div style="font-size:18px; font-weight:bold; color:var(--text-dark); margin-bottom:10px;">${rewardTitle}</div>
        ${rewardNoteHtml}
        <div style="font-size:13px; color:var(--sage-dark); font-weight:500; line-height:1.5; margin-bottom:12px; padding:10px; background:var(--cream); border-radius:8px;">
          🎁 <strong>受け取りの際は受付へお声かけください。</strong><br>
          ※ 特典は達成当日から使用できます。<br>
          ※ 受取期間は特典獲得から1ヶ月で、一度使用すると再度は使用できません。
        </div>
        ${countdownHtml}
        <div style="font-size:12px; color:var(--text-light); line-height:1.5; margin-bottom:12px;">獲得日: ${earnedStr} <br> 有効期限: ${expiryStr}まで</div>
        ${btnHtml}
      </div>
    `;
  });

  container.innerHTML = html;

  const badge = document.getElementById('badge-mypage');
  if (badge) {
    const hasExpiring = EARNED_REWARDS.some(function (reward) {
      if (reward.used) return false;
      const expiry = new Date(reward.expiryDate);
      if (now > expiry) return false;
      const diffMs = expiry - now;
      const diffDays = Math.ceil(diffMs / (1000 * 60 * 60 * 24));
      return diffDays <= 7;
    });
    badge.style.display = hasExpiring ? 'block' : 'none';
  }
}

function useReward(id) {
  const reward = EARNED_REWARDS.find(function (entry) {
    return String(entry.id) === String(id);
  });
  if (!reward) return;

  if (reward.used) {
    showAppAlert('この特典はすでに使用済みのため、再度は使用できません。', {
      title: '特典のご利用について',
      confirmLabel: '閉じる'
    });
    return;
  }

  const expiry = new Date(reward.expiryDate);
  if (new Date() > expiry) {
    showAppAlert('この特典は受取期限を過ぎているため使用できません。', {
      title: '特典のご利用について',
      confirmLabel: '閉じる'
    });
    return;
  }

  showAppConfirm('本当に使用しますか？\nこの操作は取り消しできません。', {
    title: '特典を使用しますか？',
    confirmLabel: '使用する',
    cancelLabel: '戻る',
    confirmVariant: 'primary'
  }).then(function (confirmed) {
    if (!confirmed) return;

    reward.used = true;
    reward.usedAt = new Date().toISOString();
    try {
      localStorage.setItem('mayumi_earned_rewards', JSON.stringify(EARNED_REWARDS));
    } catch (e) { }
    renderEarnedRewards();
    syncRewardStatus(true);

    const now = new Date();
    const timeStr = now.toLocaleTimeString('ja-JP', { hour: '2-digit', minute: '2-digit' });
    document.getElementById('rewardUseTimeMsg').textContent = timeStr;
    openModal('rewardUseCompleteModal');
  });
}

// ===== 商品データ =====

const PROD_IMAGES = {
  tea50: 'img/tea50.jpg',
  tea30: 'img/tea30.jpg',
  bath10: 'img/bath10.jpg',
  bath2: 'img/bath2.jpg',
  soap: 'img/soap.jpg',
  pad: 'img/pad.jpg',
};

const PRODUCTS = [
  { category: 'よもぎ茶', name: 'よもぎ茶（50パック）', price: 2100, icon: '🍵', bg: 'c1', imgKey: 'tea50', description: '無農薬栽培のよもぎをたっぷり50パック詰めました。毎日の健康維持に。' },
  { category: 'よもぎ茶', name: 'よもぎ茶（30パック）', price: 1575, icon: '🍵', bg: 'c1', imgKey: 'tea30', description: '持ち運びにも便利な30パック入り。良質なよもぎの香りが楽しめます。' },
  { category: 'よもぎ入浴剤', name: 'よもぎ入浴剤（10パック）', price: 1540, icon: '🛁', bg: 'c4', imgKey: 'bath10', description: '体の芯から温まるよもぎ入浴剤。10回分のお得なセットです。' },
  { category: 'よもぎ入浴剤', name: 'よもぎ入浴剤（2パック）', price: 350, icon: '🛁', bg: 'c4', imgKey: 'bath2', description: 'ちょっとしたお試しやプレゼントに最適な2パック入り入浴剤。' },
  { category: '石鹸', name: '石鹸（あこがれのきよら）', price: 540, icon: '🧼', bg: 'c2', imgKey: 'soap', description: '天然由来成分にこだわった、お肌に優しい洗顔・全身用石鹸です。' },
  { category: '冷え取りパット', name: '冷え取りパット（3枚セット）', price: 2400, icon: '🌸🌸🌸', bg: 'c3', imgKey: 'pad', description: '洗い替えに便利な3枚セット。オーガニックコットン使用で快適です。' },
  { category: '冷え取りパット', name: '冷え取りパット（2枚）', price: 1760, icon: '🌸🌸', bg: 'c3', imgKey: 'pad', description: '冷え対策の定番。肌触りの良いパット2枚セットです。' },
  { category: '冷え取りパット', name: '冷え取りパット（1枚）', price: 880, icon: '🌸', bg: 'c3', imgKey: 'pad', description: 'まずは試してみたい方に。高品質な国産よもぎ成分を配合。' },
];

const NOTICE_FEED_START_DATE = '2026-04-01';

const FALLBACK_BLOG = [
  { date: '2025.06.15', category: 'お知らせ', type: 'お知らせ', icon: '🌷', title: '夏の産後ヨガ体験会開催のご案内', body: '今年の夏も産後ヨガ体験会を開催いたします。初めての方も大歓迎です。お気軽にご参加ください。' },
  { date: '2025.06.10', category: 'ブログ', type: 'ブログ', icon: '🍵', title: '授乳期にうれしい！おすすめハーブティー', body: '授乳中のママにぴったりのよもぎ茶をご紹介します。ノンカフェインで体を温める効果があります。' },
  { date: '2025.06.05', category: '休診情報', type: 'お知らせ', icon: '📅', title: '6月22日（日）は臨時休診となります', body: '誠に恐れ入りますが、6月22日（日）は臨時休診とさせていただきます。ご不便をおかけして申し訳ございません。' },
  { date: '2025.05.28', category: 'ブログ', type: 'ブログ', icon: '🤱', title: '産後の骨盤ケア、いつから始める？', body: '産後の骨盤は出産の影響でゆるんだ状態。適切なタイミングと方法でケアを始めることが大切です。' },
];

/* SUPPORT_FAQ_FALLBACK_START */
const SUPPORT_FAQ_FALLBACK = [
  { category: 'アプリ全般', question: 'このアプリでできることを知りたい', keywords: 'アプリ,使い方,できること,何ができる,機能,全体', answer: 'このアプリでは、ホーム、ショップ、カレンダー、NEWS、マイページ、お知らせ一覧、スタンプQR読み取り、商品注文、注文履歴確認、特典確認、通知設定、起動時パスコード、データ引き継ぎ・復元、引き継ぎコード発行、使い方サポートが利用できます。予約確定や個別相談は公式LINEをご利用ください。', priority: 160 },
  { category: 'アプリ全般', question: 'アプリの画面構成を教えてください', keywords: '画面,構成,タブ,ナビ,メニュー,下部,上部', answer: '画面下部にはホーム、ショップ、カレンダー、NEWS、マイページがあります。画面上部からは、最新情報の更新、お知らせ一覧、カート、マイページショートカットを利用できます。', priority: 158 },
  { category: '会員登録', question: '初回起動時はどちらを選べばいいですか？', keywords: '初回,最初,はじめて,以前登録した方,はじめて登録する方,どちら', answer: 'アプリ一覧の入口の画面で、以前に登録したことがある方は「ログイン」、今回が初めての方は「はじめての方」を選んでください。再インストール後、機種変更後、ブラウザ版からホーム画面追加した後も、以前登録したことがある方は「ログイン」からお入りください。', priority: 156 },
  { category: 'プロフィール', question: 'プロフィールの登録方法を知りたい', keywords: 'プロフィール,登録,会員,名前,電話,住所,生年月日,初回登録', answer: '初回起動時は、まず「以前登録した方」と「はじめて登録する方」の選択画面が出ます。はじめて登録する方は、そのままプロフィール登録へ進み、お名前・フリガナ・生年月日を入力してください（電話番号・住所は任意です）。保存すると会員IDが発行され、アプリを使い始められます。', priority: 154 },
  { category: 'プロフィール', question: 'フリガナがエラーになるときはどうすればいいですか？', keywords: 'フリガナ,ふりがな,カタカナ,ひらがな,漢字,エラー,入力できない', answer: 'ふりがなはひらがなで入力してください。ひらがな・漢字・アルファベット・記号が含まれているとエラーになります。例：「タナカ ハナコ」。姓と名の間の空白は入れても入れなくても大丈夫です。フリガナと生年月日は、機種変更や再インストールのときのデータ復元に使います。', priority: 152 },
  { category: 'プロフィール', question: 'プロフィールの変更方法を知りたい', keywords: 'プロフィール,変更,編集,名前,電話,住所,生年月日', answer: 'マイページを開き、「✏️ プロフィールを編集」を押してください。お名前、電話番号、生年月日、住所、アイコン画像、バナー画像を変更して保存できます。', priority: 152 },
  { category: 'プロフィール', question: '会員IDはどこで確認できますか？', keywords: '会員ID,会員番号,memberid,どこ,確認', answer: '会員IDはマイページ上部に表示されます。プロフィール登録または復元が完了すると発行されます。', priority: 150 },
  { category: 'ログイン', question: '起動時のパスコード設定について知りたい', keywords: 'パスコード,ログイン,起動時,4桁,6桁,設定', answer: '新しく登録する方も、すでに登録済みの方も、まずは4桁または6桁のパスコードを設定して使います。既存会員の方はアプリ起動時に設定画面が表示されます。', priority: 148 },
  { category: 'ログイン', question: 'ログイン時のパスコードを毎回入力したくないです', keywords: 'ログイン時のパスコード,毎回,入力したくない,オフ,省略', answer: 'アプリを開くたびにパスコードを入力していただく仕組みは廃止しました。パスコードはアプリ一覧の入口の画面で一度だけお使いいただき、そのあとはどのアプリも聞かれずにお開きいただけます。', priority: 146 },
  { category: 'ログイン', question: 'パスコードの変更方法を知りたい', keywords: 'パスコード,変更,変える,ログイン,再設定', answer: 'マイページを開き、「🔐 パスコードを変更」を押してください。現在のパスコードを確認したあと、新しい4桁または6桁のパスコードへ変更できます。', priority: 144 },
  { category: 'ログイン', question: 'パスコードを忘れたときの再設定方法を知りたい', keywords: 'パスコード,忘れた,再設定,ログインできない', answer: 'アプリ一覧の入口の画面で「お困りのとき」→「パスコードを忘れた方」からお進みください。お名前と、電話番号または生年月日のどちらかで確認のうえ、新しい4桁または6桁のパスコードを設定できます。', priority: 142 },
  { category: '引き継ぎ', question: 'データの引き継ぎ・復元方法を知りたい', keywords: '引き継ぎ,復元,機種変更,データ移行,ログイン,再インストール', answer: 'アプリ一覧の入口の画面で「お困りのとき」からお進みください。引き継ぎコードをお持ちの場合は「引き継ぎコードをお持ちの方」、お持ちでない場合は「パスコードを忘れた方」から、お名前と電話番号または生年月日で復元できます。', priority: 140 },
  { category: '引き継ぎ', question: '引き継ぎコードの発行方法を知りたい', keywords: '引き継ぎコード,発行,機種変更,再インストール,コード', answer: 'マイページの「↺ 引き継ぎコードの発行」から発行できます。機種変更や再インストールの前に発行しておくと、新しい端末の「データの引き継ぎ・復元」で使えます。', priority: 138 },
  { category: '引き継ぎ', question: '引き継ぎコードの有効期限を知りたい', keywords: '引き継ぎコード,有効期限,いつまで,何日,使えない', answer: '引き継ぎコードは1回限りで、発行から1週間有効です。期限切れ、または一度使用したコードは使えません。必要な場合はマイページから新しいコードを発行してください。', priority: 136 },
  { category: '会員登録', question: '会員登録が重複しないようにする方法を知りたい', keywords: '重複,二重,会員登録,同じ名前,会員ID,ブラウザ,ホーム画面', answer: '以前登録したことがある方は、「はじめての方」へ進まず、必ず入口の画面の「ログイン」からお入りください。ブラウザで先に登録したあとホーム画面に追加した方、再インストールした方、機種変更した方も同じです。新しく登録すると、同じお名前でも別の会員IDが作られることがあります。', priority: 134 },
  { category: 'ホーム画面', question: 'ホーム画面への追加方法を知りたい', keywords: 'ホーム画面,追加,インストール,iphone,android,safari,chrome', answer: 'iPhone は Safari でサイトを開き、共有ボタンから「ホーム画面に追加」を選びます。Android は Chrome のメニューから「ホーム画面に追加」または「アプリをインストール」を選びます。すでに登録済みの方は、追加後に新しく登録せず、入口の画面の「ログイン」からお入りください。', priority: 132 },
  { category: 'ホーム', question: 'ホーム画面の見方を知りたい', keywords: 'ホーム,トップ,home,見方', answer: 'ホーム画面では、スタンプQRの読み取り、現在のスタンプカード確認、おすすめ商品、最新のNEWS、メニュー一覧への移動、公式サイト・SNSへのリンクを確認できます。', priority: 130 },
  { category: '注文', question: '商品の注文方法を知りたい', keywords: '注文,買い方,ショップ,カート,購入', answer: '下部メニューの「ショップ」を開き、商品を選んで詳細を確認し、「カートに追加する」を押してください。画面上部の🛒からカートを開き、内容を確認して「ご注文を確定する」で注文できます。', priority: 128 },
  { category: '注文', question: 'カートの使い方を知りたい', keywords: 'カート,買い物かご,個数,削除,変更', answer: '商品を「カートに追加する」で入れたあと、画面上部の🛒を押すとカートを開けます。カートでは個数変更や削除ができます。商品が入っていない場合は空の画面が表示されます。', priority: 126 },
  { category: '注文', question: '支払い方法を知りたい', keywords: '支払い,決済,現金,支払方法', answer: '商品注文のお支払い方法は現在「現金払い」です。ご来院時に受付でお支払いください。', priority: 124 },
  { category: '注文', question: '商品の受け取り方法を知りたい', keywords: '受取,受け取り,配送,宅配,受領', answer: '商品は院内受け取りです。注文後、ご来院時にスタッフへお声がけください。配送には対応していません。', priority: 122 },
  { category: '注文', question: '注文履歴の見方を知りたい', keywords: '注文履歴,履歴,受取,受付中,キャンセル', answer: 'マイページの「📋 ご注文履歴」から確認できます。受付中の注文や受け取り前の注文が表示され、状況を確認できます。', priority: 120 },
  { category: '注文', question: '注文をキャンセルしたいです', keywords: '注文,キャンセル,取り消し,受付中', answer: 'マイページの「📋 ご注文履歴」を開き、受付中の注文に表示される「キャンセルする」を押してください。キャンセル済みの注文は履歴から表示されなくなります。', priority: 118 },
  { category: '注文', question: '受け取りましたボタンの使い方を知りたい', keywords: '受け取りました,受取完了,受取報告,注文履歴', answer: 'マイページの「📋 ご注文履歴」を開き、受け取り済みにしたい注文の「受け取りました」を押してください。更新後、その注文は履歴に残らなくなります。', priority: 116 },
  { category: 'メニュー', question: 'メニュー一覧の見方を知りたい', keywords: 'メニュー,施術,一覧,カテゴリ,見方', answer: 'ホーム画面の「メニュー一覧を見る🍴」を押すと一覧が開きます。必要に応じてカテゴリで絞り込みでき、各メニューをタップすると詳細や画像を確認できます。', priority: 114 },
  { category: '予約', question: '予約はアプリからできますか？', keywords: '予約,よやく,line,予約方法,相談', answer: '現在、アプリから予約確定はできません。予約や個別相談は公式LINEをご利用ください。ホーム画面またはマイページの「🔗 公式サイト・SNS」から公式LINEを開けます。', priority: 112 },
  { category: 'スタンプ', question: 'スタンプの集め方を知りたい', keywords: 'スタンプ,QR,QRコード,来院,カメラ', answer: 'ホーム画面の「📷 カメラを起動して読み取る」を押し、表示された案内でカメラを許可してから院内QRコードを読み取ってください。読み取りに成功するとスタンプが1つ追加されます。', priority: 110 },
  { category: 'スタンプ', question: 'スタンプは1日何回取得できますか？', keywords: 'スタンプ,1日,一日,何回,回数', answer: '来院スタンプは1日1回までです。同じ日に再度読み取ると、すでに取得済みの案内が表示されます。', priority: 108 },
  { category: 'トラブル', question: 'カメラが起動しないときはどうすればいいですか？', keywords: 'カメラ,起動しない,許可,権限,QR,読めない', answer: 'スタンプ取得時にカメラ許可の確認が出た場合は「許可」を選んでください。すでに拒否している場合は、表示される「設定を開く」から設定画面へ進み、iPhone や Android のカメラ許可をオンにしてから、もう一度「📷 カメラを起動して読み取る」を押してください。', priority: 106 },
  { category: 'スタンプ特典', question: 'スタンプが10個たまったらどうなりますか？', keywords: 'スタンプ,10個,達成,ガチャ,特典', answer: 'スタンプが10個たまると、ホーム画面から特典ルーレットを回せます。結果はマイページの「🎁 スタンプ・特典履歴」で確認できます。ルーレットのあとはホーム画面の「🌸 新しいスタンプカードを取得」から次のカードを始められます。', priority: 104 },
  { category: 'スタンプ特典', question: '特典はどこで確認できますか？', keywords: '特典,どこ,確認,プレゼント,ガチャ', answer: '特典はマイページの「🎁 スタンプ・特典履歴」で確認できます。未使用の特典と受取期限を確認でき、使用した特典は履歴から表示されません。', priority: 102 },
  { category: 'スタンプ特典', question: '特典の有効期限を知りたい', keywords: '特典,期限,有効期限,いつまで', answer: '特典の受取期限は、スタンプ10個を達成した日から1か月です。期限はマイページの「🎁 スタンプ・特典履歴」に表示されます。', priority: 100 },
  { category: '通知', question: '通知をオン・オフにしたい', keywords: '通知,オン,オフ,push,プッシュ,許可', answer: 'マイページの「🔔 通知設定」からオン・オフを切り替えられます。アプリ内でオンにしても届かない場合は、iPhone や Android 本体側の通知許可もご確認ください。', priority: 98 },
  { category: '通知', question: '通知が届かないときはどうすればいいですか？', keywords: '通知,届かない,push,プッシュ,こない', answer: 'まずマイページの「🔔 通知設定」がオンか確認してください。そのうえで、iPhone や Android 本体側の通知許可、通信状態、アプリの最新化をご確認ください。必要に応じて画面上部の🔄で最新情報を再取得してください。', priority: 96 },
  { category: '更新', question: '最新情報への更新方法を知りたい', keywords: '更新,最新,再読み込み,リロード,refresh,最新情報', answer: '画面上部の「🔄」ボタンを押すと、最新のNEWS、商品、カレンダー、メニュー、FAQ、注文履歴などを更新できます。通常の情報更新は再インストール不要です。', priority: 94 },
  { category: '更新', question: 'アップデートが必要と表示されたらどうすればいいですか？', keywords: 'アップデート,更新が必要,app store,最新版,バージョン', answer: '「アップデートが必要です」と表示された場合は、案内の「アップデートする」から最新版へ更新してください。画面上部の🔄は情報更新用で、必須アップデートの代わりにはなりません。', priority: 92 },
  { category: 'カレンダー', question: 'イベントカレンダーの見方を知りたい', keywords: 'カレンダー,イベント,予定,日程', answer: '下部メニューの「カレンダー」で予定を確認できます。左右の矢印で別の月に切り替えられ、日付を押すと詳細を確認できます。下部には今月のイベント一覧も表示されます。', priority: 90 },
  { category: 'カレンダー', question: 'カレンダーの記号の意味を知りたい', keywords: 'カレンダー,記号,意味,休,往診,訪問,産後ケア,イ', answer: 'カレンダーでは、休＝休診日、往診＝往診日、訪問＝訪問産後ケア、イ＝イベントを表しています。日付を押すと、その日の詳しい内容を確認できます。', priority: 88 },
  { category: 'NEWS', question: 'NEWSページの使い方を知りたい', keywords: 'NEWS,ニュース,お知らせ,記事,カテゴリ', answer: '下部メニューの「NEWS」を開くと記事一覧を確認できます。記事をタップすると詳細が開き、右上のカテゴリ選択で絞り込みもできます。', priority: 86 },
  { category: 'NEWS', question: 'お知らせ一覧の見方を知りたい', keywords: 'お知らせ一覧,通知一覧,拡声器,📢', answer: '画面上部の📢ボタンを押すと「お知らせ一覧」を開けます。ここでは NEWS、カレンダー、ショップ、ホームの更新情報を新しい順で確認できます。カテゴリの絞り込みもできます。', priority: 84 },
  { category: 'NEWS', question: 'NEWSのカテゴリ切り替え方法を知りたい', keywords: 'NEWS,カテゴリ,切り替え,絞り込み,全て', answer: 'NEWSページ右上のカテゴリ選択を押すと、カテゴリごとに絞り込みできます。「全て」を選ぶとすべての記事が表示されます。', priority: 82 },
  { category: 'NEWS', question: 'まゆみのつぶやきはどこで見られますか？', keywords: 'つぶやき,NEWS,カテゴリ,まゆみのつぶやき', answer: '「まゆみのつぶやき」は NEWS ページ右上のカテゴリ選択から「まゆみのつぶやき」を選ぶと表示されます。院長からの短いメッセージや大切なお知らせを確認できます。', priority: 80 },
  { category: 'リンク', question: '公式LINEやSNSの開き方を知りたい', keywords: 'LINE,ライン,instagram,facebook,ホームページ,公式サイト,SNS,問い合わせ', answer: 'ホーム画面またはマイページの「🔗 公式サイト・SNS」を開くと、公式ホームページ、Instagram、Facebook、公式LINEを選んで開けます。', priority: 76 },
  { category: '使い方サポート', question: '使い方チャットでは何を質問できますか？', keywords: 'チャット,サポート,ボット,相談,何が聞ける', answer: '使い方チャットでは、登録、復元、パスコード、注文、注文履歴、スタンプ、特典、通知、NEWS、お知らせ一覧、カレンダー、メニュー一覧、更新方法など、アプリの使い方について質問できます。診療相談や個別予約は公式LINEをご利用ください。', priority: 74 },
  { category: '引き継ぎ', question: '再インストールしたあとの入り方を知りたい', keywords: '再インストール,削除,アンインストール,復元,入り方', answer: 'アプリを入れ直したあとは、新しく登録し直さず、アプリ一覧の入口の画面からこれまでと同じお名前とパスコードでお入りください。パスコードが分からない場合は「お困りのとき」から設定し直せます。', priority: 72 },
  { category: 'トラブル', question: '画面表示がおかしい・アプリが重いときはどうすればいいですか？', keywords: '表示されない,おかしい,崩れ,不具合,バグ,重い,遅い,フリーズ', answer: 'まず画面上部の🔄ボタンで最新情報を再取得してください。それでも改善しない場合は、アプリを一度閉じて再起動し、通信状態もご確認ください。再インストールが必要な場合は、先に引き継ぎコードを発行するか、復元方法を確認してから行ってください。', priority: 70 },
];
/* SUPPORT_FAQ_FALLBACK_END */

const SUPPORT_APP_GUIDE = [
  { category: 'アプリ全般', question: 'このアプリでできることを知りたい', keywords: 'アプリ,使い方,できること,何ができる,機能,全体', answer: 'このアプリでは、スタンプQRの読み取り、商品注文、カレンダー確認、NEWS確認、プロフィール変更、通知設定、スタンプ・特典履歴の確認ができます。予約や個別相談は公式LINEをご利用ください。', priority: 120 },
  { category: 'アプリ全般', question: 'アプリの画面構成を教えてください', keywords: '画面,構成,タブ,ナビ,メニュー,下部', answer: '画面下部にはホーム、ショップ、カレンダー、NEWS、マイページがあります。画面上部からはお知らせ一覧、カート、マイページ、更新ボタンも利用できます。', priority: 115 },
  { category: 'ホーム', question: 'ホーム画面の見方を知りたい', keywords: 'ホーム,トップ,home,見方', answer: 'ホーム画面では、スタンプカード、QR読み取り、おすすめ商品、最新のお知らせ、メニュー一覧、公式サイト・SNSへのリンクを確認できます。', priority: 100 },
  { category: 'プロフィール', question: 'プロフィール画像は変えられますか？', keywords: 'プロフィール画像,アイコン,写真,画像,変更', answer: 'はい。マイページの「✏️ プロフィールを編集」からアイコン画像を変更できます。変更後はマイページやホームの表示に反映されます。', priority: 98 },
  { category: 'プロフィール', question: 'プロフィールの変更方法を知りたい', keywords: 'プロフィール,変更,編集,名前,電話,住所', answer: 'マイページの「✏️ プロフィールを編集」を開き、必要な項目を変更して保存してください。', priority: 97 },
  { category: '通知', question: '通知をオフにしたい', keywords: '通知,オフ,push,プッシュ,解除', answer: 'マイページの「通知設定」でボタンをタップすると通知をオフにできます。端末側の通知設定も必要に応じてご確認ください。', priority: 96 },
  { category: '更新', question: '最新情報への更新方法を知りたい', keywords: '更新,最新,再読み込み,リロード,refresh', answer: '画面上部の「🔄」ボタンを押すと、最新のお知らせ・商品・カレンダー・FAQ・スタンプ・特典履歴などを更新できます。', priority: 95 },
  { category: '更新', question: 'アップデートが必要と表示されたらどうすればいいですか？', keywords: 'アップデート,更新が必要,app store,最新版', answer: '起動時に「アップデートが必要です」と表示された場合は、案内に従って最新版へ更新してください。軽微な情報更新は「🔄」ボタンで反映できます。', priority: 94 },
  { category: '予約', question: '予約はアプリからできますか？', keywords: '予約,よやく,line,予約方法', answer: 'このアプリから予約確定はできません。予約や個別相談は公式LINEからご連絡ください。メニュー一覧では内容確認のみできます。', priority: 93 },
  { category: 'スタンプ特典', question: 'スタンプが10個たまったらどうなりますか？', keywords: 'スタンプ,10個,達成,ガチャ,特典', answer: 'スタンプが10個たまると、ホーム画面から特典ルーレットを回せます。ルーレットの結果はマイページの「🎁 スタンプ・特典履歴」で確認できます。', priority: 92 },
  { category: 'NEWS', question: 'まゆみのつぶやきってどこで見られますか？', keywords: 'つぶやき,NEWS,カテゴリ,告知,メッセージ', answer: '「まゆみのつぶやき」はNEWSページの右上のカテゴリ選択で「まゆみのつぶやき」を選ぶと表示されます。アプリ内で手軽に読める院長からの短いメッセージや、大切なお知らせが配信されます。', priority: 86 }
];

const SUPPORT_APP_KEYWORDS = [
  'アプリ', '使い方', 'プロフィール', 'アイコン', '通知', '注文', '履歴', 'スタンプ', '特典',
  'ガチャ', '予約', 'メニュー', 'カレンダー', 'news', '更新', 'アップデート', '公式line',
  'ブログ', 'つぶやき', 'まゆみのつぶやき', 'パスコード', 'ログイン',
  '引き継ぎ', '引き継ぎコード', '復元', '機種変更', '再インストール', 'ホーム画面',
  '会員id', '会員番号', 'お知らせ一覧', 'カート', '受け取り', '受取', 'カテゴリ'
];

function normalizeProductCategory(category) {
  return String(category || '')
    .trim()
    .replace(/[　\\s]+/g, '')
    .toLowerCase();
}

function normalizeProductSoldOutStatus(status) {
  return String(status || '').trim() === '売切' ? '売切' : '在庫あり';
}

function normalizeProductEntry(product, index) {
  const item = product && typeof product === 'object' ? product : {};
  const iconImages = normalizeManagedImageList(item.imageUrls || item.iconImages || item.icon);
  const descriptionImageUrls = normalizeManagedImageList(item.descriptionImageUrls || item.descriptionImage);
  const hasStockQty = item.stockQty !== undefined && item.stockQty !== null && String(item.stockQty).trim() !== '';
  const stockQty = hasStockQty ? Number(item.stockQty || 0) : null;
  const lowStockThreshold = Number(item.lowStockThreshold || 0);
  const soldOutStatus = normalizeProductSoldOutStatus(item.soldOutStatus || (item.isSoldOut === true ? '売切' : '在庫あり'));
  const isSoldOut = soldOutStatus === '売切';
  const isLowStock = !isSoldOut && (item.isLowStock === true || (hasStockQty && lowStockThreshold > 0 && stockQty <= lowStockThreshold));
  return {
    category: String(item.category || ''),
    name: String(item.name || ''),
    price: Number(item.price || 0),
    icon: iconImages[0] || String(item.icon || ''),
    imageUrls: iconImages,
    bg: String(item.bg || ['c1', 'c2', 'c3', 'c4'][index % 4] || 'c1'),
    imgKey: String(item.imgKey || ''),
    description: String(item.description || ''),
    descriptionImage: descriptionImageUrls[0] || String(item.descriptionImage || ''),
    descriptionImageUrls: descriptionImageUrls,
    updatedAt: String(item.updatedAt || ''),
    noticeListedAt: String(item.noticeListedAt || ''),
    noticeStatus: normalizeNoticeVisibilityStatus(item.noticeStatus),
    stockQty: stockQty,
    lowStockThreshold: lowStockThreshold,
    soldOutStatus: soldOutStatus,
    isSoldOut: isSoldOut,
    isLowStock: isLowStock
  };
}

function isProductSoldOut(product) {
  if (!product) return false;
  if (normalizeProductSoldOutStatus(product.soldOutStatus || (product.isSoldOut === true ? '売切' : '在庫あり')) === '売切') return true;
  return product.isSoldOut === true;
}

function isProductLowStock(product) {
  if (!product || isProductSoldOut(product)) return false;
  if (product.stockQty === null || product.stockQty === undefined || String(product.stockQty).trim() === '') {
    return product.isLowStock === true;
  }
  const stockQty = Number(product.stockQty || 0);
  const threshold = Number(product.lowStockThreshold || 0);
  return product.isLowStock === true || (threshold > 0 && stockQty > 0 && stockQty <= threshold);
}

function getProductAvailabilityLabel(product) {
  if (isProductSoldOut(product)) return 'SOLD OUT';
  if (isProductLowStock(product)) return '残りわずか';
  return '';
}

function getUnavailableCartEntries() {
  return (cart || []).filter(function (entry) {
    const product = PRODUCTS[entry.idx];
    return !product || isProductSoldOut(product);
  });
}

function getProductPricing(product, quantity) {
  const qty = Math.max(1, Number(quantity || 1));
  const regularUnitPrice = Number(product && product.price || 0);
  const regularTotal = regularUnitPrice * qty;

  if (isDashiProductName(product && product.name)) {
    const dashiPricing = calculateDashiPricing(qty);
    return {
      regularUnitPrice: regularUnitPrice,
      unitPrice: Number(dashiPricing.avgUnitPrice || regularUnitPrice || 0),
      originalTotal: regularTotal,
      total: Number(dashiPricing.totalRevenue || regularTotal || 0)
    };
  }

  return {
    regularUnitPrice: regularUnitPrice,
    unitPrice: regularUnitPrice,
    originalTotal: regularTotal,
    total: regularUnitPrice * qty
  };
}

function buildProductPriceMarkup(product, quantity, options) {
  const opts = options || {};
  const pricing = getProductPricing(product, quantity);
  const mode = opts.mode === 'total' ? 'total' : 'unit';
  const includeTax = opts.includeTax !== false;
  const effectiveAmount = mode === 'total' ? pricing.total : pricing.unitPrice;
  const taxLabel = includeTax ? '<small>（税込）</small>' : '';
  return `¥${effectiveAmount.toLocaleString()}${taxLabel}`;
}

async function loadProducts() {
  const data = await getFromGAS('getProducts');
  if (data && data.status === 'ok' && Array.isArray(data.products) && data.products.length) {
    PRODUCTS.splice(0, PRODUCTS.length);
    data.products.forEach(function (product, index) {
      PRODUCTS.push(normalizeProductEntry(product, index));
    });
  }

  const fixedGridIds = ['grid-recommended', 'grid-tea', 'grid-bath', 'grid-dashi', 'grid-soap-other', 'grid-pad'];
  fixedGridIds.forEach(function (id) {
    const node = document.getElementById(id);
    if (node) node.innerHTML = '';
  });
  document.querySelectorAll('.dynamic-cat').forEach(function (node) {
    node.remove();
  });

  const keywordMap = [
    { key: 'よもぎ茶', gridId: 'grid-tea' },
    { key: 'よもぎ入浴剤', gridId: 'grid-bath' },
    { key: '入浴剤', gridId: 'grid-bath' },
    { key: '天然だし調理粉', gridId: 'grid-dashi' },
    { key: '天然だし調味粉', gridId: 'grid-dashi' },
    { key: '天然だし', gridId: 'grid-dashi' },
    { key: 'だし', gridId: 'grid-dashi' },
    { key: '食品', gridId: 'grid-dashi' },
    { key: '石鹸', gridId: 'grid-soap-other' },
    { key: 'せっけん', gridId: 'grid-soap-other' },
    { key: 'ソープ', gridId: 'grid-soap-other' },
    { key: '冷え取りパット', gridId: 'grid-pad' },
    { key: '冷え取りパッド', gridId: 'grid-pad' },
    { key: '冷え取り', gridId: 'grid-pad' }
  ].map(function (item) {
    return {
      key: normalizeProductCategory(item.key),
      gridId: item.gridId
    };
  });

  const getOrCreateContainer = function (category) {
    const norm = normalizeProductCategory(category);
    const match = keywordMap.find(function (item) { return norm.indexOf(item.key) !== -1; });
    if (match) {
      return document.getElementById(match.gridId);
    }

    const dynamicId = 'grid-dynamic-' + encodeURIComponent(norm || String(category || 'other')).replace(/%/g, '');
    let container = document.getElementById(dynamicId);
    if (!container) {
      const shopSection = document.querySelector('#page-shop .main .section');
      if (!shopSection) return null;

      const label = document.createElement('div');
      label.className = 'cat-label dynamic-cat';
      label.style.marginTop = '24px';
      label.textContent = '📦 ' + (category || 'その他');

      container = document.createElement('div');
      container.id = dynamicId;
      container.className = 'shop-grid dynamic-cat';

      shopSection.appendChild(label);
      shopSection.appendChild(container);
    }
    return container;
  };

  const createProductCard = function (product, index) {
    const card = document.createElement('div');
    const availabilityLabel = getProductAvailabilityLabel(product);
    const isSoldOut = isProductSoldOut(product);
    card.className = 'shop-card' + (isSoldOut ? ' is-sold-out' : '');
    card.setAttribute('onclick', `openProductModal(${index})`);
    const imageSource = (product.icon && (product.icon.startsWith('http') || product.icon.startsWith('data:')))
      ? getContentDisplayImageUrl(product.icon)
      : (PROD_IMAGES[product.imgKey] || `https://placehold.jp/24/c18151/ffffff/150x150.png?text=${encodeURIComponent(product.name)}`);
    const iconBadge = product.icon && !/^https?:\/\//i.test(product.icon) && !/^data:/i.test(product.icon)
      ? `<span class="shop-icon-badge">${escapeHtml(product.icon)}</span>`
      : '';
    const unreadBadge = buildUnreadBadgeHtml('product', product);
    const favoriteBadge = isFavoriteKey(buildContentItemKey('product', product)) ? '<span class="item-favorite-badge">★</span>' : '';
    const soldOutBadge = isSoldOut ? '<span class="shop-soldout-badge">SOLD OUT</span>' : '';
    const stockNote = availabilityLabel
      ? `<div class="shop-stock-note${isSoldOut ? ' soldout' : ''}">${escapeHtml(availabilityLabel)}</div>`
      : '';
    card.innerHTML = `
      <div class="shop-img ${product.bg}">
        <img src="${imageSource}" alt="${product.name}">
        ${iconBadge}
        ${unreadBadge}
        ${favoriteBadge}
        ${soldOutBadge}
      </div>
      <div class="shop-info">
        <div class="shop-name">${product.name}</div>
        <div class="shop-price">${buildProductPriceMarkup(product, 1, { mode: 'unit', includeTax: true, showPeriod: true })}</div>
        ${stockNote}
      </div>
    `;
    return card;
  };

  const recommended = document.getElementById('grid-recommended');
  if (recommended) {
    PRODUCTS.slice(0, 4).forEach(function (product, index) {
      recommended.appendChild(createProductCard(product, index));
    });
  }

  PRODUCTS.forEach(function (product, index) {
    const container = getOrCreateContainer(product.category);
    if (container) {
      container.appendChild(createProductCard(product, index));
    }
  });

  // カテゴリの見出しを、届いた商品の順（＝管理画面の商品管理で院長が決めた並び）に並べ直す（2026-11-03）。
  // よもぎ茶・入浴剤などの見出しは index.html に順番が書き込まれているので、並べ直さないと変わらない。
  // 商品の入っていない見出し（だしなど）は、並べ直した後ろに今までどおり残す。
  const shopSectionForOrder = document.querySelector('#page-shop .main .section');
  if (shopSectionForOrder) {
    const orderedContainers = [];
    PRODUCTS.forEach(function (product) {
      const c = getOrCreateContainer(product.category);
      if (c && orderedContainers.indexOf(c) === -1) orderedContainers.push(c);
    });
    const firstLabel = shopSectionForOrder.querySelector('.cat-label');
    if (firstLabel && orderedContainers.length) {
      const anchor = document.createComment('shop-order');
      shopSectionForOrder.insertBefore(anchor, firstLabel);
      orderedContainers.forEach(function (c) {
        const label = c.previousElementSibling;
        if (label && label.classList.contains('cat-label')) shopSectionForOrder.insertBefore(label, anchor);
        shopSectionForOrder.insertBefore(c, anchor);
      });
      anchor.remove();
    }
  }

  // 商品が1つも入っていない見出しは出さない（院長の依頼 2026-11-03: 天然だし調味粉・冷え取りパットなど）。
  // 商品が入れば、また出る。
  document.querySelectorAll('#page-shop .shop-grid').forEach(function (grid) {
    const label = grid.previousElementSibling;
    const empty = grid.children.length === 0;
    grid.style.display = empty ? 'none' : '';
    if (label && label.classList.contains('cat-label')) label.style.display = empty ? 'none' : '';
  });

  updateCartUI();

  if (document.getElementById('page-notices').classList.contains('active')) {
    renderPushNotices();
  }
}

// ===== ブログ =====
async function loadBlog() {
  const data = await getFromGAS('getNews');
  if (data && data.status === 'ok' && data.news) {
    allBlogCategories = Array.isArray(data.categories) ? data.categories : [];
    blogItems = normalizeBlogItems(data.news, allBlogCategories);
  } else {
    allBlogCategories = [];
    blogItems = normalizeBlogItems(FALLBACK_BLOG.slice(), []);
  }

  updateBlogCategoryFilters();
  updateMenuCategoryFilter();
  renderBlogList('homeNewsList', 3);

  if (document.getElementById('page-blog').classList.contains('active')) {
    renderDividedBlogList();
  }
  if (document.getElementById('page-notices').classList.contains('active')) {
    renderPushNotices();
  }
  updateNavBadges();
}

async function loadPushNotices() {
  const data = await getFromGAS('getPushNotices');
  if (data && data.status === 'ok' && Array.isArray(data.notices)) {
    pushNotices = data.notices.map(function (notice) {
      return {
        date: notice && notice.date || 0,
        title: String(notice && notice.title || 'お知らせ'),
        body: String(notice && notice.body || '')
      };
    }).filter(function (notice) {
      return notice.title || notice.body;
    });
  } else {
    pushNotices = [];
  }

  if (document.getElementById('page-notices').classList.contains('active')) {
    renderPushNotices();
  }
  updateNavBadges();
}

async function loadCurrentMonthlyReward() {
  const fallbackMonthKey = getCurrentRewardGachaMonthKey();
  CURRENT_MONTHLY_REWARD = buildRewardGachaMonthEntry(fallbackMonthKey, null);
  STAMP_REWARD_CONFIG = [];
  REWARD_GACHA_PRIZE_POOL = cloneRewardGachaPrizePool(DEFAULT_REWARD_GACHA_PRIZE_POOL);
  try {
    const data = await getFromGAS('getRewardGachaConfig');
    const config = data && data.status === 'ok' && data.config ? data.config : null;
    const activeEntry = getActiveRewardGachaConfigEntry(config, fallbackMonthKey);
    STAMP_REWARD_CONFIG = Array.isArray(config && config.monthlyPrizes) ? config.monthlyPrizes.slice() : [];
    if (activeEntry) {
      CURRENT_MONTHLY_REWARD = buildRewardGachaMonthEntry(activeEntry.month, activeEntry.prizes);
      REWARD_GACHA_PRIZE_POOL = buildRewardGachaPrizePoolFromConfig(CURRENT_MONTHLY_REWARD);
    }
  } catch (err) {
    console.log('loadCurrentMonthlyReward error:', err);
  }
  // 景品が読めたら、スタンプカードの「今月の景品」を描き直す
  try { renderStampPrizePreview(Math.max(0, 10 - stampCount)); } catch (e) { }
  return CURRENT_MONTHLY_REWARD;
}

// 誕生月のスタンプ（院長 2026-12-14）。サーバーが朝に1個足し、ここで「おめでとう」を1回だけ出す。
// スタンプそのものは adminSetAt の合図でサーバーの数がそのまま入る（このあとの処理）。ここは見せるだけ
const BIRTHDAY_STAMP_SEEN_KEY = 'birthday_stamp_celebrated';
function celebrateBirthdayStamp(dateText) {
  const day = String(dateText || '').trim();
  if (!day) return;
  try {
    if (localStorage.getItem(BIRTHDAY_STAMP_SEEN_KEY) === day) return;
    localStorage.setItem(BIRTHDAY_STAMP_SEEN_KEY, day);
  } catch (e) { return; }
  setTimeout(function () {
    try { triggerConfetti(); } catch (e) { }
    showAppAlert('いつもまゆみ助産院をご利用いただき、ありがとうございます。\nお誕生月のお祝いに、来院スタンプを1個プレゼントしました🌸\n\nすてきな1年になりますように。', {
      title: '🎂 お誕生月おめでとうございます',
      confirmLabel: 'ありがとう'
    });
  }, 1800);
}

async function loadStampRewards() {
  await loadCurrentMonthlyReward();
  const localStatus = getLocalRewardStatus();
  if (_profile && _profile.memberId) {
    const remote = await getFromGAS('getUserRewardStatus', { memberId: _profile.memberId });
    if (remote && remote.status === 'ok') {
      applyAwarenessSurveyAnswered(remote.surveyAnswered === true);
      celebrateBirthdayStamp(remote.birthdayStampDate);
    }
    // 通常はスタンプ数を max(サーバー, 端末) で統合し、圏外で押した分が消えないようにしている。
    // ただし管理者が訂正した直後だけは、その max のせいで減算が端末の古い値に戻されてしまう。
    // 未反映の管理者設定があるときに限り、サーバーの値をそのまま採用する。
    if (remote && remote.status === 'ok' && remote.rewardStatus && hasUnappliedAdminRewardEdit(remote.adminSetAt)) {
      const adminStatus = getComparableRewardStatus(remote.rewardStatus);
      applyRewardStatusLocally(adminStatus);
      lastSyncedRewardStatus = adminStatus;
      markAdminRewardEditApplied(remote.adminSetAt);
      renderEarnedRewards();
      return;
    }
    if (remote && remote.status === 'ok' && remote.rewardStatus) {
      const remoteStatus = getComparableRewardStatus(remote.rewardStatus);
      if (hasMeaningfulRewardStatus(remoteStatus)) {
        const mergedStatus = mergeRewardStatuses(remoteStatus, localStatus);
        applyRewardStatusLocally(mergedStatus);
        lastSyncedRewardStatus = mergedStatus;
        if (!rewardStatusEquals(mergedStatus, remoteStatus)) {
          await syncRewardStatus(true);
        }
      } else if (hasMeaningfulRewardStatus(localStatus)) {
        await syncRewardStatus(true);
      }
    } else if (hasMeaningfulRewardStatus(localStatus)) {
      await syncRewardStatus(true);
    }
  } else {
    applyRewardStatusLocally(localStatus);
  }
  renderEarnedRewards();
}

async function loadSurveys() {
  return [];
}

function renderSurveys() {
  return;
}

function renderCalendarEventLists() {
  const dailyList = document.getElementById('calendar-events-list');
  const monthlyList = document.getElementById('calendar-monthly-events-list');
  if (!dailyList || !monthlyList) return;

  const selectedKey = formatCalendarDateKey(selectedDate);
  const selectedEvents = getCalendarEventsByDate(selectedKey);
  const monthYearStr = currentMonthDate.getFullYear() + '-' + String(currentMonthDate.getMonth() + 1).padStart(2, '0');
  // 今月の一覧は「イベント」として登録されたものだけを載せる。
  // 休診・往診・訪問産後ケアはカレンダーの日付には出るが、この一覧には並べない。
  const monthlyEvents = calendarData.filter(function (event) {
    return String(event.date || '').slice(0, 7) === monthYearStr &&
      String(event.category || '').trim() === CALENDAR_EVENT_CATEGORY;
  }).sort(compareCalendarEventsByDateAsc);

  const displayDate = formatCalendarDisplayDate(selectedKey);
  const dailyHeader = `<h3 style="margin:0; font-size:15px; color:#9d5b5b; padding-bottom:8px; border-bottom:1px dashed #f7d2d2; margin-bottom:12px;">${escapeHtml(displayDate)}の予定</h3>`;

  dailyList.innerHTML = dailyHeader + (selectedEvents.length
    ? selectedEvents.map(function (event) {
      return buildCalendarEventListItem(event, false);
    }).join('')
    : '<div class="no-evts">この日の予定はありません</div>');

  monthlyList.innerHTML = monthlyEvents.length
    ? monthlyEvents.map(function (event) {
      return buildCalendarEventListItem(event, true);
    }).join('')
    : '<div class="no-evts">今月の予定はありません</div>';
}

function renderCalendar() {
  const monthYear = document.getElementById('calendar-month-year');
  const grid = document.getElementById('calendar-grid-info');
  if (!monthYear || !grid) return;

  monthYear.textContent = `${currentMonthDate.getFullYear()}年${currentMonthDate.getMonth() + 1}月`;
  const firstDay = new Date(currentMonthDate.getFullYear(), currentMonthDate.getMonth(), 1);
  const startWeekday = firstDay.getDay();
  const daysInMonth = new Date(currentMonthDate.getFullYear(), currentMonthDate.getMonth() + 1, 0).getDate();
  const weekdayLabels = ['日', '月', '火', '水', '木', '金', '土'];
  const todayKey = formatCalendarDateKey(new Date());

  let html = weekdayLabels.map(function (label, idx) {
    let cls = 'cal-day-name';
    if (idx === 0) cls += ' sun';
    if (idx === 6) cls += ' sat';
    return `<div class="${cls}">${label}</div>`;
  }).join('');

  for (let i = 0; i < startWeekday; i++) {
    html += '<div class="cal-day empty"></div>';
  }

  for (let day = 1; day <= daysInMonth; day++) {
    const d = new Date(currentMonthDate.getFullYear(), currentMonthDate.getMonth(), day);
    const dateKey = formatCalendarDateKey(d);
    const dayEvents = getCalendarEventsByDate(dateKey);
    const isSelected = selectedDate.getFullYear() === d.getFullYear() &&
      selectedDate.getMonth() === d.getMonth() &&
      selectedDate.getDate() === d.getDate();
    const isToday = dateKey === todayKey;
    const weekday = d.getDay();

    const classes = ['cal-day'];
    if (weekday === 0) classes.push('sun');
    if (weekday === 6) classes.push('sat');
    if (isToday) classes.push('today');
    if (isSelected) classes.push('selected');

    html += `<button type="button" class="${classes.join(' ')}" onclick="selectCalendarDate(${d.getFullYear()}, ${d.getMonth()}, ${day})"><span class="cal-day-number">${day}</span>${buildCalendarDayMarkers(dayEvents)}</button>`;
  }

  grid.innerHTML = html;
  renderCalendarEventLists();
}

function selectCalendarDate(year, month, day) {
  selectedDate = new Date(year, month, day);
  currentMonthDate = new Date(year, month, 1);
  renderCalendar();
}

function prevMonth() {
  currentMonthDate = new Date(currentMonthDate.getFullYear(), currentMonthDate.getMonth() - 1, 1);
  selectedDate = new Date(currentMonthDate.getFullYear(), currentMonthDate.getMonth(), 1);
  renderCalendar();
}

function nextMonth() {
  currentMonthDate = new Date(currentMonthDate.getFullYear(), currentMonthDate.getMonth() + 1, 1);
  selectedDate = new Date(currentMonthDate.getFullYear(), currentMonthDate.getMonth(), 1);
  renderCalendar();
}

function ensureAbsoluteUrl(url) {
  if (!url) return '';
  const trimmed = String(url).trim();
  if (!trimmed) return '';
  if (trimmed.startsWith('http://') || trimmed.startsWith('https://')) return trimmed;
  return 'https://' + trimmed;
}

function openCalendarEventDetail(idx) {
  const event = calendarData[idx];
  if (!event) return;
  markContentItemSeen('calendar', event);
  const detail = document.getElementById('calendarEventDetailContent');
  if (!detail) return;
  const safeTitle = escapeHtml(event.title || '');
  const safeDate = escapeHtml(formatCalendarDisplayDate(event.date || ''));
  const safeDesc = renderManagedTextHtml(event.desc || '', {
    inlineImageClass: 'blog-inline-image blog-inline-image--detail',
    inlineImageAlt: (event.title || 'イベント画像')
  }) || '詳細はありません。';
  const safeColor = getCalendarSafeColor(event.color);
  const detailImageHtml = buildDetailImageGalleryHtml(event.imageUrls || event.image, event.title || 'Calendar Image');
  const absoluteUrl = ensureAbsoluteUrl(event.linkUrl);
  const linkText = event.linkButtonText || '詳しく見る';
  const linkButtonHtml = absoluteUrl
    ? `<button class="btn primary favorite-action-btn" type="button" data-url="${escapeHtml(absoluteUrl)}" onclick="window.open(this.dataset.url, '_blank', 'noopener')">${escapeHtml(linkText)} 🔗</button>`
    : '';
  detail.innerHTML = `
    ${detailImageHtml}
    <div class="blog-detail-title" style="margin-bottom:12px;">${safeTitle}</div>
    <div class="blog-detail-body managed-rich-text" style="font-size:14px; line-height:1.8; color:var(--text-main);">
      <div style="display:flex;align-items:center;gap:8px;margin-bottom:10px;color:var(--text-light);">
        <span style="display:inline-block;width:10px;height:10px;border-radius:999px;background:${safeColor};flex-shrink:0;"></span>
        <span>${safeDate}</span>
      </div>
      <div>${safeDesc}</div>
    </div>
    <div style="display:flex;gap:10px;flex-wrap:wrap;margin-top:16px;">
      ${linkButtonHtml}
      ${buildFavoriteActionMarkup('calendar', event)}
      <button class="btn secondary favorite-action-btn" type="button" onclick="downloadCalendarEventIcs(${idx})">端末カレンダーに追加</button>
      <button class="btn secondary favorite-action-btn" type="button" onclick="openGoogleCalendarEvent(${idx})">Googleカレンダーに追加</button>
    </div>
  `;
  renderCalendarEventLists();
  updateNavBadges();
  openModal('calendarEventDetailModal');
}

function escapeIcsText(value) {
  return String(value || '')
    .replace(/\\/g, '\\\\')
    .replace(/\n/g, '\\n')
    .replace(/,/g, '\\,')
    .replace(/;/g, '\\;');
}

function normalizeCalendarEventDateParts(dateValue) {
  if (!dateValue) return null;
  if (dateValue instanceof Date && !Number.isNaN(dateValue.getTime())) {
    return {
      year: dateValue.getFullYear(),
      month: dateValue.getMonth() + 1,
      day: dateValue.getDate()
    };
  }
  const raw = String(dateValue).trim();
  if (!raw) return null;
  const datePart = raw.split(/[ T]/)[0];
  const directMatch = datePart.match(/^(\d{4})[\/.-](\d{1,2})[\/.-](\d{1,2})$/);
  if (directMatch) {
    return {
      year: Number(directMatch[1]),
      month: Number(directMatch[2]),
      day: Number(directMatch[3])
    };
  }
  const parsed = new Date(raw);
  if (Number.isNaN(parsed.getTime())) return null;
  return {
    year: parsed.getFullYear(),
    month: parsed.getMonth() + 1,
    day: parsed.getDate()
  };
}

function getCalendarEventDateRange(event) {
  const parts = normalizeCalendarEventDateParts(event && event.date);
  if (!parts) return null;
  const startDate = String(parts.year).padStart(4, '0')
    + String(parts.month).padStart(2, '0')
    + String(parts.day).padStart(2, '0');
  const endDateObj = new Date(parts.year, parts.month - 1, parts.day + 1);
  const endDate = endDateObj.getFullYear()
    + String(endDateObj.getMonth() + 1).padStart(2, '0')
    + String(endDateObj.getDate()).padStart(2, '0');
  return { startDate, endDate };
}

function openGoogleCalendarEvent(idx) {
  const event = calendarData[idx];
  if (!event) return;
  const range = getCalendarEventDateRange(event);
  if (!range) {
    showToast('このイベントはGoogleカレンダーへ追加できません');
    return;
  }
  const url = 'https://calendar.google.com/calendar/render?action=TEMPLATE'
    + '&text=' + encodeURIComponent(event.title || 'まゆみ助産院イベント')
    + '&dates=' + encodeURIComponent(range.startDate + '/' + range.endDate)
    + '&details=' + encodeURIComponent(event.desc || '');
  const opened = window.open(url, '_blank', 'noopener');
  if (!opened) {
    window.location.href = url;
  }
}

// 「どこでまゆみ助産院を知ったか」を尋ねるアンケート（Googleフォーム）。
// 会員IDを差し込んでおくと、回答一覧から誰にスタンプをお付けすればよいか分かる。
const AWARENESS_SURVEY_URL = 'https://docs.google.com/forms/d/e/1FAIpQLSc4-waljb2FnucFuNjsyuijhJ7UFgX6WWT2dMpLW-F6yZvanA/viewform';
const AWARENESS_SURVEY_MEMBER_ID_ENTRY = 'entry.819858940';

// 「知ったきっかけ」アンケートのご案内を出すかどうか。
// いまは出さない方針のため false。出すときは true に戻すだけでよい。
// HTML 側も最初から非表示にしてあるので、読み込み時に一瞬出ることもない。
const 知ったきっかけアンケートを出す = false;

// 回答済みかどうかはサーバーが持っているため、機種変更しても判定が引き継がれる。
function applyAwarenessSurveyAnswered(answered) {
  const card = document.getElementById('awarenessSurveyCard');
  if (!card) return;
  card.style.display = (!知ったきっかけアンケートを出す || answered) ? 'none' : '';
}

function openAwarenessSurvey() {
  let url = AWARENESS_SURVEY_URL;
  const memberId = String((_profile && _profile.memberId) || '').trim();
  if (memberId) {
    url += '?usp=pp_url&' + AWARENESS_SURVEY_MEMBER_ID_ENTRY + '=' + encodeURIComponent(memberId);
  }
  const opened = window.open(url, '_blank', 'noopener');
  if (!opened) {
    // ポップアップがブロックされたときは同じタブで開く
    window.location.href = url;
  }
}

function downloadCalendarEventIcs(idx) {
  const event = calendarData[idx];
  if (!event) return;
  const range = getCalendarEventDateRange(event);
  if (!range) {
    showToast('このイベントは端末カレンダーへ追加できません');
    return;
  }
  const icsBody = [
    'BEGIN:VCALENDAR',
    'VERSION:2.0',
    'PRODID:-//Mayumi App//JP',
    'BEGIN:VEVENT',
    'UID:' + escapeIcsText(buildContentItemKey('calendar', event)),
    'DTSTAMP:' + new Date().toISOString().replace(/[-:]/g, '').replace(/\.\d+Z$/, 'Z'),
    'DTSTART;VALUE=DATE:' + range.startDate,
    'DTEND;VALUE=DATE:' + range.endDate,
    'SUMMARY:' + escapeIcsText(event.title || 'まゆみ助産院イベント'),
    'DESCRIPTION:' + escapeIcsText(event.desc || ''),
    'END:VEVENT',
    'END:VCALENDAR'
  ].join('\r\n');
  const blob = new Blob([icsBody], { type: 'text/calendar;charset=utf-8' });
  const url = URL.createObjectURL(blob);
  const link = document.createElement('a');
  link.href = url;
  link.download = (event.title || 'mayumi-event') + '.ics';
  document.body.appendChild(link);
  link.click();
  document.body.removeChild(link);
  setTimeout(function () {
    URL.revokeObjectURL(url);
  }, 1500);
  showToast('端末カレンダー追加用のファイルを開きました');
}

async function loadCalendar() {
  const data = await getFromGAS('getCalendar');
  if (data && data.status === 'ok' && Array.isArray(data.events)) {
    calendarData = data.events.map(normalizeCalendarEventEntry);
  } else {
    calendarData = [];
  }
  renderCalendar();
  // メニュー一覧はカレンダーの開催予定を参照する。両者は並行して読み込まれるため、
  // メニューが先に描かれていた場合に備えてここで描き直す。
  if (USER_MENUS && USER_MENUS.length && document.getElementById('menuListContainer')) {
    renderMenus();
  }
  if (document.getElementById('page-notices').classList.contains('active')) {
    renderPushNotices();
  }
}

function formatCalendarDateKey(date) {
  if (!(date instanceof Date) || Number.isNaN(date.getTime())) return '';
  return date.getFullYear() + '-' +
    String(date.getMonth() + 1).padStart(2, '0') + '-' +
    String(date.getDate()).padStart(2, '0');
}

function formatCalendarDisplayDate(dateValue) {
  return formatCustomerDateYmd(dateValue);
}

function formatCalendarCompactDate(dateValue) {
  return formatCustomerDateYmd(dateValue);
}

function getCalendarEventsByDate(dateKey) {
  return calendarData.filter(function (event) {
    const eventDate = String(event.date || '').split(/[ T]/)[0];
    return eventDate === dateKey;
  }).sort(compareCalendarEventsByDateAsc);
}

function compareCalendarEventsByDateAsc(a, b) {
  const aRange = getCalendarEventDateRange(a);
  const bRange = getCalendarEventDateRange(b);
  const aStart = String(aRange && aRange.startDate || '');
  const bStart = String(bRange && bRange.startDate || '');
  if (aStart !== bStart) return aStart.localeCompare(bStart);

  const aTitle = String(a && a.title || '');
  const bTitle = String(b && b.title || '');
  if (aTitle !== bTitle) return aTitle.localeCompare(bTitle, 'ja');

  const aDesc = String(a && a.desc || '');
  const bDesc = String(b && b.desc || '');
  return aDesc.localeCompare(bDesc, 'ja');
}

// カレンダーの区分（休診・往診・訪問産後ケア・イベント）の見分け方。
//
// **区分が入っていれば、それに従う。文面から当てない。**
// 「秋の味噌作り教室」は区分が「イベント」なのに、説明文の
// 「4月から**お休み**していた大好評の…」の「お休み」を拾って
// 休診として出ていた（2026-09-07 院長のご指摘）。
// 教室の日がお客様に休診と見えるので、間違いの害が大きい。
//
// 区分が空のときだけ、昔どおり題と説明から当てる。
// 本番123件のうち52件は区分が空（古い登録）。ここを変えると
// その52件の見え方が変わってしまうので、falls back させる。
//
//   本番の区分   休診30 / イベント29 / 往診10 / 訪問産後ケア2 / 空52
//   変わるもの   2件だけ（実測。2026-09-07）
function getCalendarEventCategory(event) {
  return String(event && event.category || '').trim();
}

function isCalendarHolidayEvent(event) {
  const category = getCalendarEventCategory(event);
  if (category) return /休診|休み|休業/.test(category);
  const title = String(event && event.title || '');
  const desc = String(event && event.desc || '');
  return /休診|休み|休業/.test(title + ' ' + desc);
}

function isCalendarVisitEvent(event) {
  const category = getCalendarEventCategory(event);
  if (category) return category.indexOf('往診') !== -1;
  const title = String(event && event.title || '');
  return title.indexOf('往診') !== -1;
}

function isCalendarPostpartumCareEvent(event) {
  const category = getCalendarEventCategory(event);
  if (category) return category.indexOf('訪問産後ケア') !== -1;
  const title = String(event && event.title || '');
  return title.indexOf('訪問産後ケア') !== -1;
}

// 研修（院長の依頼 2026-10-09）: 休診・往診のように四角い「研修」で出す。カテゴリかイベント名に「研修」
function isCalendarTrainingEvent(event) {
  const category = getCalendarEventCategory(event);
  if (category) return category.indexOf('研修') !== -1;
  const title = String(event && event.title || '');
  return title.indexOf('研修') !== -1;
}

function getCalendarSafeColor(colorValue, fallbackColor) {
  const color = String(colorValue || '').trim();
  if (/^#[0-9a-fA-F]{3,8}$/.test(color)) return color;
  if (/^[a-zA-Z]+$/.test(color)) return color;
  return fallbackColor || '#e57373';
}

function buildCalendarDayMarkers(dayEvents) {
  if (!dayEvents || !dayEvents.length) return '';
  const holidayEvents = dayEvents.filter(isCalendarHolidayEvent);
  const visitEvents = dayEvents.filter(isCalendarVisitEvent);
  const postpartumEvents = dayEvents.filter(isCalendarPostpartumCareEvent);
  const trainingEvents = dayEvents.filter(function (event) {
    return isCalendarTrainingEvent(event) && !isCalendarHolidayEvent(event) && !isCalendarVisitEvent(event) && !isCalendarPostpartumCareEvent(event);
  });
  const normalEvents = dayEvents.filter(function (event) {
    return !isCalendarHolidayEvent(event) && !isCalendarVisitEvent(event) && !isCalendarPostpartumCareEvent(event) && !isCalendarTrainingEvent(event);
  });

  let html = '';
  if (holidayEvents.length) {
    html += '<div class="cal-holiday-tag">休診</div>';
  }
  if (visitEvents.length) {
    visitEvents.forEach(function (ev) {
      const color = getCalendarSafeColor(ev.color);
      html += `<div class="cal-visit-tag" style="background:${color}">往診</div>`;
    });
  }
  if (postpartumEvents.length) {
    postpartumEvents.forEach(function (ev) {
      const color = getCalendarSafeColor(ev.color, '#f48fb1');
      html += `<div class="cal-postpartum-tag" style="background:${color}">訪問</div>`;
    });
  }
  if (trainingEvents.length) {
    const color = getCalendarSafeColor(trainingEvents[0].color, '#71e57e');
    html += `<div class="cal-training-tag" style="background:${color}">研修</div>`;
  }

  if (normalEvents.length) {
    html += '<div class="cal-evt-container">';
    // 丸い印は**カテゴリの最初の1文字**（院長の依頼 2026-10-04。「イベント」→「イ」「ヨガ」→「ヨ」）。カテゴリが空なら「イ」
    normalEvents.slice(0, 3).forEach(function (event) {
      const category = String(event.category || '').trim();
      const mark = category ? Array.from(category)[0] : 'イ';
      const bg = getCalendarSafeColor(event.color);
      // 淡い色（黄色・淡いピンクなど）では白い字が読みにくいので、字を濃い灰色に
      const hex = String(bg).match(/^#([0-9a-f]{6})$/i);
      let textColor = '';
      if (hex) {
        const n = parseInt(hex[1], 16);
        if ((0.299 * (n >> 16 & 255) + 0.587 * (n >> 8 & 255) + 0.114 * (n & 255)) / 255 > 0.72) textColor = 'color:#333;';
      }
      html += `<span class="cal-evt-tag" style="background:${bg};${textColor}" title="${escapeHtml(category || 'イベント')}">${escapeHtml(mark)}</span>`;
    });
    if (normalEvents.length > 3) {
      html += '<span class="cal-evt-tag" style="background:#ccb3b3;">+</span>';
    }
    html += '</div>';
  }
  return html;
}

function buildCalendarEventListItem(event, showDate) {
  const eventIndex = calendarData.indexOf(event);
  const safeTitle = escapeHtml(event.title || '');
  const safeDesc = renderManagedTextHtml(event.desc || '', {
    stripInlineImages: true,
    preserveLineBreaks: false
  }) || '詳細はありません。';
  const safeDate = escapeHtml(formatCalendarCompactDate(event.date || ''));
  const safeImage = getContentDisplayImageUrl(event.image || '');
  const safeColor = getCalendarSafeColor(event.color);
  const dateHtml = showDate ? `<div class="cal-evt-date">${safeDate}</div>` : '';
  const imageHtml = safeImage
    ? `<div class="cal-evt-img-box"><img src="${safeImage}" alt="${safeTitle}" loading="lazy"></div>`
    : '<div class="cal-evt-img-box"><div class="cal-evt-img-placeholder">📅</div></div>';
  return `<div class="cal-evt-item" onclick="openCalendarEventDetail(${eventIndex})">${dateHtml}${imageHtml}<div class="cal-evt-color" style="background:${safeColor};"></div><div class="cal-evt-details"><div class="cal-evt-title">${safeTitle} ${buildUnreadBadgeHtml('calendar', event)}</div><div class="cal-evt-desc">${safeDesc}</div></div></div>`;
}

// ===== お知らせ一覧用 統合ハッシュ =====
// お知らせ一覧に表示する管理対象をまとめてハッシュ化。
// これが変わる → 拡声器バッジを表示
function computeNoticeListHash() {
  try {
    const visibleNoticePart = buildNoticeFeedItems().map(function (item) {
      return [
        item.kind || '',
        item.timestamp || '',
        item.dateLabel || '',
        item.category || '',
        item.title || '',
        item.body || '',
        item.image || ''
      ].join('_');
    }).join('|');
    return visibleNoticePart;
  } catch (e) {
    console.error('[同期] ハッシュ計算エラー:', e);
    return '';
  }
}

function computeProductListHash() {
  return (PRODUCTS || []).map(function (item) {
    return [
      item.updatedAt || '',
      item.category || '',
      item.name || '',
      item.price || '',
      item.description || '',
      item.icon || '',
      item.descriptionImage || ''
    ].join('_');
  }).join('|');
}


async function tryTask(taskName, taskFn) {
  try {
    console.log(`[同期] ${taskName} の取得中...`);
    return await taskFn();
  } catch (e) {
    console.error(`[同期エラー] ${taskName} の取得に失敗しました:`, e);
    return null;
  }
}

async function fetchLatestManagedContent(options) {
  const opts = options || {};
  const currentPage = document.querySelector('.page.active')?.id || '';

  const tasks = [
    tryTask('ニュース', () => loadBlog()),
    tryTask('商品', () => loadProducts()),
    tryTask('カレンダー', () => loadCalendar()),
    tryTask('通知', () => loadPushNotices()),
    tryTask('アンケート', () => loadSurveys()),
    tryTask('特典', () => loadStampRewards())
  ];

  if (opts.refreshSupportFaq) tasks.push(tryTask('FAQ', () => loadSupportFaq(true)));
  tasks.push(tryTask('メニュー', () => loadMenus({ silent: currentPage !== 'page-menu-list' })));
  if (opts.refreshOrderHistory || currentPage === 'page-mypage') tasks.push(tryTask('履歴', () => renderOrderHistory()));

  await Promise.all(tasks);

  try {
    updateNavBadges();
  } catch (e) {
    console.error('[同期] バッジ表示更新エラー:', e);
  }
}

async function refreshNoticeFeed() {
  await Promise.all([
    tryTask('ニュース', () => loadBlog()),
    tryTask('商品', () => loadProducts()),
    tryTask('カレンダー', () => loadCalendar()),
    tryTask('メニュー', () => loadMenus({ silent: true, allowMissingContainer: true }))
  ]);

  try {
    updateNavBadges();
  } catch (e) {
    console.error('[お知らせ同期] バッジ表示更新エラー:', e);
  }
}

let appRefreshing = false;
async function refreshAppData() {
  // 更新ボタン・下のメニューの押し直し・引っぱって更新の、どこから呼ばれても1回ずつ（重ねて走らせない）
  if (appRefreshing) return;
  appRefreshing = true;
  const btn = document.getElementById('refresh-btn');
  const overlay = document.getElementById('refresh-overlay');
  if (btn) btn.classList.add('spinning');
  if (overlay) overlay.classList.add('active');

  try {
    console.log('[更新] アプリ情報の同期を開始します...');
    let shouldReloadForCodeUpdate = false;

    const versionGate = await ensureSupportedAppVersion();
    if (versionGate.blocked) {
      alert('アプリ本体の更新が必要です');
      return;
    }
    if (versionGate.needsWebUpdate) shouldReloadForCodeUpdate = true;

    if (await syncLatestAppShell()) {
      shouldReloadForCodeUpdate = true;
    }

    if (shouldReloadForCodeUpdate) {
      showToast('最新バージョンへ更新しています...');
      await applyPendingAppUpdate();
      return;
    }

    await fetchLatestManagedContent({
      refreshSupportFaq: true,
      refreshMenus: true,
      refreshOrderHistory: true
    });

    hideAppUpdateBanner(false);
    showToast('最新情報を反映しました ✨');
  } catch (e) {
    console.error('[更新] 同期中に致命的なエラーが発生しました:', e);
    showToast('同期中に問題が発生しました。しばらく経ってから再度お試しください。');
  } finally {
    appRefreshing = false;
    if (btn) btn.classList.remove('spinning');
    if (overlay) overlay.classList.remove('active');
  }
}

// ===== 下のメニューの押し直し・引っぱって更新（院長の依頼 2026-10-09。Instagram と同じ動き）=====
// - 今開いている画面のメニューをもう一度押す: 途中までスクロールしていれば上に戻る。いちばん上なら更新（refreshAppData）
// - 画面のいちばん上で下に引っぱって離す: 更新（小窓が開いているとき・中で動かせる欄の中では動かさない）
(function setupTapAndPullRefresh() {
  // 押し直し: メニューの onclick（switchPage）より先に、開いている画面のボタンだけ横取りする
  document.addEventListener('click', function (e) {
    const btn = e.target.closest && e.target.closest('.nav-btn');
    if (!btn || !btn.classList.contains('active')) return;
    e.stopPropagation();
    e.preventDefault();
    if ((window.scrollY || document.documentElement.scrollTop || 0) > 8) {
      window.scrollTo({ top: 0, behavior: 'smooth' });
      // なめらかなスクロールが途中で止まることがあるので、0.6秒たっても上に着いていなければ、ぱっと上へ
      setTimeout(function () { if ((window.scrollY || 0) > 8) window.scrollTo(0, 0); }, 600);
    } else {
      refreshAppData();
    }
  }, true);

  const ptr = document.createElement('div');
  ptr.id = 'ptr-indicator';
  ptr.className = 'ptr-indicator';
  ptr.innerHTML = '<span class="ptr-icon">↓</span><span class="ptr-text">引っぱって更新</span>';
  document.body.appendChild(ptr);
  const しきい = 70;   // これだけ引っぱったら（指の動きの 1/2.5）、離したときに更新
  let startY = 0, pulling = false, dist = 0;

  function 中で動かせる(el) {
    while (el && el !== document.body) {
      if (el.scrollHeight > el.clientHeight + 2) {
        const oy = getComputedStyle(el).overflowY;
        if ((oy === 'auto' || oy === 'scroll') && el.scrollTop > 0) return true;
      }
      el = el.parentElement;
    }
    return false;
  }
  function 見せる() {
    const ready = dist >= しきい;
    ptr.style.transform = `translate(-50%, ${Math.min(dist, しきい + 30) - 50}px)`;
    ptr.style.opacity = String(Math.min(1, dist / 40));
    ptr.classList.toggle('ready', ready);
    ptr.querySelector('.ptr-text').textContent = ready ? '離すと更新' : '引っぱって更新';
  }
  function もどす() {
    pulling = false; dist = 0;
    ptr.style.transition = 'transform .2s, opacity .2s';
    ptr.style.transform = 'translate(-50%, -50px)'; ptr.style.opacity = '0';
    ptr.classList.remove('ready');
    setTimeout(function () { ptr.style.transition = ''; }, 220);
  }
  document.addEventListener('touchstart', function (e) {
    if (e.touches.length !== 1 || appRefreshing) return;
    if ((window.scrollY || document.documentElement.scrollTop || 0) > 0) return;
    if (document.querySelector('.modal-bg.open')) return;
    if (中で動かせる(e.target)) return;
    startY = e.touches[0].clientY; pulling = true; dist = 0;
  }, { passive: true });
  document.addEventListener('touchmove', function (e) {
    if (!pulling) return;
    const dy = e.touches[0].clientY - startY;
    if (dy <= 0 || (window.scrollY || 0) > 0) { if (dist) もどす(); else pulling = false; return; }
    dist = dy / 2.5;
    if (e.cancelable) e.preventDefault();   // 画面ごと引っぱられるのを止め、印だけを動かす
    見せる();
  }, { passive: false });
  document.addEventListener('touchend', function () {
    if (!pulling) return;
    const go = dist >= しきい;
    もどす();
    if (go) refreshAppData();
  }, { passive: true });
  document.addEventListener('touchcancel', function () { if (pulling) もどす(); }, { passive: true });
})();

function renderBlogList(containerId, limit, filterType = null, filterCategory = '全て') {
  const el = document.getElementById(containerId);
  if (!el) return;

  let items = blogItems;
  if (filterType) {
    items = items.filter(i => getBlogItemType(i) === filterType);
  }
  if (filterCategory && filterCategory !== '全て') {
    items = items.filter(i => i.category === filterCategory);
  }

  items = items.slice(0, limit);

  if (!items.length) {
    el.innerHTML = '<div style="text-align:center;font-size:13px;color:var(--text-light);padding:28px 0">記事がありません</div>';
    return;
  }
  el.innerHTML = '';
  items.forEach(item => {
    const div = document.createElement('div');
    div.className = 'blog-card';
    const displayDate = formatCustomerDateYmd(item.date);

    let bodyHtml = '';
    if (item.body) {
      const previewText = String(item.body || '')
        .replace(/(^|\n)\s*📷\s*https?:\/\/\S+/g, '$1')
        .replace(/\n{3,}/g, '\n\n')
        .trim();
      if (previewText) {
        bodyHtml = `<div class="blog-body-preview managed-rich-text">${renderManagedTextHtml(previewText, { stripInlineImages: true })}</div>`;
      }
    }

    div.innerHTML = `<div class="blog-inner"><div class="blog-icon">${buildNoticeFeedIconHtml(item)}</div><div style="flex:1"><div class="blog-meta"><span class="blog-date">${escapeHtml(displayDate)}</span><span class="blog-cat">${escapeHtml(item.category || '')}</span>${buildUnreadBadgeHtml('blog', item)}</div><div class="blog-title">${escapeHtml(item.title || '')}</div>${bodyHtml}</div></div>`;
    div.onclick = () => openBlogDetail(item);
    el.appendChild(div);
  });
}

function renderDividedBlogList() {
  const newsCat = document.getElementById('newsCategoryFilter')?.value || '全て';
  renderBlogList('newsPageList', 999, null, newsCat);
}

function normalizeManagedCategoryType(type) {
  const value = String(type || '').trim();
  return ['お知らせ', 'ブログ', 'メニュー', '通知'].indexOf(value) !== -1 ? value : '';
}

function normalizeCategoryLookupKey(value) {
  return String(value || '')
    .trim()
    .toLowerCase()
    .replace(/[ぁ-ん]/g, function (char) {
      return String.fromCharCode(char.charCodeAt(0) + 0x60);
    })
    .replace(/[\s\u3000_\-\/]/g, '');
}

function getManagedCategoryNamesByTypes(types) {
  const allowed = {};
  (types || []).forEach(function (type) {
    const normalized = normalizeManagedCategoryType(type);
    if (normalized) allowed[normalized] = true;
  });

  const names = [];
  const seen = {};
  (allBlogCategories || []).forEach(function (item) {
    const type = normalizeManagedCategoryType(item && item.type);
    const name = String(item && item.name || '').trim();
    if (!name || !allowed[type] || seen[name]) return;
    seen[name] = true;
    names.push(name);
  });
  return names;
}

function getManagedNoticeCategoryMap() {
  const defaults = [
    { kind: 'blog', fallback: 'NEWS', aliases: ['news', 'ニュース'] },
    { kind: 'calendar', fallback: 'カレンダー', aliases: ['カレンダー', 'calendar'] },
    { kind: 'product', fallback: 'ショップ', aliases: ['ショップ', 'shop'] },
    { kind: 'menu', fallback: 'ホーム', aliases: ['ホーム', 'home'] }
  ];
  const masterNames = getManagedCategoryNamesByTypes(['通知']);
  const entries = masterNames.map(function (name) {
    return { name: name, key: normalizeCategoryLookupKey(name) };
  });
  const assigned = {};
  const used = {};

  defaults.forEach(function (item) {
    const lookupKeys = item.aliases.map(normalizeCategoryLookupKey).concat([normalizeCategoryLookupKey(item.fallback)]);
    const matchedIndex = entries.findIndex(function (entry, index) {
      return !used[index] && lookupKeys.indexOf(entry.key) !== -1;
    });
    if (matchedIndex >= 0) {
      assigned[item.kind] = entries[matchedIndex].name;
      used[matchedIndex] = true;
    }
  });

  const remaining = entries.filter(function (entry, index) {
    return !used[index];
  }).map(function (entry) {
    return entry.name;
  });

  defaults.forEach(function (item) {
    if (!assigned[item.kind] && remaining.length) {
      assigned[item.kind] = remaining.shift();
    }
    if (!assigned[item.kind]) assigned[item.kind] = item.fallback;
  });

  return assigned;
}

function resolveManagedNoticeCategory(kind, fallback) {
  const map = getManagedNoticeCategoryMap();
  return map[kind] || fallback || '';
}

function normalizeNoticeVisibilityStatus(status) {
  return String(status || '').trim() === '非公開' ? '非公開' : '公開';
}

function isNoticeFeedEntryVisible(item) {
  return normalizeNoticeVisibilityStatus(item && item.noticeStatus) === '公開';
}

function updateBlogCategoryFilters() {
  const filter = document.getElementById('newsCategoryFilter');
  if (!filter) return;

  const previousValue = filter.value || '全て';
  const categoryNames = [];
  const seen = {};

  getManagedCategoryNamesByTypes(['お知らせ', 'ブログ']).forEach(function (name) {
    if (!name || seen[name]) return;
    seen[name] = true;
    categoryNames.push(name);
  });

  (blogItems || []).forEach(function (item) {
    const name = String(item && item.category || '').trim();
    if (!name || seen[name]) return;
    const type = getBlogItemType(item);
    if (type !== 'お知らせ' && type !== 'ブログ') return;
    seen[name] = true;
    categoryNames.push(name);
  });

  filter.innerHTML = '<option value="全て">カテゴリ: 全て</option>' + categoryNames.map(function (name) {
    return `<option value="${escapeHtml(name)}">${escapeHtml(name)}</option>`;
  }).join('');

  filter.value = seen[previousValue] ? previousValue : '全て';
}

function renderPushNotices() {
  const container = document.getElementById('noticeList');
  if (!container) return;

  let items = buildNoticeFeedItems();

  updateNoticeCategoryFilter(items);
  const filterValue = document.getElementById('noticeCategoryFilter') ? document.getElementById('noticeCategoryFilter').value : '';

  if (filterValue) {
    items = items.filter(function (item) {
      return item.category === filterValue;
    });
  }

  if (items.length === 0) {
    container.innerHTML = '<div style="text-align:center; padding:40px 20px; color:var(--text-mid);">条件に一致するお知らせはありません</div>';
    return;
  }

  container.innerHTML = '';
  items.forEach(function (item) {
    const card = document.createElement('div');
    card.className = 'blog-card';
    card.innerHTML = `
      <div class="blog-inner">
        <div class="blog-icon">${buildNoticeFeedIconHtml(item)}</div>
        <div style="flex:1">
          <div class="blog-meta">
            <span class="blog-cat">${escapeHtml(item.category)}</span>
            <span class="blog-date">${escapeHtml(item.dateLabel || '')}</span>
            ${buildUnreadBadgeHtml(item.kind, item)}
          </div>
          <div class="blog-title">${escapeHtml(item.title)}</div>
          <div class="blog-body-preview managed-rich-text">${renderManagedTextHtml(item.body || '', { stripInlineImages: true })}</div>
        </div>
      </div>
    `;
    card.onclick = function () { openNoticeFeedItem(item); };
    container.appendChild(card);
  });
}

function buildNoticeFeedIconHtml(item) {
  const imageCandidates = normalizeManagedImageList(item && (item.imageUrls || item.image || item.imageUrl || item.icon));
  const imageUrl = imageCandidates.length ? getContentDisplayImageUrl(imageCandidates[0]) : '';
  if (imageUrl) {
    return `<img src="${escapeHtml(imageUrl)}" class="blog-icon-image" alt="" loading="lazy" decoding="async" referrerpolicy="no-referrer">`;
  }
  return `<span class="blog-icon-emoji">${escapeHtml(item && item.icon || '📢')}</span>`;
}

function openNoticeFeedItem(item) {
  if (!item) return;
  if (item.kind === 'blog') {
    const blog = blogItems.find(function (entry) {
      return buildContentItemKey('blog', entry) === item.sourceKey;
    });
    if (blog) {
      openBlogDetail(blog);
      return;
    }
  }
  if (item.kind === 'calendar') {
    const calendarIndex = calendarData.findIndex(function (entry) {
      return buildContentItemKey('calendar', entry) === item.sourceKey;
    });
    if (calendarIndex >= 0) {
      openCalendarEventDetail(calendarIndex);
      return;
    }
  }
  if (item.kind === 'product') {
    const productIndex = PRODUCTS.findIndex(function (entry) {
      return buildContentItemKey('product', entry) === item.sourceKey;
    });
    if (productIndex >= 0) {
      switchPage('shop');
      openProductModal(productIndex);
      return;
    }
  }
  if (item.kind === 'menu') {
    const menuIndex = USER_MENUS.findIndex(function (entry) {
      return buildContentItemKey('menu', entry) === item.sourceKey;
    });
    if (menuIndex >= 0) {
      switchPage('menu-list');
      openMenuDetail(menuIndex);
      return;
    }
  }
  markContentItemSeen(item.kind || 'blog', item);
  openBlogDetail({
    category: item.category,
    title: item.title,
    date: item.dateLabel,
    body: item.body,
    image: item.image || '',
    imageUrls: item.imageUrls || [],
    linkUrl: item.linkUrl || '',
    linkButtonText: item.linkButtonText || '',
    hasEmbeddedImage: item.hasEmbeddedImage === true,
    rowIdx: item.rowIdx || 0
  });
}

function updateMenuCategoryFilter() {
  const select = document.getElementById('menuCategoryFilter');
  if (!select) return;

  const currentValue = select.value || '全て';
  const categories = [];
  const seen = {};

  getManagedCategoryNamesByTypes(['メニュー']).forEach(function (name) {
    if (!name || seen[name]) return;
    seen[name] = true;
    categories.push(name);
  });

  (USER_MENUS || []).forEach(function (item) {
    const name = String(item && item.category || '').trim();
    if (!name || seen[name]) return;
    seen[name] = true;
    categories.push(name);
  });

  select.innerHTML = '<option value="全て">カテゴリ: 全て</option>' + categories.map(function (name) {
    return `<option value="${escapeHtml(name)}">${escapeHtml(name)}</option>`;
  }).join('');
  select.value = seen[currentValue] ? currentValue : '全て';
}

function buildNoticeFeedItems() {
  const minimumTimestamp = getNoticeItemTimestamp(NOTICE_FEED_START_DATE);

  // Blog: GAS側で新しい順にソート済みなので、indexが小さいほど新しい
  const blogFeed = (blogItems || []).map(function (item, index) {
    const publishMeta = buildNoticePublishMeta({
      noticeListedAt: item.noticeListedAt,
      updatedAt: item.updatedAt,
      fallbackDate: item.date,
      useFallbackDateForSort: true,
      useFallbackDateForLabel: true,
      useFallbackDateForVisibility: true
    });
    return {
      kind: 'blog',
      sourceKey: buildContentItemKey('blog', item),
      sourceWeight: (blogItems.length - index),
      sortOrder: Number(item.sortOrder || 0),
      timestamp: publishMeta.timestamp,
      visibilityTimestamp: publishMeta.visibilityTimestamp,
      dateLabel: publishMeta.dateLabel,
      category: resolveManagedNoticeCategory('blog', 'NEWS'),
      title: item.title || '',
      body: item.body || '',
      image: getDisplayImageUrl(item.image || item.imageUrl || ''),
      imageUrls: normalizeManagedImageList(item.imageUrls || item.image || item.imageUrl),
      icon: item.icon || '📢',
      linkUrl: item.linkUrl || '',
      linkButtonText: item.linkButtonText || '',
      hasEmbeddedImage: item.hasEmbeddedImage === true,
      rowIdx: Number(item.rowIdx) || 0
    };
  }).filter(isNoticeFeedEntryVisible);

  // Calendar: スプレッドシート追加順
  const calendarFeed = (calendarData || []).filter(function (event) {
    return !isCalendarHolidayEvent(event) && !isCalendarVisitEvent(event);
  }).map(function (event, index) {
    const publishMeta = buildNoticePublishMeta({
      noticeListedAt: event.noticeListedAt,
      updatedAt: event.updatedAt,
      fallbackDate: event.date,
      useFallbackDateForVisibility: true
    });
    return {
      kind: 'calendar',
      sourceKey: buildContentItemKey('calendar', event),
      sourceWeight: index,
      sortOrder: Number(event.sortOrder || 0),
      timestamp: publishMeta.timestamp,
      visibilityTimestamp: publishMeta.visibilityTimestamp,
      dateLabel: publishMeta.dateLabel,
      category: resolveManagedNoticeCategory('calendar', 'カレンダー'),
      title: event.title || '',
      body: event.desc || '',
      image: getDisplayImageUrl(event.image || ''),
      imageUrls: normalizeManagedImageList(event.imageUrls || event.image),
      icon: '📅',
      linkUrl: event.linkUrl || '',
      linkButtonText: event.linkButtonText || ''
    };
  }).filter(isNoticeFeedEntryVisible);

  const productFeed = (PRODUCTS || []).map(function (product, index) {
    const publishMeta = buildNoticePublishMeta({
      noticeListedAt: product.noticeListedAt,
      updatedAt: product.updatedAt
    });
    return {
      kind: 'product',
      sourceKey: buildContentItemKey('product', product),
      sourceWeight: (PRODUCTS.length - index),
      sortOrder: Number(product.sortOrder || 0),
      timestamp: publishMeta.timestamp,
      visibilityTimestamp: publishMeta.visibilityTimestamp,
      dateLabel: publishMeta.dateLabel,
      category: resolveManagedNoticeCategory('product', 'ショップ'),
      title: product.name || '',
      body: product.description || '',
      image: getDisplayImageUrl(product.icon || ''),
      imageUrls: normalizeManagedImageList(product.imageUrls || product.icon),
      icon: '🛍️'
    };
  }).filter(isNoticeFeedEntryVisible);

  // Home: メニュー一覧はホームから閲覧する導線のため、カテゴリは「ホーム」でまとめる
  const menuFeed = (USER_MENUS || []).map(function (menu, index) {
    const publishMeta = buildNoticePublishMeta({
      noticeListedAt: menu.noticeListedAt,
      updatedAt: menu.updatedAt,
      fallbackDate: menu.date,
      useFallbackDateForSort: true,
      useFallbackDateForLabel: true,
      useFallbackDateForVisibility: true
    });
    return {
      kind: 'menu',
      sourceKey: buildContentItemKey('menu', menu),
      sourceWeight: index,
      sortOrder: Number(menu.sortOrder || 0),
      timestamp: publishMeta.timestamp,
      visibilityTimestamp: publishMeta.visibilityTimestamp,
      dateLabel: publishMeta.dateLabel,
      category: resolveManagedNoticeCategory('menu', 'ホーム'),
      title: menu.name || '',
      body: menu.description || (menu.reservationStatus ? '予約状況: ' + menu.reservationStatus : ''),
      image: getDisplayImageUrl(menu.imageUrl || ''),
      imageUrls: normalizeManagedImageList(menu.imageUrls || menu.imageUrl),
      icon: '🍴'
    };
  }).filter(isNoticeFeedEntryVisible);

  return blogFeed.concat(calendarFeed, productFeed, menuFeed).filter(function (item) {
    const visibilityTimestamp = Number(item.visibilityTimestamp || item.timestamp || 0);
    if (!visibilityTimestamp) return true;
    return visibilityTimestamp >= minimumTimestamp;
  }).sort(function (a, b) {
    const diff = (b.timestamp || 0) - (a.timestamp || 0);
    if (diff !== 0) return diff;

    const sortA = a.sortOrder || 0;
    const sortB = b.sortOrder || 0;
    if (sortA !== sortB) return sortB - sortA;
    return (b.sourceWeight || 0) - (a.sourceWeight || 0);
  });
}

/**
 * お知らせ一覧のカテゴリ選択肢を更新する
 */
function updateNoticeCategoryFilter(items) {
  const select = document.getElementById('noticeCategoryFilter');
  if (!select) return;

  const current = select.value;
  const seen = {};
  const categories = [];
  (items || []).forEach(function (item) {
    const name = String(item && item.category || '').trim();
    if (!name || seen[name]) return;
    seen[name] = true;
    categories.push(name);
  });
  if (!categories.length) {
    Object.values(getManagedNoticeCategoryMap()).forEach(function (name) {
      if (!name || seen[name]) return;
      seen[name] = true;
      categories.push(name);
    });
  }

  const options = ['<option value="">全て</option>'];
  categories.forEach(cat => {
    options.push(`<option value="${escapeHtml(cat)}">${escapeHtml(cat)}</option>`);
  });

  select.innerHTML = options.join('');
  select.value = seen[current] ? current : '';
}

function buildBlogCategoryTypeMap(categories) {
  const map = {};
  (categories || []).forEach(function (item) {
    const name = String(item && item.name || '').trim();
    const type = normalizeManagedCategoryType(item && item.type);
    if (!name) return;
    if (type === 'お知らせ' || type === 'ブログ') {
      map[name] = type;
    }
  });
  return map;
}

function normalizeBlogItems(items, categories) {
  const categoryTypeMap = buildBlogCategoryTypeMap(categories);
  return (items || []).map(function (item) {
    const category = String(item && item.category || 'お知らせ').trim() || 'お知らせ';
    const body = String(item && item.body || '');
    const embeddedImage = extractEmbeddedImageUrl(body);
    const inferredType = getInferredBlogType(category, categoryTypeMap[category], item && item.type);
    const imageUrls = normalizeManagedImageList(item && (item.imageUrls || item.images || [item.image, item.imageUrl]));
    const effectiveImageUrls = imageUrls.length ? imageUrls : (embeddedImage ? [embeddedImage] : []);
    return {
      date: normalizeBlogDate(item && item.date),
      updatedAt: String(item && item.updatedAt || item && item.date || ''),
      noticeListedAt: String(item && item.noticeListedAt || ''),
      title: String(item && item.title || ''),
      category: category,
      type: inferredType,
      sortOrder: Number(item && item.sortOrder || 0),
      icon: String(item && item.icon || (inferredType === 'お知らせ' ? '📢' : '📝')),
      body: body,
      image: effectiveImageUrls[0] || '',
      imageUrls: effectiveImageUrls,
      linkUrl: String(item && (item.linkUrl || item.link_url) || '').trim(),
      linkButtonText: String(item && (item.linkButtonText || item.link_button_text) || '').trim(),
      hasEmbeddedImage: !!embeddedImage,
      rowIdx: Number(item && item.rowIdx) || 0, // 読んだ人数を数えるときの記事の番号（recordNewsView）
      noticeStatus: normalizeNoticeVisibilityStatus(item && item.noticeStatus)
    };
  }).filter(function (item) {
    return item.title;
  }).sort(function (a, b) {
    const timeA = parseLooseDateToTimestamp(a.updatedAt || a.date);
    const timeB = parseLooseDateToTimestamp(b.updatedAt || b.date);
    return timeB - timeA;
  });
}

function normalizeCalendarEventEntry(item) {
  const event = item && typeof item === 'object' ? item : {};
  const imageUrls = normalizeManagedImageList(event.imageUrls || event.images || event.image);
  return {
    rowIdx: event.rowIdx,
    date: String(event.date || ''),
    title: String(event.title || ''),
    desc: String(event.desc || ''),
    color: String(event.color || '#e57373'),
    category: String(event.category || ''),
    image: imageUrls[0] || getDisplayImageUrl(event.image) || '',
    imageUrls: imageUrls,
    updatedAt: String(event.updatedAt || ''),
    noticeListedAt: String(event.noticeListedAt || ''),
    publishAt: String(event.publishAt || ''),
    linkUrl: String(event.linkUrl || event.link_url || '').trim(),
    linkButtonText: String(event.linkButtonText || event.link_button_text || '').trim(),
    // どのメニューの開催回か。メニュー一覧に「◯月◯日開催予定」を出すのに使う。
    menuRowIdx: Number(event.menuRowIdx || 0) || 0,
    noticeStatus: normalizeNoticeVisibilityStatus(event.noticeStatus),
    sortOrder: Number(event.sortOrder || 0)
  };
}

function normalizeBlogDate(rawValue) {
  const raw = String(rawValue || '').trim();
  const match = raw.match(/^(\d{4})[.\/-](\d{1,2})[.\/-](\d{1,2})(?:\D+(\d{1,2}):(\d{1,2}))?$/);
  if (!match) return raw;
  return match[1] + '/' + String(match[2]).padStart(2, '0') + '/' + String(match[3]).padStart(2, '0');
}

function getInferredBlogType(category, categoryType, rawType) {
  if (rawType === 'お知らせ' || rawType === 'ブログ') return rawType;
  if (categoryType === 'お知らせ' || categoryType === 'ブログ') return categoryType;
  return category === 'お知らせ' || category === '休診情報' ? 'お知らせ' : 'ブログ';
}

function getBlogItemType(item) {
  return getInferredBlogType(item && item.category, item && item.type, item && item.type);
}

function extractEmbeddedImageUrl(body) {
  const match = String(body || '').match(/📷\s*(https?:\/\/\S+)/);
  return match ? match[1] : '';
}

function getDisplayImageUrl(rawValue) {
  const value = String(rawValue || '').trim();
  if (/^https?:\/\//i.test(value) || /^data:image\//i.test(value)) return value;
  return '';
}

function normalizeManagedImageList(rawValue) {
  if (Array.isArray(rawValue)) {
    return rawValue.reduce(function (acc, item) {
      return acc.concat(normalizeManagedImageList(item));
    }, []);
  }
  const raw = String(rawValue || '').trim();
  if (!raw) return [];
  if (raw.charAt(0) === '[') {
    try {
      const parsed = JSON.parse(raw);
      if (Array.isArray(parsed)) return normalizeManagedImageList(parsed);
    } catch (error) {
      console.warn('[images] failed to parse image list', error);
    }
  }
  const parts = raw.split(/\r?\n+/).map(function (item) {
    return String(item || '').trim();
  }).filter(Boolean);
  const candidates = parts.length > 1 ? parts : [raw];
  return candidates.map(getDisplayImageUrl).filter(Boolean).filter(function (url, index, array) {
    return array.indexOf(url) === index;
  });
}

function extractDriveFileId(rawValue) {
  const value = String(rawValue || '').trim();
  if (!value) return '';
  const idPatterns = [
    /[?&]id=([a-zA-Z0-9_-]+)/,
    /\/d\/([a-zA-Z0-9_-]+)/,
    /\/thumbnail\?id=([a-zA-Z0-9_-]+)/,
    /\/uc\?(?:[^#]*&)?id=([a-zA-Z0-9_-]+)/
  ];
  for (let i = 0; i < idPatterns.length; i++) {
    const matched = value.match(idPatterns[i]);
    if (matched && matched[1]) return matched[1];
  }
  return '';
}

function getContentDisplayImageUrl(rawValue) {
  const value = getDisplayImageUrl(rawValue);
  if (!value) return '';
  const driveFileId = extractDriveFileId(value);
  if (!driveFileId) return value;
  return 'https://lh3.googleusercontent.com/d/' + driveFileId + '=w1600';
}

function buildDetailImageGalleryHtml(images, altBase, extraStyle) {
  const imageUrls = normalizeManagedImageList(images).map(function (url) {
    return getContentDisplayImageUrl(url);
  }).filter(Boolean);
  if (!imageUrls.length) return '';
  const style = extraStyle ? ` style="${extraStyle}"` : '';
  return `<div class="detail-image-gallery"${style}>${imageUrls.map(function (url, index) {
    return `<div class="blog-media-frame blog-media-frame--detail"><img src="${url}" class="blog-media-image blog-media-image--detail" alt="${escapeHtml((altBase || 'image') + ' ' + (index + 1))}"></div>`;
  }).join('')}</div>`;
}

function parseLooseDateToTimestamp(rawValue) {
  if (typeof rawValue === 'number' && Number.isFinite(rawValue)) return rawValue;
  const raw = String(rawValue || '').trim();
  if (!raw) return 0;
  const matched = raw.match(/^(\d{4})[.\/-](\d{1,2})[.\/-](\d{1,2})(?:\D+(\d{1,2}):(\d{1,2}))?$/);
  if (matched) {
    return new Date(
      Number(matched[1]),
      Number(matched[2]) - 1,
      Number(matched[3]),
      Number(matched[4] || 0),
      Number(matched[5] || 0),
      0,
      0
    ).getTime();
  }
  const parsed = Date.parse(raw);
  return Number.isFinite(parsed) ? parsed : 0;
}

function formatCustomerDateYmd(rawValue) {
  if (rawValue instanceof Date) {
    if (Number.isNaN(rawValue.getTime())) return '';
    return rawValue.getFullYear() + '/' +
      String(rawValue.getMonth() + 1).padStart(2, '0') + '/' +
      String(rawValue.getDate()).padStart(2, '0');
  }
  const raw = String(rawValue || '').trim();
  if (!raw) return '';
  const timestamp = parseLooseDateToTimestamp(rawValue);
  if (Number.isFinite(timestamp) && timestamp !== 0) {
    const date = new Date(timestamp);
    if (!Number.isNaN(date.getTime())) {
      return date.getFullYear() + '/' +
        String(date.getMonth() + 1).padStart(2, '0') + '/' +
        String(date.getDate()).padStart(2, '0');
    }
  }
  const dateOnly = raw.split(/[ T]/)[0];
  const match = dateOnly.match(/^(\d{4})[.\/-](\d{1,2})[.\/-](\d{1,2})$/);
  if (match) {
    return match[1] + '/' + String(match[2]).padStart(2, '0') + '/' + String(match[3]).padStart(2, '0');
  }
  return dateOnly.replace(/[.-]/g, '/');
}

function formatCustomerDateYmdHm(rawValue) {
  const timestamp = parseLooseDateToTimestamp(rawValue);
  if (!Number.isFinite(timestamp) || timestamp === 0) return '';
  const date = new Date(timestamp);
  if (Number.isNaN(date.getTime())) return '';
  return date.getFullYear() + '/' +
    String(date.getMonth() + 1).padStart(2, '0') + '/' +
    String(date.getDate()).padStart(2, '0') + ' ' +
    String(date.getHours()).padStart(2, '0') + ':' +
    String(date.getMinutes()).padStart(2, '0');
}

function getNoticeItemTimestamp(rawValue) {
  return parseLooseDateToTimestamp(rawValue);
}

function buildNoticePublishMeta(options) {
  const noticeListedAt = String(options && options.noticeListedAt || '').trim();
  const updatedAt = String(options && options.updatedAt || '').trim();
  const fallbackDate = String(options && options.fallbackDate || '').trim();
  const sortRaw = noticeListedAt || updatedAt || (options && options.useFallbackDateForSort ? fallbackDate : '');
  const labelRaw = noticeListedAt || updatedAt || (options && options.useFallbackDateForLabel ? fallbackDate : '');
  const visibilityRaw = noticeListedAt || updatedAt || (options && options.useFallbackDateForVisibility ? fallbackDate : '');
  return {
    timestamp: getNoticeItemTimestamp(sortRaw),
    visibilityTimestamp: getNoticeItemTimestamp(visibilityRaw),
    dateLabel: formatNoticeDateLabel(labelRaw)
  };
}

function hasExplicitTimeValue(rawValue) {
  if (typeof rawValue === 'number' && Number.isFinite(rawValue)) return true;
  return /\d{1,2}:\d{2}/.test(String(rawValue || '').trim());
}

function formatNoticeDateLabel(rawValue) {
  return formatCustomerDateYmd(rawValue);
}

function formatPushNoticeDate(rawValue) {
  return formatCustomerDateYmd(rawValue);
}

function buildUnreadBadgeHtml(kind, item) {
  return isContentItemUnread(kind, item) ? '<span class="item-new-badge">NEW</span>' : '';
}

function buildFavoriteActionMarkup(kind, item) {
  const entry = buildFavoriteEntry(kind, item);
  if (!entry) return '';
  return '<button class="btn secondary favorite-action-btn" type="button" onclick="toggleFavoriteByKey(\'' + encodeURIComponent(entry.key) + '\')">' +
    (isFavoriteKey(entry.key) ? '★ お気に入りから外す' : '☆ お気に入りに追加') +
    '</button>';
}

function buildFavoriteEntry(kind, item) {
  if (!item) return null;
  if (kind === 'product') {
    return {
      key: buildContentItemKey('product', item),
      kind: 'product',
      page: 'shop',
      title: item.name || '商品',
      subtitle: item.category || 'ショップ',
      body: item.description || '',
      image: item.icon || '',
      dateLabel: formatCustomerDateYmd(item.updatedAt || item.date || ''),
      contentIndex: PRODUCTS.indexOf(item)
    };
  }
  if (kind === 'blog') {
    return {
      key: buildContentItemKey('blog', item),
      kind: 'blog',
      page: 'blog',
      title: item.title || 'NEWS',
      subtitle: item.category || 'NEWS',
      body: item.body || '',
      image: item.image || item.imageUrl || '',
      dateLabel: formatCustomerDateYmd(item.updatedAt || item.date || ''),
      contentIndex: blogItems.indexOf(item)
    };
  }
  if (kind === 'menu') {
    return {
      key: buildContentItemKey('menu', item),
      kind: 'menu',
      page: 'menu-list',
      title: item.name || 'メニュー',
      subtitle: item.category || 'ホーム',
      body: item.description || '',
      image: item.imageUrl || '',
      dateLabel: formatCustomerDateYmd(item.updatedAt || item.date || ''),
      contentIndex: USER_MENUS.indexOf(item)
    };
  }
  if (kind === 'calendar') {
    return {
      key: buildContentItemKey('calendar', item),
      kind: 'calendar',
      page: 'calendar',
      title: item.title || 'イベント',
      subtitle: 'カレンダー',
      body: item.desc || '',
      image: item.image || '',
      dateLabel: formatCustomerDateYmd(item.updatedAt || item.date || ''),
      contentIndex: calendarData.indexOf(item)
    };
  }
  return null;
}

function toggleFavoriteByKey(key) {
  const resolvedKey = decodeURIComponent(String(key || ''));
  const existing = getFavoriteEntries().find(function (entry) {
    return entry && entry.key === resolvedKey;
  });
  if (existing) {
    saveFavoriteEntries(getFavoriteEntries().filter(function (entry) {
      return entry.key !== resolvedKey;
    }));
    showToast('お気に入りから外しました');
  } else {
    const entry = (PRODUCTS || []).map(function (item) { return buildFavoriteEntry('product', item); })
      .concat((blogItems || []).map(function (item) { return buildFavoriteEntry('blog', item); }))
      .concat((USER_MENUS || []).map(function (item) { return buildFavoriteEntry('menu', item); }))
      .concat((calendarData || []).map(function (item) { return buildFavoriteEntry('calendar', item); }))
      .find(function (item) { return item && item.key === resolvedKey; });
    if (!entry) return;
    toggleFavoriteEntry(entry);
    showToast('お気に入りに追加しました');
  }
  renderFavoriteList();
  refreshActiveDetailViews();
}

function refreshActiveDetailViews() {
  if (document.getElementById('blogDetailModal').classList.contains('open')) {
    const currentTitle = document.querySelector('#blogDetailContent .blog-detail-title');
    if (currentTitle) {
      const blog = blogItems.find(function (item) {
        return item.title === currentTitle.textContent;
      });
      if (blog) openBlogDetail(blog);
    }
  }
  if (document.getElementById('menuDetailModal').classList.contains('open')) {
    const titleNode = document.querySelector('#menuDetailContent .blog-detail-title');
    if (titleNode) {
      const menu = USER_MENUS.find(function (item) {
        return item.name === titleNode.textContent;
      });
      if (menu) openMenuDetail(USER_MENUS.indexOf(menu));
    }
  }
  if (document.getElementById('calendarEventDetailModal').classList.contains('open')) {
    const titleNode = document.querySelector('#calendarEventDetailContent .blog-detail-title');
    if (titleNode) {
      const event = calendarData.find(function (item) {
        return item.title === titleNode.textContent;
      });
      if (event) openCalendarEventDetail(calendarData.indexOf(event));
    }
  }
  if (document.getElementById('productModal').classList.contains('open') && currentProdIdx != null) {
    openProductModal(currentProdIdx);
  }
}
// お知らせを読んだ人数（院長の依頼 2026-09-30）。記事を開いたら、この端末から1回だけ知らせる。
// 届いたものだけ覚える（届かなければ次に開いたときにもう一度）。失敗しても画面には何も出さない。
// サーバーは会員ID（無ければ端末の番号）で1人と数える（services/manage writes.お知らせを読んだ）。
const NEWS_VIEWED_STORAGE_KEY = 'mayumi_news_viewed_v1';
function recordNewsView(item) {
  const rowIdx = Number(item && item.rowIdx);
  if (!rowIdx) return;
  let sent = [];
  try { sent = JSON.parse(localStorage.getItem(NEWS_VIEWED_STORAGE_KEY) || '[]') || []; } catch (e) { sent = []; }
  if (sent.indexOf(rowIdx) !== -1) return;
  postToGAS({
    type: 'newsView',
    rowIdx: rowIdx,
    memberId: (_profile && _profile.memberId) || '',
    deviceId: getCurrentDeviceSessionId()
  }, { skipRetryQueue: true, silent: true }).then(function (res) {
    if (!res || res.status !== 'ok') return;
    try {
      const latest = JSON.parse(localStorage.getItem(NEWS_VIEWED_STORAGE_KEY) || '[]') || [];
      if (latest.indexOf(rowIdx) === -1) latest.push(rowIdx);
      localStorage.setItem(NEWS_VIEWED_STORAGE_KEY, JSON.stringify(latest.slice(-500)));
    } catch (e) { }
  }).catch(function () { });
}

function openBlogDetail(item) {
  markContentItemSeen(item && item.kind ? item.kind : 'blog', item);
  try { recordNewsView(item); } catch (e) { }
  const detailImageHtml = !item.hasEmbeddedImage
    ? buildDetailImageGalleryHtml(item.imageUrls || item.image, item.title || 'Blog Image')
    : '';

  const formattedBody = renderManagedTextHtml(item.body || '', {
    inlineImageClass: 'blog-inline-image blog-inline-image--detail',
    inlineImageAlt: (item.title || '記事画像')
  }) || '本文はありません。';
  const displayDate = formatCustomerDateYmd(item.date);
  const absoluteUrl = ensureAbsoluteUrl(item.linkUrl);

  const linkText = item.linkButtonText || '詳しく見る';
  const linkButtonHtml = absoluteUrl ? `
    <div style="margin-top:28px; text-align:center;">
      <button class="btn primary" style="max-width:320px; font-weight:bold; font-size:16px;" type="button" data-url="${escapeHtml(absoluteUrl)}" onclick="window.open(this.dataset.url, '_blank', 'noopener')">
        ${escapeHtml(linkText)} 🔗
      </button>
    </div>` : '';

  document.getElementById('blogDetailContent').innerHTML = `
    <span class="blog-detail-cat">${escapeHtml(item.category || '')}</span>
    <div class="blog-detail-title">${escapeHtml(item.title || '')}</div>
    <div class="blog-detail-date">${escapeHtml(displayDate)}</div>
    ${detailImageHtml}
    <div class="blog-detail-body managed-rich-text">${formattedBody}</div>
    ${linkButtonHtml}
    <div style="margin-top:20px;">${buildFavoriteActionMarkup('blog', item)}</div>
    <div style="height:80px;"></div>`;
  if (document.getElementById('page-blog').classList.contains('active')) {
    renderDividedBlogList();
  } else {
    renderBlogList('homeNewsList', 3);
  }
  if (document.getElementById('page-notices').classList.contains('active')) {
    renderPushNotices();
  }
  updateNavBadges();
  openModal('blogDetailModal');
}

// ===== ショップ =====
function openProductModal(idx) {
  currentProdIdx = idx; modalQty = 1;
  const p = PRODUCTS[idx];
  if (!p) return;
  markContentItemSeen('product', p);
  const img = document.getElementById('prodModalImg');
  const statusEl = document.getElementById('prodModalStatus');
  const qtyRow = document.getElementById('prodQtyRow');
  const minusBtn = document.getElementById('prodQtyMinusBtn');
  const plusBtn = document.getElementById('prodQtyPlusBtn');
  const addBtn = document.getElementById('prodAddToCartBtn');
  const soldOut = isProductSoldOut(p);
  const lowStock = isProductLowStock(p);
  img.className = 'prod-img';
  const productGalleryHtml = buildDetailImageGalleryHtml(p.imageUrls || p.icon, p.name || 'Product Image');

  // 1. iconがURL(http/data)ならそれを最優先、次にimgKeyMap、最後に絵文字
  if (productGalleryHtml) {
    img.style.background = '#f8f5f0';
    img.innerHTML = productGalleryHtml;
  } else if (p.icon && (p.icon.startsWith('http') || p.icon.startsWith('data:'))) {
    img.style.background = '#f8f5f0';
    img.innerHTML = '<img src="' + getContentDisplayImageUrl(p.icon) + '" alt="" class="prod-img-media">';
  } else if (p.imgKey && PROD_IMAGES[p.imgKey]) {
    img.style.background = '#f8f5f0';
    img.innerHTML = '<img src="' + PROD_IMAGES[p.imgKey] + '" alt="" class="prod-img-media">';
  } else {
    img.style.background = '';
    img.textContent = p.icon || '🌿';
  }
  document.getElementById('prodModalName').textContent = p.name;
  document.getElementById('prodModalPrice').innerHTML = buildProductPriceMarkup(p, 1, { mode: 'unit', includeTax: true, showPeriod: true });
  if (statusEl) {
    if (soldOut) {
      statusEl.className = 'prod-status-badge soldout';
      statusEl.textContent = 'SOLD OUT';
      statusEl.style.display = 'inline-flex';
    } else if (lowStock) {
      statusEl.className = 'prod-status-badge lowstock';
      statusEl.textContent = '残りわずか';
      statusEl.style.display = 'inline-flex';
    } else {
      statusEl.className = 'prod-status-badge';
      statusEl.textContent = '';
      statusEl.style.display = 'none';
    }
  }

  let descHtml = renderManagedTextHtml(p.description || '', {
    inlineImageClass: 'blog-inline-image blog-inline-image--detail',
    inlineImageAlt: (p.name || '商品画像')
  });
  const descriptionGalleryHtml = buildDetailImageGalleryHtml(p.descriptionImageUrls || p.descriptionImage, (p.name || 'Product') + ' Description Image', 'margin-top:12px;');
  if (descriptionGalleryHtml) {
    descHtml += descriptionGalleryHtml;
  }
  const prodModalDesc = document.getElementById('prodModalDesc');
  prodModalDesc.classList.add('managed-rich-text');
  prodModalDesc.innerHTML = descHtml || '商品説明はありません';
  prodModalDesc.style.display = 'none'; // 初期非表示
  const favoriteWrap = document.getElementById('prodModalFavoriteWrap');
  if (favoriteWrap) favoriteWrap.innerHTML = buildFavoriteActionMarkup('product', p);
  document.getElementById('modalQtyDisp').textContent = 1;
  if (qtyRow) qtyRow.classList.toggle('is-disabled', soldOut);
  if (minusBtn) minusBtn.disabled = soldOut;
  if (plusBtn) plusBtn.disabled = soldOut;
  if (addBtn) {
    addBtn.disabled = soldOut;
    addBtn.textContent = soldOut ? 'SOLD OUT' : 'カートに追加する 🛒';
  }
  updateNavBadges();
  openModal('productModal');
}

function toggleModalDesc() {
  const desc = document.getElementById('prodModalDesc');
  const isHidden = window.getComputedStyle(desc).display === 'none';
  desc.style.display = isHidden ? 'block' : 'none';
  event.target.textContent = isHidden ? '× 閉じる' : '商品説明をみる';
}
function changeQty(d) {
  const product = PRODUCTS[currentProdIdx];
  if (isProductSoldOut(product)) return;
  modalQty = Math.max(1, modalQty + d);
  document.getElementById('modalQtyDisp').textContent = modalQty;
}
function addToCart() {
  const product = PRODUCTS[currentProdIdx];
  if (!product || isProductSoldOut(product)) {
    showToast('現在この商品は売切です');
    return;
  }
  const ex = cart.find(c => c.idx === currentProdIdx);
  if (ex) ex.qty += modalQty; else cart.push({ idx: currentProdIdx, qty: modalQty });
  closeModal('productModal');
  updateCartUI();
  showToast('カートに追加しました 🛒');
}

// ===== カート =====
function updateCartUI() {
  const count = cart.reduce((s, c) => s + c.qty, 0);
  const badge = document.getElementById('cartBadge');
  badge.style.display = count > 0 ? 'flex' : 'none';
  badge.textContent = count;
  if (document.getElementById('page-cart').classList.contains('active')) renderCart();
}
function renderCart() {
  const empty = document.getElementById('cartEmpty');
  const content = document.getElementById('cartContent');
  if (!cart.length) { empty.style.display = 'block'; content.style.display = 'none'; return; }
  empty.style.display = 'none'; content.style.display = 'block';
  const list = document.getElementById('cartList'); list.innerHTML = '';
  let total = 0;
  cart.forEach((c, ci) => {
    const p = PRODUCTS[c.idx];
    if (!p) return;
    const el = document.createElement('div'); el.className = 'cart-row';
    const soldOut = isProductSoldOut(p);

    // 表示用画像の決定
    let imgSrcHtml = p.icon;
    if (p.icon && (p.icon.startsWith('http') || p.icon.startsWith('data:'))) {
      imgSrcHtml = `<img src="${getContentDisplayImageUrl(p.icon)}" class="cart-thumb-image" alt="">`;
    } else if (p.imgKey && PROD_IMAGES[p.imgKey]) {
      imgSrcHtml = `<img src="${PROD_IMAGES[p.imgKey]}" class="cart-thumb-image" alt="">`;
    }

    const pricing = getProductPricing(p, c.qty);
    let subtotal = pricing.total;
    let priceNote = buildProductPriceMarkup(p, c.qty, { mode: 'total', includeTax: false, showPeriod: false });
    if (!soldOut) total += subtotal;

    const cartControlsHtml = soldOut
      ? `<div class="cart-unavailable-note">SOLD OUT / カートから削除してください</div>`
      : `<div class="cart-qty-row"><button class="qty-ctrl-btn" onclick="chgCartQty(${ci},-1)">－</button><span class="qty-ctrl-num">${c.qty}</span><button class="qty-ctrl-btn" onclick="chgCartQty(${ci},1)">＋</button></div>`;

    el.innerHTML = `<div class="cart-thumb ${p.bg}">${imgSrcHtml}</div><div class="cart-info"><div class="cart-item-name">${p.name}</div><div class="cart-item-price">${priceNote}</div>${cartControlsHtml}</div><div class="cart-del" onclick="rmCartItem(${ci})">🗑</div>`;
    list.appendChild(el);
  });
  document.getElementById('cartSubtotal').textContent = '¥' + total.toLocaleString();
  document.getElementById('cartTotal').textContent = '¥' + total.toLocaleString();
  updateCheckoutBtn();
}
function chgCartQty(ci, d) {
  if (isOrderSubmitting) return;
  cart[ci].qty = Math.max(1, cart[ci].qty + d);
  updateCartUI();
  renderCart();
}
function rmCartItem(ci) {
  if (isOrderSubmitting) return;
  cart.splice(ci, 1);
  updateCartUI();
  renderCart();
}
function updateCheckoutBtn() {
  const btn = document.getElementById('checkoutBtn');
  if (!btn) return;
  const hasUnavailableItems = getUnavailableCartEntries().length > 0;
  btn.disabled = !cart.length || isOrderSubmitting || hasUnavailableItems;
  if (isOrderSubmitting) {
    btn.textContent = '送信中...';
  } else if (hasUnavailableItems) {
    btn.textContent = '売切商品をカートから外してください';
  } else {
    btn.textContent = 'ご注文を確定する';
  }
}
function proceedCheckout() {
  if (isOrderSubmitting) return;
  finalizeOrder('現金払い');
}
async function finalizeOrder(payLabel) {
  if (isOrderSubmitting || !cart.length) return;
  if (!_profile || !_profile.memberId) {
    showToast('先にプロフィールを登録してください');
    switchPage('mypage');
    return;
  }
  const unavailableEntries = getUnavailableCartEntries();
  if (unavailableEntries.length) {
    const names = unavailableEntries.map(function (entry) {
      const product = PRODUCTS[entry.idx];
      return '・' + (product && product.name ? product.name : '不明な商品');
    }).join('\n');
    await showAppAlert('次の商品は現在売切のため購入できません。\n\n' + names + '\n\nカートから削除してからご注文ください。', {
      title: '売切商品があります',
      confirmLabel: 'OK'
    });
    switchPage('cart');
    return;
  }

  const cartSnapshot = cart.map(c => ({ idx: c.idx, qty: c.qty }));
  const total = cartSnapshot.reduce((sum, c) => {
    const prod = PRODUCTS[c.idx];
    return sum + getProductPricing(prod, c.qty).total;
  }, 0);
  // GAS側の getCurrentTime() と同じ形式: M/d HH:mm
  const now = new Date();
  const ts = formatCustomerDateYmd(now);
  const orderId = 'ORD-' + Date.now();
  const order = { id: orderId, items: cartSnapshot, total, payment: payLabel, status: 'pending', time: ts, memberId: _profile.memberId };

  isOrderSubmitting = true;
  updateCheckoutBtn();

  try {
    // GASの handleOrder が期待する payload 構造:
    // { type:'order', customerName, items:[{name,qty,price}], total, payment, orderId, time, memberId }
    const activityProfile = getUserActivityProfilePayload();
    const res = await postToGAS({
      type: 'order',
      customerName: CUSTOMER_NAME || activityProfile.name,
      name: activityProfile.name,
      memberId: _profile.memberId,
      phone: activityProfile.phone,
      birthday: activityProfile.birthday,
      address: activityProfile.address,
      items: order.items.map(c => {
        const prod = PRODUCTS[c.idx];
        const effectivePrice = getProductPricing(prod, c.qty).unitPrice;
        return {
          name: prod.name,
          qty: c.qty,
          price: effectivePrice
        };
      }),
      total: total,
      payment: payLabel,
      orderId: orderId,
      time: ts
    });

    if (!res || (res.status !== 'ok' && res.status !== 'queued')) {
      showToast('注文の送信に失敗しました');
      return;
    }

    if (res.status === 'queued') {
      order.status = 'sync_pending';
    }
    orders.unshift(order);
    cart = [];
    updateCartUI();
    document.getElementById('orderCompleteMsg').innerHTML = res.status === 'queued'
      ? `お支払い：${payLabel}<br><br>通信回復後に注文を送信します。注文内容はこの端末に保持されています。`
      : `お支払い：${payLabel}<br><br>ご来院時にスタッフにお声がけください。`;
    openModal('orderCompleteModal');
  } catch (e) {
    showToast('注文の送信に失敗しました');
  } finally {
    isOrderSubmitting = false;
    updateCheckoutBtn();
  }
}
function finishOrder() { closeModal('orderCompleteModal'); renderOrderHistory(); switchPage('mypage'); }

function setAppDialogButtonVariant(button, variant) {
  if (!button) return;
  button.className = 'btn ' + (variant === 'danger' ? 'danger' : 'primary');
}

function showAppDialog(options) {
  const modal = document.getElementById('appDialogModal');
  const title = document.getElementById('appDialogTitle');
  const message = document.getElementById('appDialogMessage');
  const confirmBtn = document.getElementById('appDialogConfirmBtn');
  const cancelBtn = document.getElementById('appDialogCancelBtn');
  if (!modal || !title || !message || !confirmBtn || !cancelBtn) return Promise.resolve(false);
  if (activeAppDialogResolver) return Promise.resolve(false);

  const settings = options || {};
  const kind = settings.kind === 'confirm' ? 'confirm' : 'alert';
  title.textContent = settings.title || 'ご案内';
  message.textContent = settings.message || '';
  confirmBtn.textContent = settings.confirmLabel || (kind === 'confirm' ? 'OK' : '閉じる');
  setAppDialogButtonVariant(confirmBtn, settings.confirmVariant || 'primary');

  if (kind === 'confirm') {
    cancelBtn.style.display = 'block';
    cancelBtn.textContent = settings.cancelLabel || 'キャンセル';
  } else {
    cancelBtn.style.display = 'none';
    cancelBtn.textContent = 'キャンセル';
  }

  openModal('appDialogModal');
  return new Promise(function (resolve) {
    activeAppDialogResolver = resolve;
  });
}

function resolveAppDialog(result) {
  const resolver = activeAppDialogResolver;
  activeAppDialogResolver = null;
  closeModal('appDialogModal');
  if (resolver) resolver(result);
}

function showAppAlert(message, options) {
  const settings = options || {};
  return showAppDialog({
    kind: 'alert',
    title: settings.title || 'ご案内',
    message: message,
    confirmLabel: settings.confirmLabel || '閉じる',
    confirmVariant: settings.confirmVariant || 'primary'
  });
}

function showAppConfirm(message, options) {
  const settings = options || {};
  return showAppDialog({
    kind: 'confirm',
    title: settings.title || '確認',
    message: message,
    confirmLabel: settings.confirmLabel || 'OK',
    cancelLabel: settings.cancelLabel || 'キャンセル',
    confirmVariant: settings.confirmVariant || 'primary'
  });
}

// ===== 注文履歴 =====
function shouldHideOrderFromHistory(order) {
  if (!order) return true;
  const status = String(order.status || '').trim().toLowerCase();
  return status === 'cancelled' ||
    status === 'キャンセル済' ||
    status === 'キャンセル' ||
    status.indexOf('キャンセル') !== -1;
}

function renderOrderHistoryError(message) {
  const list = document.getElementById('orderHistoryList');
  if (!list) return;
  list.innerHTML = `
        <div style="text-align:center;padding:26px 12px;color:var(--text-light);line-height:1.7">
          <div style="font-size:13px;margin-bottom:12px">${message}</div>
          <button class="btn secondary" id="orderHistoryRetryBtn" onclick="renderOrderHistory()" style="padding:8px 14px">再読み込み</button>
        </div>
      `;
}

function getOrderHistoryStatusMeta(order) {
  const rawStatus = String(order && order.status || '').trim();
  const isCancelled = rawStatus === 'cancelled' || rawStatus === 'キャンセル済' || rawStatus === 'キャンセル';
  const isSyncPending = rawStatus === 'sync_pending';
  return {
    label: isSyncPending ? '送信待ち' : (rawStatus === 'pending' ? '受付中' : (isCancelled ? 'キャンセル済' : '完了')),
    className: isSyncPending ? 's-pending' : (rawStatus === 'pending' ? 's-pending' : (isCancelled ? 's-cancelled' : 's-done')),
    isCancelled: isCancelled,
    isSyncPending: isSyncPending
  };
}

function buildOrderHistoryItemsHtml(order) {
  const items = Array.isArray(order && order.items) ? order.items : [];
  if (!items.length) return '<div class="order-history-item-line">商品情報はありません</div>';
  const sourceProducts = Array.isArray(PRODUCTS) ? PRODUCTS : [];
  return items.map(function (item) {
    const matchedProduct = sourceProducts.find(function (product) {
      return product.id === item.idx;
    });
    const itemName = item.name || (matchedProduct ? matchedProduct.name : '不明な商品');
    return '<div class="order-history-item-line">' + escapeHtml(itemName) + ' ×' + escapeHtml(String(item.qty || 0)) + '</div>';
  }).join('');
}

function buildOrderHistoryItemsSummaryText(order) {
  const items = Array.isArray(order && order.items) ? order.items : [];
  if (!items.length) return '商品情報はありません';
  const sourceProducts = Array.isArray(PRODUCTS) ? PRODUCTS : [];
  return items.map(function (item) {
    const matchedProduct = sourceProducts.find(function (product) {
      return product.id === item.idx;
    });
    const itemName = item.name || (matchedProduct ? matchedProduct.name : '不明な商品');
    return itemName + ' ×' + String(item.qty || 0);
  }).join('、');
}

function buildOrderHistoryActionsHtml(order, statusMeta) {
  const orderId = JSON.stringify(String(order && order.id || ''));
  const isActionLocked = isCancelSubmitting || isReceiptSubmitting;
  const receiptButtonLabel = isReceiptSubmitting && receiptSubmittingOrderId === order.id ? '更新中...' : '受け取りました';
  const actions = [];

  if (String(order && order.status || '') === 'pending') {
    actions.push('<button class="btn danger order-history-action-btn" onclick=\'openCancelModal(' + orderId + ')\' ' + (isActionLocked ? 'disabled' : '') + '>キャンセルする</button>');
  }
  if (!order.checked && !statusMeta.isCancelled && !statusMeta.isSyncPending) {
    actions.push('<button class="btn primary order-history-action-btn order-history-action-btn--receipt" onclick=\'confirmReceipt(' + orderId + ')\' ' + (isActionLocked ? 'disabled' : '') + '>' + escapeHtml(receiptButtonLabel) + '</button>');
  }
  if (order.checked) {
    actions.push('<div class="order-history-action-note">受取完了</div>');
  } else if (statusMeta.isSyncPending) {
    actions.push('<div class="order-history-action-note">送信待ち</div>');
  }

  return actions.join('');
}

async function renderOrderHistory() {
  const list = document.getElementById('orderHistoryList');
  if (!_profile) { list.innerHTML = '<div style="text-align:center;font-size:13px;color:var(--text-light);padding:26px 0">プロフィールを登録すると履歴が表示されます</div>'; return; }

  const previousOrders = Array.isArray(orders) ? orders.slice() : [];
  list.innerHTML = '<div style="text-align:center;padding:26px 0"><span class="loading-spinner"></span> 読み込み中...</div>';

  try {
    const res = await withTimeout(getFromGAS('getCustomerOrders', { memberId: _profile.memberId }), 8000);
    if (res && res.status === 'ok') {
      orders = (Array.isArray(res.orders) ? res.orders : []).filter(function (order) {
        return !shouldHideOrderFromHistory(order);
      });
      renderOrderHistoryUI();
      return;
    }

    orders = previousOrders;
    const hasCachedOrders = orders.some(function (order) {
      return !shouldHideOrderFromHistory(order);
    });
    if (hasCachedOrders) {
      showToast('注文履歴の更新に失敗しました');
      renderOrderHistoryUI();
      return;
    }

    renderOrderHistoryError('注文履歴の取得に失敗しました。通信状況をご確認ください。');
  } catch (error) {
    console.error('renderOrderHistory error:', error);
    orders = previousOrders;
    const hasCachedOrders = orders.some(function (order) {
      return !shouldHideOrderFromHistory(order);
    });
    if (hasCachedOrders) {
      showToast('注文履歴の表示に失敗したため、保存済みデータを表示します');
      try {
        renderOrderHistoryUI();
      } catch (uiError) {
        console.error('renderOrderHistoryUI fallback error:', uiError);
        renderOrderHistoryError('注文履歴の表示に失敗しました。再読み込みしてください。');
      }
      return;
    }
    renderOrderHistoryError('注文履歴の表示に失敗しました。再読み込みしてください。');
  }
}

function renderOrderHistoryUI() {
  const list = document.getElementById('orderHistoryList');
  if (!list) return;
  if (!_profile) {
    list.innerHTML = '<div style="text-align:center;font-size:13px;color:var(--text-light);padding:26px 0">プロフィールを登録すると履歴が表示されます</div>';
    return;
  }
  const visibleOrders = orders.filter(function (order) {
    return !shouldHideOrderFromHistory(order);
  });

  if (!visibleOrders.length) {
    list.innerHTML = '<div style="text-align:center;font-size:13px;color:var(--text-light);padding:26px 0">注文履歴はありません</div>';
    return;
  }
  list.innerHTML = '';
  visibleOrders.forEach(function (order) {
    const statusMeta = getOrderHistoryStatusMeta(order);
    const orderDate = formatCustomerDateYmd(order.time) || '---';
    const paymentLabel = String(order.payment || '').trim() || '---';
    const isActionLocked = isCancelSubmitting || isReceiptSubmitting;
    const receiptButtonLabel = isReceiptSubmitting && receiptSubmittingOrderId === order.id ? '更新中...' : '受け取りました';
    const itemsSummary = buildOrderHistoryItemsSummaryText(order);
    const card = document.createElement('div');
    card.className = 'order-history-item';
    card.innerHTML = `
      <div style="display:flex;justify-content:space-between;align-items:flex-start">
        <div>
          <span class="status-chip ${statusMeta.className}">${escapeHtml(statusMeta.label)}</span>
          <span style="font-size:10px;color:var(--text-light);margin-left:8px">${escapeHtml(orderDate)}</span>
        </div>
      </div>
      <div style="font-size:12px;color:var(--text-dark);margin:8px 0;line-height:1.5">${escapeHtml(itemsSummary)}</div>
      <div style="display:flex;justify-content:space-between;align-items:center;margin-top:5px">
        <span style="font-size:11px;color:var(--text-light)">${escapeHtml(paymentLabel)}</span>
        <span style="font-size:14px;font-weight:700;color:var(--brown)">¥${Number(order.total || 0).toLocaleString()}</span>
      </div>
      <div style="margin-top:8px; display:flex; gap:8px;">
        ${String(order.status || '') === 'pending' ? `<button class="btn danger" style="flex:1;padding:8px" onclick="openCancelModal('${escapeHtml(String(order.id || ''))}')" ${isActionLocked ? 'disabled' : ''}>キャンセルする</button>` : ''}
        ${(!order.checked && !statusMeta.isCancelled && !statusMeta.isSyncPending) ? `<button class="btn primary" style="flex:1;padding:8px;background:var(--sage)" onclick="confirmReceipt('${escapeHtml(String(order.id || ''))}')" ${isActionLocked ? 'disabled' : ''}>${escapeHtml(receiptButtonLabel)}</button>` : ''}
        ${order.checked ? `<div style="flex:1;padding:8px;background:#f0f0f0;color:#888;text-align:center;border-radius:8px;font-size:12px;font-weight:bold;">受取完了</div>` : ''}
      </div>
    `;
    list.appendChild(card);
  });
}

async function confirmReceipt(orderId) {
  if (isReceiptSubmitting) return;
  const targetOrder = orders.find(function (order) { return order.id === orderId; });
  if (!targetOrder || shouldHideOrderFromHistory(targetOrder)) return;
  const confirmed = await showAppConfirm('商品を受け取りましたか？\nステータスを受取済に更新します。', {
    title: '受取報告',
    confirmLabel: '受取済にする',
    cancelLabel: '戻る',
    confirmVariant: 'primary'
  });
  if (!confirmed) return;

  isReceiptSubmitting = true;
  receiptSubmittingOrderId = orderId;
  renderOrderHistoryUI();
  showToast('更新中...');
  try {
    const res = await postToGAS({ type: 'confirmReceipt', orderId: orderId });
    if (res && res.status === 'ok') {
      showToast('受取を報告しました🌿');
      orders = orders.filter(o => o.id !== orderId);
    } else {
      showToast('更新に失敗しました');
    }
  } finally {
    isReceiptSubmitting = false;
    receiptSubmittingOrderId = null;
    renderOrderHistoryUI();
  }
}

function updateCancelModalState() {
  const confirmBtn = document.getElementById('cancelConfirmBtn');
  const backBtn = document.getElementById('cancelBackBtn');
  const isBusy = isCancelSubmitting || isReceiptSubmitting;
  if (confirmBtn) {
    confirmBtn.disabled = isBusy;
    confirmBtn.textContent = isCancelSubmitting ? 'キャンセル中...' : 'キャンセルする';
  }
  if (backBtn) backBtn.disabled = isCancelSubmitting;
}
function openCancelModal(id) {
  if (isCancelSubmitting || isReceiptSubmitting) return;
  cancelOrderId = id;
  updateCancelModalState();
  openModal('cancelModal');
}
async function confirmCancel() {
  if (isCancelSubmitting || isReceiptSubmitting || !cancelOrderId) return;

  const targetOrderId = cancelOrderId;
  const targetOrder = orders.find(o => o.id === targetOrderId);
  if (!targetOrder) {
    cancelOrderId = null;
    closeModal('cancelModal');
    return;
  }

  isCancelSubmitting = true;
  updateCancelModalState();
  showToast('キャンセル処理中...');

  try {
    const res = await postToGAS({ type: 'cancel', orderId: targetOrder.id });
    if (res && res.status === 'ok') {
      orders = orders.filter(o => o.id !== targetOrderId);
      showToast('キャンセルしました');
      await renderOrderHistory();
    } else {
      showToast('キャンセルの送信に失敗しました');
    }
  } finally {
    isCancelSubmitting = false;
    cancelOrderId = null;
    updateCancelModalState();
    closeModal('cancelModal');
    if (!document.getElementById('cancelModal').classList.contains('open')) {
      renderOrderHistoryUI();
    }
  }
}

// ===== モーダル / ページ / トースト =====
function openModal(id) { document.getElementById(id).classList.add('open'); }
function closeModal(id, e) { if (e && e.target !== document.getElementById(id)) return; document.getElementById(id).classList.remove('open'); }
function switchPage(name) {
  if (name === 'blog') {
    const hash = blogItems.map(function (i) {
      return [i.updatedAt || '', i.date || '', i.title || '', i.body || ''].join('_');
    }).join('|');
    localStorage.setItem('last_seen_blog_hash', hash);
    document.getElementById('badge-blog').style.display = 'none';
  }
  if (name === 'calendar') {
    const hash = calendarData.map(function (i) {
      return [i.updatedAt || '', i.date || '', i.title || '', i.desc || ''].join('_');
    }).join('|');
    localStorage.setItem('last_seen_calendar_hash', hash);
    document.getElementById('badge-calendar').style.display = 'none';
  }
  if (name === 'notices') {
    // 拡声器ページを開いた山時点で統合ハッシュを保存 → バッジを溈ませる
    localStorage.setItem('last_seen_notices_hash', computeNoticeListHash());
    document.getElementById('badge-notices').style.display = 'none';
    if (isDataLoaded) {
      const noticeList = document.getElementById('noticeList');
      if (noticeList) {
        noticeList.innerHTML = '<div style="text-align:center; padding:40px 20px; color:var(--text-mid);">最新のお知らせ一覧を確認中...</div>';
      }
      refreshNoticeFeed().catch(function (e) {
        console.error('notice feed refresh error:', e);
      }).finally(function () {
        renderPushNotices();
      });
    } else {
      renderPushNotices();
    }
  }
  if (name === 'home') {
    updateNavBadges();
  }

  document.querySelectorAll('.page').forEach(p => p.classList.remove('active'));
  document.querySelectorAll('.nav-btn').forEach(b => b.classList.remove('active'));
  document.getElementById('page-' + name).classList.add('active');
  const nav = document.getElementById('nav-' + name);
  if (nav) nav.classList.add('active');
  window.scrollTo({ top: 0, behavior: 'smooth' });
  if (name === 'cart') renderCart();
  if (name === 'mypage') {
    renderOrderHistory();
    renderSurveys();
    renderFavoriteList();
    renderUserDevices();
    renderRetryQueueStatus();
    renderAccessibilitySettings();
    renderCurrentDeviceGuidance();
    loadUserDevices().catch(function (error) {
      console.error('loadUserDevices switchPage error:', error);
    });
    if (typeof syncNativePushStatus === 'function') syncNativePushStatus();
  }
  if (name === 'survey') {
    renderSurveys();
  }
  if (name === 'blog') renderDividedBlogList();
  if (name === 'shop') {
    localStorage.setItem('last_seen_product_hash', computeProductListHash());
    var sb = document.getElementById('badge-shop');
    if (sb) sb.style.display = 'none';
  }
  if (name === 'calendar') {
    renderCalendar();
  }
  if (name === 'menu-list') {
    loadMenus();
  }
}

const PUSH_ENABLED_STORAGE_KEY = 'push_enabled';
const NATIVE_PUSH_PLAYER_ID_STORAGE_KEY = 'mayumi_native_push_player_id';
const NATIVE_PUSH_TOKEN_STORAGE_KEY = 'mayumi_native_push_token';
const ONE_SIGNAL_APP_SCOPE_KEY = 'app_scope';
const ONE_SIGNAL_APP_SCOPE_VALUE = 'mayumi_josanin_app';

function getStoredPushPreference() {
  return localStorage.getItem(PUSH_ENABLED_STORAGE_KEY);
}

function isPushEnabled() {
  return getStoredPushPreference() === 'true';
}

function getStoredNativePushPlayerId() {
  return localStorage.getItem(NATIVE_PUSH_PLAYER_ID_STORAGE_KEY) || '';
}

function setStoredNativePushPlayerId(playerId) {
  if (playerId) localStorage.setItem(NATIVE_PUSH_PLAYER_ID_STORAGE_KEY, playerId);
  else localStorage.removeItem(NATIVE_PUSH_PLAYER_ID_STORAGE_KEY);
}

function getStoredNativePushToken() {
  return localStorage.getItem(NATIVE_PUSH_TOKEN_STORAGE_KEY) || '';
}

function setStoredNativePushToken(token) {
  if (token) localStorage.setItem(NATIVE_PUSH_TOKEN_STORAGE_KEY, token);
  else localStorage.removeItem(NATIVE_PUSH_TOKEN_STORAGE_KEY);
}

function getCurrentPushSubscriptionValue(enabled) {
  if (!enabled) return false;
  return getStoredNativePushPlayerId() || getStoredNativePushToken() || true;
}

function getOneSignalPushSubscription(oneSignal) {
  if (!oneSignal || !oneSignal.User || !oneSignal.User.PushSubscription) return null;
  return oneSignal.User.PushSubscription;
}

async function getOneSignalPermissionState(oneSignal) {
  if (!oneSignal || !oneSignal.Notifications) return false;
  try {
    const permission = oneSignal.Notifications.permission;
    if (permission && typeof permission.then === 'function') {
      return !!(await permission);
    }
    return !!permission;
  } catch (e) {
    console.error('OneSignal permission read error:', e);
    return false;
  }
}

function getOneSignalSubscriptionValue(oneSignal) {
  const sub = getOneSignalPushSubscription(oneSignal);
  if (!sub) return true;
  return sub.id || sub.token || true;
}

async function ensureOneSignalAppScope(oneSignal) {
  if (!oneSignal || !oneSignal.User || typeof oneSignal.User.addTag !== 'function') return;
  try {
    await oneSignal.User.addTag(ONE_SIGNAL_APP_SCOPE_KEY, ONE_SIGNAL_APP_SCOPE_VALUE);
  } catch (e) {
    console.error('OneSignal app scope tag error:', e);
  }
  // 会員番号の目印（院長 2026-12-14）。サーバーが「この方だけ」に送るときの宛先になる
  // （誕生月・特典の期限・絞り込みの通知）。会員の記録の「通知の届け先」には端末の番号が入らず
  // true になっている方がほとんどで、1人ずつの通知が届いていなかった。開くたびに付け直す（別の方に替わっても正しくなる）
  try {
    const memberId = (typeof _profile !== 'undefined' && _profile && _profile.memberId) ? String(_profile.memberId) : '';
    if (memberId) await oneSignal.User.addTag('mayumi_member_id', memberId);
  } catch (e) {
    console.error('OneSignal member tag error:', e);
  }
}

async function syncWebPushState(options) {
  const opts = options || {};
  const OS = opts.oneSignal || window.OneSignalRef;
  const sub = getOneSignalPushSubscription(OS);
  if (!OS || !OS.Notifications || !sub) return false;
  await ensureOneSignalAppScope(OS);

  const permissionGranted = await getOneSignalPermissionState(OS);
  if (!permissionGranted) {
    await applyPushEnabledState(false, { syncProfile: opts.syncProfile === true });
    return false;
  }

  try {
    if (opts.targetEnabled === false && sub.optedIn && typeof sub.optOut === 'function') {
      await sub.optOut();
    } else if (opts.targetEnabled === true && !sub.optedIn && typeof sub.optIn === 'function') {
      await sub.optIn();
    } else if (opts.reconcile !== false) {
      const savedPreference = getStoredPushPreference();
      if (savedPreference === 'false' && sub.optedIn && typeof sub.optOut === 'function') {
        await sub.optOut();
      } else if (savedPreference === 'true' && !sub.optedIn && typeof sub.optIn === 'function') {
        await sub.optIn();
      }
    }
  } catch (e) {
    console.error('OneSignal push sync error:', e);
  }

  const enabled = !!sub.optedIn;
  await applyPushEnabledState(enabled, {
    syncProfile: opts.syncProfile === true,
    subscriptionValue: enabled ? getOneSignalSubscriptionValue(OS) : false
  });
  return enabled;
}

async function syncPushPreferenceToProfile(enabled, subscriptionValue) {
  if (!_profile || !_profile.memberId) return;
  try {
    await postToGAS({
      type: 'updateUser',
      memberId: _profile.memberId,
      pushSubscription: enabled ? (subscriptionValue !== undefined ? subscriptionValue : getCurrentPushSubscriptionValue(true)) : false
    });
  } catch (e) {
    console.log('syncPushPreferenceToProfile error:', e);
  }
}

async function applyPushEnabledState(enabled, options) {
  const nextEnabled = enabled === true;
  const opts = options || {};

  localStorage.setItem(PUSH_ENABLED_STORAGE_KEY, nextEnabled ? 'true' : 'false');
  if (opts.clearNativePlayerId) setStoredNativePushPlayerId('');
  if (opts.clearNativeToken) setStoredNativePushToken('');
  updatePushUI(nextEnabled ? 'on' : 'off');

  if (opts.syncProfile !== false) {
    await syncPushPreferenceToProfile(nextEnabled, opts.subscriptionValue);
  }
  if (_profile && _profile.memberId) {
    syncCurrentDeviceSession({ silent: true }).catch(function (error) {
      console.error('syncCurrentDeviceSession after push setting error:', error);
    });
  }
}

// 起動時にlocalStorageから通知ボタンの状態を即座に復元
(function () {
  var saved = getStoredPushPreference();
  if (saved === 'true') updatePushUI('on');
})();

// ===== 初期化処理 (以前の定義は削除し、後半の定義に統一) =====

function updatePushUI(state) {
  const btn = document.getElementById('push-btn');
  if (!btn) return;
  if (state === 'on') {
    btn.textContent = '通知オン 🔔（タップでオフ）';
    btn.classList.add('secondary');
    btn.classList.remove('primary');
  } else {
    btn.textContent = '通知オフ（タップでオン）';
    btn.classList.add('primary');
    btn.classList.remove('secondary');
  }
  btn.disabled = false;
}

function updatePasscodeLoginUI() {
  // マイページのパスコード設定は廃止したので、更新する表示が無い。
}



// 更新バッジの制御
function updateNavBadges() {
  if (!isDataLoaded) return; // 初回ロード完了までバッジ更新をスキップ
  let totalCount = 0;
  const currentPage = document.querySelector('.page.active')?.id;

  // 拡声器（お知らせ全体）の未読チェック
  // ブログ / カレンダー / 商品 / Pushのどれかで変更があればドットを表示
  const noticeBadge = document.getElementById('badge-notices');
  if (noticeBadge) {
    const currentNoticeHash = computeNoticeListHash();
    const lastSeenNoticeHash = localStorage.getItem('last_seen_notices_hash') || '';
    if (lastSeenNoticeHash && currentNoticeHash !== lastSeenNoticeHash && currentPage !== 'page-notices') {
      noticeBadge.style.display = 'block';
      totalCount++;
    } else {
      noticeBadge.style.display = 'none';
      if (currentPage === 'page-notices' || !lastSeenNoticeHash) {
        localStorage.setItem('last_seen_notices_hash', currentNoticeHash);
      }
    }
  }

  // ブログの更新チェック
  const blogBadge = document.getElementById('badge-blog');
  if (blogBadge && blogItems && blogItems.length > 0) {
    const lastSeenHash = localStorage.getItem('last_seen_blog_hash');
    const currentHash = blogItems.map(function (i) {
      return [i.updatedAt || '', i.date || '', i.title || '', i.body || ''].join('_');
    }).join('|');
    if (lastSeenHash && lastSeenHash !== currentHash && currentPage !== 'page-blog') {
      blogBadge.style.display = 'block';
      totalCount++;
    } else {
      blogBadge.style.display = 'none';
      if (currentPage === 'page-blog' || !lastSeenHash) {
        localStorage.setItem('last_seen_blog_hash', currentHash);
      }
    }
  }

  // カレンダーの更新チェック
  const calBadge = document.getElementById('badge-calendar');
  if (calBadge && calendarData && calendarData.length > 0) {
    const lastSeenHash = localStorage.getItem('last_seen_calendar_hash');
    const currentHash = calendarData.map(function (i) {
      return [i.updatedAt || '', i.date || '', i.title || '', i.desc || ''].join('_');
    }).join('|');
    if (lastSeenHash && lastSeenHash !== currentHash && currentPage !== 'page-calendar') {
      calBadge.style.display = 'block';
      totalCount++;
    } else {
      calBadge.style.display = 'none';
      if (currentPage === 'page-calendar' || !lastSeenHash) {
        localStorage.setItem('last_seen_calendar_hash', currentHash);
      }
    }
  }

  // ショップ商品の更新チェック
  const shopBadge = document.getElementById('badge-shop');
  if (shopBadge && PRODUCTS && PRODUCTS.length > 0) {
    const lastSeenHash = localStorage.getItem('last_seen_product_hash');
    const currentHash = computeProductListHash();
    if (lastSeenHash && lastSeenHash !== currentHash && currentPage !== 'page-shop') {
      shopBadge.style.display = 'block';
      totalCount++;
    } else {
      shopBadge.style.display = 'none';
      if (currentPage === 'page-shop' || !lastSeenHash) {
        localStorage.setItem('last_seen_product_hash', currentHash);
      }
    }
  }

  // App Badge API (ホーム画面のアイコン通知数)
  if ('setAppBadge' in navigator) {
    if (totalCount > 0) {
      navigator.setAppBadge(totalCount).catch(function (err) { console.log('Badge error:', err); });
    } else {
      navigator.clearAppBadge().catch(function (err) { console.log('Badge error:', err); });
    }
  }

  // Push UIの初期状態回復
  if (isPushEnabled()) {
    updatePushUI('on');
  }
}

function showToast(msg) {
  const t = document.getElementById('toast');
  t.textContent = msg;
  t.classList.add('show');
  setTimeout(() => t.classList.remove('show'), 2300);
}

function escapeHtml(text) {
  return String(text || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

function escapeRegExp(text) {
  return String(text || '').replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

function markManagedTextFormatTokens(text) {
  return String(text || '')
    .replace(/<\s*(strong|b)\s*>/gi, '[[FMT_B_OPEN]]')
    .replace(/<\s*\/\s*(strong|b)\s*>/gi, '[[FMT_B_CLOSE]]')
    .replace(/<\s*u\s*>/gi, '[[FMT_U_OPEN]]')
    .replace(/<\s*\/\s*u\s*>/gi, '[[FMT_U_CLOSE]]');
}

function restoreManagedTextFormatTokens(text) {
  return String(text || '')
    .replace(/\[\[FMT_B_OPEN\]\]/g, '<strong>')
    .replace(/\[\[FMT_B_CLOSE\]\]/g, '</strong>')
    .replace(/\[\[FMT_U_OPEN\]\]/g, '<u>')
    .replace(/\[\[FMT_U_CLOSE\]\]/g, '</u>');
}

function renderManagedTextHtml(text, options) {
  const opts = options || {};
  let normalized = String(text || '').replace(/\r\n?/g, '\n');
  const inlineImages = [];

  if (opts.stripInlineImages) {
    normalized = normalized.replace(/(^|\n)\s*📷\s*https?:\/\/\S+/g, '$1');
  } else {
    normalized = normalized.replace(/(^|\n)\s*📷\s*(https?:\/\/\S+)/g, function (match, prefix, url) {
      const imageUrl = getContentDisplayImageUrl(url);
      if (!imageUrl) return prefix || '';
      const token = `[[FMT_IMG_${inlineImages.length}]]`;
      inlineImages.push({ token: token, url: imageUrl });
      return (prefix || '') + token;
    });
  }

  normalized = markManagedTextFormatTokens(normalized);
  let safe = restoreManagedTextFormatTokens(escapeHtml(normalized));
  if (opts.preserveLineBreaks !== false) {
    safe = safe.replace(/\n/g, '<br>');
  }

  const inlineImageClass = escapeHtml(String(opts.inlineImageClass || 'blog-inline-image'));
  const inlineImageAlt = String(opts.inlineImageAlt || '画像');
  inlineImages.forEach(function (item, index) {
    safe = safe.replace(
      new RegExp(escapeRegExp(item.token), 'g'),
      `<img src="${escapeHtml(item.url)}" class="${inlineImageClass}" alt="${escapeHtml(inlineImageAlt + ' ' + (index + 1))}">`
    );
  });

  return safe;
}

function normalizeSupportText(text) {
  return String(text || '')
    .toLowerCase()
    .normalize('NFKC')
    .replace(/[！!？?。、,.・/／\\|｜()\[\]{}（）「」『』【】<>＜＞:：;；"'`´~〜\-_=+*&^%$#@]/g, '')
    .replace(/\s+/g, '');
}

function getSupportKeywordList(item) {
  return String((item && item.keywords) || '')
    .split(/[\n,、，\/\s]+/)
    .map(function (part) { return part.trim(); })
    .filter(Boolean);
}

function scoreSupportFaq(messageNorm, item) {
  if (!messageNorm || !item) return 0;

  let score = 0;
  let keywordHits = 0;
  const questionNorm = normalizeSupportText(item.question);
  const categoryNorm = normalizeSupportText(item.category);

  if (questionNorm) {
    if (messageNorm === questionNorm) score += 40;
    if (questionNorm.length >= 8 && messageNorm.indexOf(questionNorm) !== -1) score += 18;
    if (messageNorm.length >= 8 && questionNorm.length >= 8 && questionNorm.indexOf(messageNorm) !== -1) score += 10;
  }
  if (categoryNorm && messageNorm.indexOf(categoryNorm) !== -1) {
    score += 3;
  }

  getSupportKeywordList(item).forEach(function (keyword) {
    const norm = normalizeSupportText(keyword);
    if (!norm) return;
    if (messageNorm.indexOf(norm) !== -1) {
      keywordHits += 1;
      score += norm.length >= 4 ? 6 : 3;
    }
  });

  if (keywordHits >= 2) score += keywordHits * 2;
  return score;
}

function getSupportFaqSource() {
  return supportFaqItems.length ? supportFaqItems : SUPPORT_FAQ_FALLBACK;
}

function getCombinedSupportKnowledge() {
  return getSupportFaqSource().concat(SUPPORT_APP_GUIDE);
}

function getDefaultSupportQuestions(limit) {
  return Array.from(new Set(
    getCombinedSupportKnowledge()
      .map(function (item) { return item.question; })
      .filter(Boolean)
  )).slice(0, limit || 4);
}

function isLikelyAppSupportQuestion(messageNorm) {
  return SUPPORT_APP_KEYWORDS.some(function (keyword) {
    return messageNorm.indexOf(normalizeSupportText(keyword)) !== -1;
  });
}

function hasSupportKeyword(messageNorm, keyword) {
  const keywordNorm = normalizeSupportText(keyword);
  return !!keywordNorm && messageNorm.indexOf(keywordNorm) !== -1;
}

function hasAnySupportKeyword(messageNorm, keywords) {
  return (keywords || []).some(function (keyword) {
    return hasSupportKeyword(messageNorm, keyword);
  });
}

function hasAllSupportKeywordGroups(messageNorm, keywordGroups) {
  return (keywordGroups || []).every(function (group) {
    return hasAnySupportKeyword(messageNorm, group);
  });
}

function isSupportBlogArchiveQuestion(messageNorm) {
  return hasAnySupportKeyword(messageNorm, ['ブログ']) &&
    hasAnySupportKeyword(messageNorm, ['過去', '履歴', '一覧', '記事', '以前', 'バックナンバー']);
}

function isSupportOrderHistoryQuestion(messageNorm) {
  return hasAnySupportKeyword(messageNorm, ['注文履歴']) ||
    (hasAnySupportKeyword(messageNorm, ['注文', '購入', 'ショップ', '受取', '受け取り']) &&
      hasAnySupportKeyword(messageNorm, ['履歴', '状況', '状態', '受付中', '完了', 'キャンセル']));
}

function getMergedSupportSuggestions(preferred) {
  const merged = [];
  (preferred || []).forEach(function (question) {
    if (question && merged.indexOf(question) === -1) merged.push(question);
  });
  getDefaultSupportQuestions(6).forEach(function (question) {
    if (question && merged.indexOf(question) === -1) merged.push(question);
  });
  return merged.slice(0, 4);
}

function buildSupportText(answer) {
  if (Array.isArray(answer)) {
    return answer.filter(Boolean).join('\n');
  }
  return String(answer || '');
}

function buildSupportReply(answer, suggestions, matched, topic) {
  return {
    matched: matched !== false,
    answer: buildSupportText(answer),
    suggestions: getMergedSupportSuggestions(suggestions),
    topic: topic || ''
  };
}

function getSupportIntent(messageNorm) {
  if (hasAnySupportKeyword(messageNorm, ['できない', '使えない', '表示されない', '出ない', '開けない', '届かない', '読めない', '失敗', 'エラー', '不具合', '重い', '遅い', 'フリーズ', '消えない'])) {
    return 'trouble';
  }
  if (hasAnySupportKeyword(messageNorm, ['今', '現在', 'いま', '状況', '状態', '確認', '残り', '何個', 'いくつ', '何枚', '登録済', '未登録'])) {
    return 'status';
  }
  if (hasAnySupportKeyword(messageNorm, ['どこ', 'どこで', 'どこから', '場所', '開き方', '表示場所'])) {
    return 'where';
  }
  if (hasAnySupportKeyword(messageNorm, ['できる', 'できますか', '可能', '使える', '対応'])) {
    return 'can';
  }
  if (hasAnySupportKeyword(messageNorm, ['とは', '何', '意味'])) {
    return 'what';
  }
  return 'how';
}

function detectSupportTopic(messageNorm) {
  if (!messageNorm) return '';
  if (hasAnySupportKeyword(messageNorm, ['アップデートが必要', 'アップデート', '更新', '最新版', 'バージョン'])) return 'update';
  if (hasAnySupportKeyword(messageNorm, ['予約', 'よやく', 'アポイント'])) return 'reservation';
  if (hasAnySupportKeyword(messageNorm, ['注文履歴', '受け取りました', '受取報告', '受取完了']) || isSupportOrderHistoryQuestion(messageNorm)) return 'order-history';
  if (hasAnySupportKeyword(messageNorm, ['カート', '買い物かご'])) return 'cart';
  if (hasAnySupportKeyword(messageNorm, ['ショップ', '商品', '注文', '購入', '支払い', '現金'])) return 'shop';
  if (hasAnySupportKeyword(messageNorm, ['特典', 'プレゼント', '期限', 'チケット'])) return 'reward';
  if (hasAnySupportKeyword(messageNorm, ['スタンプ', 'qr', 'qrコード', 'qrcode', 'カメラ', '新しいカード', '枚目'])) return 'stamp';
  if (hasAnySupportKeyword(messageNorm, ['通知', 'push', 'プッシュ'])) return 'notification';
  if (hasAnySupportKeyword(messageNorm, ['プロフィール', '会員id', 'memberid', '会員番号', 'アイコン', 'アバター', 'バナー', '画像'])) return 'profile';
  if (hasAnySupportKeyword(messageNorm, ['メニュー', '施術'])) return 'menu';
  if (hasAnySupportKeyword(messageNorm, ['カレンダー', 'イベント', '予定', '日程'])) return 'calendar';
  if (hasAnySupportKeyword(messageNorm, ['news', 'ニュース', 'お知らせ', 'ブログ', 'お知らせ一覧', '通知一覧', '📢', '新着', 'つぶやき', 'まゆみのつぶやき'])) return 'news';
  if (hasAnySupportKeyword(messageNorm, ['line', 'ライン', 'instagram', 'facebook', 'ホームページ', '公式サイト', 'sns', '問い合わせ', 'お問い合わせ'])) return 'links';
  if (hasAnySupportKeyword(messageNorm, ['チャット', 'サポート', 'ボット', '相談'])) return 'support-chat';
  if (hasAnySupportKeyword(messageNorm, ['ホーム', 'トップ'])) return 'home';
  if (hasAnySupportKeyword(messageNorm, ['アプリ', '使い方', 'できること', '機能'])) return 'app-overview';
  return '';
}

function isSupportFollowUpQuestion(messageNorm) {
  if (!messageNorm) return false;
  if (detectSupportTopic(messageNorm)) return false;
  return hasAnySupportKeyword(messageNorm, ['それ', 'その', 'さっき', '前の', '今の', 'この機能', 'この画面', 'どこ', 'どこから', '方法', 'やり方', '見方', '開き方', 'できますか', 'できる', '確認', '変更', '解除', 'オン', 'オフ', 'どうやって']);
}

function resolveSupportTopic(messageNorm) {
  const explicitTopic = detectSupportTopic(messageNorm);
  if (explicitTopic) return explicitTopic;
  if (isSupportFollowUpQuestion(messageNorm) && lastSupportTopic) {
    return lastSupportTopic;
  }
  return '';
}

function buildFeatureSupportReply(topic, answer, suggestions) {
  return buildSupportReply(answer, suggestions, true, topic);
}

function getFeatureSupportReply(messageNorm) {
  const topic = resolveSupportTopic(messageNorm);
  if (!topic) return null;
  const intent = getSupportIntent(messageNorm);

  if (topic === 'update') {
    if (hasAnySupportKeyword(messageNorm, ['アップデートが必要', 'ストア'])) {
      return buildFeatureSupportReply(
        topic,
        [
          '「アップデートが必要です」と表示された場合は、案内の「アップデートする」を押してください。',
          'App Store が開いたらアプリ本体を更新し、更新後にアプリを開き直してください。',
          '通常の商品・お知らせ更新は画面上部の🔄ボタンで反映できますが、必須更新表示が出た場合はアプリ更新が必要です。'
        ],
        ['最新情報への更新方法を知りたい', '通知をオンにする方法を知りたい']
      );
    }
    if (intent === 'trouble') {
      return buildFeatureSupportReply(
        topic,
        [
          '更新で変わらない場合は、まず画面上部の🔄ボタンで最新情報を再取得してください。',
          'それでも「アップデートが必要です」と表示される場合は、受付にて配布されている最新版のインストール方法をご確認ください。',
          '商品・お知らせ・カレンダーなどの最新情報は🔄ボタン、アプリそのものの更新は院内の案内に従う、と覚えていただくと分かりやすいです。'
        ],
        ['最新情報への更新方法を知りたい', 'アプリのアップデート方法は？']
      );
    }
    return buildFeatureSupportReply(
      topic,
      [
        '更新には2種類あります。',
        '1. 商品・お知らせ・カレンダーなどの最新情報は、画面上部の🔄ボタンで再取得でき、その場で最新状態に反映されます。',
        '2. 「アップデートが必要です」と大きく表示された場合は、当院から案内されている方法で最新版を入れ直してください。',
        '通常の情報更新（🔄ボタン）は再インストール不要です。'
      ],
      ['最新情報への更新方法を知りたい', 'アプリのアップデート方法は？']
    );
  }

  if (topic === 'reservation') {
    return buildFeatureSupportReply(
      topic,
      hasAnySupportKeyword(messageNorm, ['変更', 'キャンセル', '取り消し'])
        ? [
          '現在、アプリから予約の変更やキャンセルはできません。',
          '予約変更・キャンセル・個別相談は、公式LINEからご連絡ください。',
          '公式LINEはホーム画面またはマイページの「公式サイト・SNS」から開けます。'
        ]
        : [
          '現在、アプリから直接予約する機能はありません。',
          'ご予約や個別相談は公式LINEをご利用ください。',
          'ホーム画面またはマイページの「公式サイト・SNS」から公式LINEを開けます。'
        ],
      ['公式LINEやSNSの開き方を知りたい', 'メニュー一覧の見方を知りたい']
    );
  }

  if (topic === 'profile') {
    if (hasAnySupportKeyword(messageNorm, ['アイコン', 'アバター', 'バナー', '画像', '写真'])) {
      return buildFeatureSupportReply(
        topic,
        [
          'プロフィール画像の変更方法です。',
          '1. マイページの「✏️ プロフィールを編集」を開きます。',
          '2. アイコン画像またはバナー画像の変更ボタンから画像を選びます。',
          '3. 保存すると、マイページやホーム画面の表示に反映されます。'
        ],
        ['プロフィールの変更方法を知りたい', 'ホーム画面の見方を知りたい']
      );
    }
    if (intent === 'status') {
      return buildFeatureSupportReply(
        topic,
        _profile
          ? [
            `プロフィールは登録済みです。お名前は${_profile.name || '未設定'}、会員IDは${_profile.memberId || '未発行'}です。`,
            '変更したい場合はマイページの「プロフィールを編集」から更新できます。'
          ]
          : [
            '現在プロフィールは未登録です。',
            '初回起動時の案内、またはマイページの「プロフィールを編集」から登録してください。'
          ],
        ['プロフィールの登録方法を知りたい', 'プロフィールの変更方法を知りたい']
      );
    }
    return buildFeatureSupportReply(
      topic,
      _profile
        ? [
          'プロフィールの変更方法です。',
          '1. マイページを開きます。',
          '2. 「✏️ プロフィールを編集」を押します。',
          '3. お名前、電話番号、生年月日、住所、画像を変更して保存します。'
        ]
        : [
          'プロフィールの登録方法です。',
          '1. 初回起動時は「はじめて登録する方はこちら」を選びます。',
          '2. お名前、電話番号、生年月日、住所を入力して保存します。',
          '3. 以前登録したことがある方は、新しく登録せず、入口の画面の「ログイン」からお入りください。'
        ],
      ['プロフィールの登録方法を知りたい', 'プロフィールの変更方法を知りたい']
    );
  }

  if (topic === 'notification') {
    if (intent === 'trouble') {
      return buildFeatureSupportReply(
        topic,
        [
          '通知が届かない場合は、次を確認してください。',
          '1. マイページの通知設定がオンになっているか。',
          '2. iPhone やブラウザの設定で通知が許可されているか。',
          '3. インターネット接続が安定しているか。',
          isPushEnabled() ? '現在この端末のアプリ内設定はオンです。端末側の通知許可もご確認ください。' : '現在この端末のアプリ内設定はオフです。まずアプリ内でオンにしてください。'
        ],
        ['通知のオンオフ方法を知りたい', '最新のお知らせの見方を知りたい']
      );
    }
    return buildFeatureSupportReply(
      topic,
      hasAnySupportKeyword(messageNorm, ['オフ', '解除'])
        ? [
          '通知はオフにもできます。',
          'マイページの「🔔 通知設定」ボタンを押すと、オンとオフを切り替えられます。',
          '端末側の通知許可をオフにしたい場合は、iPhone の通知設定からも変更できます。'
        ]
        : [
          '通知設定の方法です。',
          '1. マイページを開きます。',
          '2. 「🔔 通知設定」ボタンを押してオンまたはオフに切り替えます。',
          '3. 端末側で通知が拒否されている場合は、iPhone の通知設定もご確認ください。'
        ],
      ['通知を受け取りたい', '通知をオフにしたい']
    );
  }

  if (topic === 'order-history') {
    if (hasAnySupportKeyword(messageNorm, ['キャンセル'])) {
      return buildFeatureSupportReply(
        topic,
        [
          '注文キャンセルの方法です。',
          '1. マイページの「📋 ご注文履歴」を開きます。',
          '2. 受付中の注文に表示される「キャンセルする」を押します。',
          '3. キャンセル後、その注文は履歴から表示されなくなります。'
        ],
        ['注文履歴の確認方法を知りたい', '商品の注文方法を知りたい']
      );
    }
    if (hasAnySupportKeyword(messageNorm, ['受け取りました', '受取報告', '受取完了'])) {
      return buildFeatureSupportReply(
        topic,
        [
          '受け取り完了の報告方法です。',
          '1. マイページの「📋 ご注文履歴」を開きます。',
          '2. 対象注文の「受け取りました」を押します。',
          '3. 更新後、その注文は履歴に残らなくなります。'
        ],
        ['注文履歴の確認方法を知りたい', '商品の注文方法を知りたい']
      );
    }
    if (intent === 'trouble') {
      return buildFeatureSupportReply(
        topic,
        [
          '注文履歴が見えない場合は、次を確認してください。',
          '1. プロフィール登録が完了しているか。',
          '2. 画面上部の🔄ボタンで最新情報を再取得したか。',
          '3. 受付中または受け取り前の注文があるか。',
          'キャンセル済み・受取済みの注文は履歴に表示されません。'
        ],
        ['プロフィールの登録方法を知りたい', '最新情報への更新方法を知りたい']
      );
    }
    return buildFeatureSupportReply(
      topic,
      [
        '注文履歴の確認方法です。',
        '1. 下部メニューからマイページを開きます。',
        '2. 「📋 ご注文履歴」を確認します。',
        '3. 受付中の注文はキャンセル、受け取り前の注文は「受け取りました」で更新できます。'
      ],
      ['注文をキャンセルしたい', '受け取り完了の報告方法を知りたい']
    );
  }

  if (topic === 'cart') {
    return buildFeatureSupportReply(
      topic,
      intent === 'status'
        ? (cart.length
          ? [
            `現在のカートは${cart.reduce(function (sum, item) { return sum + Number(item.qty || 0); }, 0)}点です。`,
            '画面右上の🛒から中身を確認し、個数変更や削除ができます。'
          ]
          : [
            '現在カートには商品が入っていません。',
            'ショップで商品を選び、「カートに追加する」を押すと入ります。'
          ])
        : [
          'カートの使い方です。',
          '1. ショップで商品を選び「カートに追加する」を押します。',
          '2. 画面右上の🛒を押すとカートを開けます。',
          '3. カートでは個数変更や削除ができます。'
        ],
      ['カートの中身を確認するには？', '商品の注文方法を知りたい']
    );
  }

  if (topic === 'shop') {
    if (hasAnySupportKeyword(messageNorm, ['支払い', '決済', '現金'])) {
      return buildFeatureSupportReply(
        topic,
        [
          '商品注文のお支払い方法は現在「現金払い」です。',
          'ご来院時に受付でお支払いください。'
        ],
        ['商品の注文方法を知りたい', '受け取り方法は？']
      );
    }
    if (hasAnySupportKeyword(messageNorm, ['受取', '受け取り', '配送', '宅配'])) {
      return buildFeatureSupportReply(
        topic,
        [
          '商品はすべて院内受け取りです。',
          '注文後、ご来院時にスタッフへお声がけください。'
        ],
        ['商品の注文方法を知りたい', '注文履歴の確認方法を知りたい']
      );
    }
    return buildFeatureSupportReply(
      topic,
      [
        '商品の注文手順です。',
        '1. 下部メニューの「🛍 ショップ」を開きます。',
        '2. 商品をタップして詳細を確認します。',
        '3. 個数を選んで「カートに追加する🛒」を押します。',
        '4. 画面右上の🛒からカートを開き、「ご注文を確定する」で完了です。'
      ],
      ['カートの使い方を知りたい', '注文履歴の確認方法を知りたい']
    );
  }

  if (topic === 'stamp') {
    if (hasAnySupportKeyword(messageNorm, ['新しいカード', '次のカード', 'カード開始', 'カード取得'])) {
      return buildFeatureSupportReply(
        topic,
        [
          '新しいスタンプカードの始め方です。',
          '1. スタンプが10個たまると、ホーム画面に「🎯 特典ルーレットを回す」が表示されます。',
          '2. 特典ルーレットを回すと、「🌸 新しいスタンプカードを取得」が表示されます。',
          '3. そのボタンを押すと次のカードが始まり、スタンプが0個に戻ってカード番号が1つ進みます。'
        ],
        ['スタンプが10個たまったらどうなりますか？', 'スタンプ特典の使い方を知りたい']
      );
    }
    if (hasAnySupportKeyword(messageNorm, ['qr', 'qrコード', 'qrcode', 'カメラ', '読み取り'])) {
      return buildFeatureSupportReply(
        topic,
        intent === 'trouble'
          ? [
            'QRコードが読み取れない場合は、次を確認してください。',
            '1. カメラ権限が許可されているか。',
            '2. QRコードに汚れや傷がないか。',
            '3. その日のスタンプをすでに取得していないか。',
            '4. 10個達成済みなら先に特典ルーレットを回し、その後に新しいカードを始めてください。'
          ]
          : [
            'スタンプ取得の手順です。',
            '1. ホーム画面の「📷 カメラを起動して読み取る」を押します。',
            '2. カメラ権限の案内が出た場合は「許可」を選びます。',
            '3. 院内のQRコードを読み取ります。',
            '4. 読み取りに成功するとスタンプが1つ追加されます。'
          ],
        ['スタンプは1日何個取得できますか？', '新しいカードを始めるには？']
      );
    }
    if (hasAnySupportKeyword(messageNorm, ['10個', '達成', 'たまった', '満了'])) {
      return buildFeatureSupportReply(
        topic,
        [
          'スタンプが10個たまるとホーム画面から特典ルーレットを回せます。',
          'ルーレットの結果はマイページの「🎁 スタンプ・特典履歴」で確認できます。',
          'ルーレットのあとは、ホーム画面の「🌸 新しいスタンプカードを取得」から次のカードを始められます。'
        ],
        ['スタンプ特典の使い方を知りたい', '新しいカードを始めるには？']
      );
    }
    return buildFeatureSupportReply(
      topic,
      [
        'スタンプ機能のご案内です。',
        '1. スタンプはホーム画面で確認します。',
        '2. 院内QRコードを読むと1日1回まで追加されます。',
        `3. 現在のカードは${stampCardNum}枚目、スタンプは${stampCount}個です。`,
        '4. 10個たまると特典ルーレットを回せます。'
      ],
      ['スタンプの集め方を知りたい', 'スタンプ特典の使い方を知りたい']
    );
  }

  if (topic === 'reward') {
    const availableRewards = (EARNED_REWARDS || []).filter(function (reward) {
      return reward && !reward.used;
    });
    if (hasAnySupportKeyword(messageNorm, ['期限', 'いつまで'])) {
      return buildFeatureSupportReply(
        topic,
        [
          '特典の受取期限は、スタンプ10個を達成した日から1か月です。',
          'マイページの「🎁 スタンプ・特典履歴」に期限が表示されます。',
          '受け取りの際は受付へお声かけください。'
        ],
        ['スタンプ特典の使い方を知りたい', '特典はどこで確認できますか？']
      );
    }
    if (intent === 'status') {
      return buildFeatureSupportReply(
        topic,
        availableRewards.length
          ? [
            `現在、未使用の特典が${availableRewards.length}件あります。`,
            'マイページの「🎁 スタンプ・特典履歴」で確認できます。',
            '特典は達成当日から使用でき、使用すると履歴から表示されなくなります。'
          ]
          : [
            '現在、未使用の特典はありません。',
            'スタンプが10個たまると特典ルーレットを回せるようになり、結果がマイページに表示されます。'
          ],
        ['特典はどこで確認できますか？', 'スタンプの集め方を知りたい']
      );
    }
    return buildFeatureSupportReply(
      topic,
      [
        'スタンプ特典の使い方です。',
        '1. マイページの「🎁 スタンプ・特典履歴」を開きます。',
        '2. 未使用の特典を確認し、必要なら「使用する」を押します。',
        '3. 特典は達成当日から使用でき、使用すると履歴から表示されなくなります。',
        '4. 一度使用すると再使用できません。受け取りの際は受付へお声かけください。'
      ],
      ['特典に有効期限はありますか？', 'スタンプが10個たまったらどうなりますか？']
    );
  }

  if (topic === 'menu') {
    if (hasAnySupportKeyword(messageNorm, ['カテゴリ', '絞り込み', '全て'])) {
      return buildFeatureSupportReply(
        topic,
        [
          'メニュー一覧ではカテゴリ絞り込みができます。',
          '1. ホーム画面の「メニュー一覧を見る🍴」を押します。',
          '2. 右上のカテゴリ選択から見たいカテゴリを選びます。',
          '3. 「全て」を選ぶとすべてのメニューが表示されます。'
        ],
        ['メニュー一覧の見方を知りたい', '予約の方法を知りたい']
      );
    }
    return buildFeatureSupportReply(
      topic,
      [
        'メニュー一覧の見方です。',
        '1. ホーム画面の「メニュー一覧を見る🍴」を押します。',
        '2. 右上のカテゴリ選択で絞り込みできます。',
        '3. 各メニューをタップすると詳細や画像を確認できます。',
        '4. 実際のご予約や個別相談は公式LINEからお願いします。'
      ],
      ['予約の方法を知りたい', 'ホーム画面の見方を知りたい']
    );
  }

  if (topic === 'calendar') {
    return buildFeatureSupportReply(
      topic,
      [
        'カレンダーの見方です。',
        '1. 下部メニューの「📅 カレンダー」を開きます。',
        '2. 左右の矢印で月を切り替えます。',
        '3. 日付を押すと、その日の予定やイベントを確認できます。',
        '4. 休＝休診日、往診＝往診日、訪問＝訪問産後ケア、イ＝イベントです。'
      ],
      ['イベントカレンダーの見方を知りたい', '最新のお知らせの見方を知りたい']
    );
  }

  if (topic === 'news') {
    if (hasAnySupportKeyword(messageNorm, ['お知らせ一覧', '通知一覧', '拡声器', '📢'])) {
      return buildFeatureSupportReply(
        topic,
        [
          'お知らせ一覧の見方です。',
          '1. 画面上部の📢ボタンを押します。',
          '2. NEWS、カレンダー、ショップ、ホームの更新情報を新しい順に確認できます。',
          '3. カテゴリ選択で絞り込みできます。'
        ],
        ['お知らせ一覧の見方を知りたい', 'NEWSページの使い方を知りたい']
      );
    }
    if (hasAnySupportKeyword(messageNorm, ['カテゴリ', '絞り込み', '全て'])) {
      return buildFeatureSupportReply(
        topic,
        [
          'NEWSページではカテゴリの絞り込みができます。',
          '1. 下部メニューの「💬 NEWS」を開きます。',
          '2. 右上のカテゴリ選択から見たいカテゴリを選びます。',
          '3. 「全て」を選ぶとすべての記事が表示されます。'
        ],
        ['NEWSページの使い方を知りたい', 'まゆみのつぶやきはどこで見られますか？']
      );
    }
    if (hasAnySupportKeyword(messageNorm, ['まゆみのつぶやき', 'つぶやき'])) {
      return buildFeatureSupportReply(
        topic,
        [
          '「まゆみのつぶやき」は、NEWSページ内の特定のカテゴリです。',
          '1. 下部メニューの「💬 NEWS」を開きます。',
          '2. 右上のカテゴリ選択から「まゆみのつぶやき」を選んでください。',
          'アプリ内で手軽に読める院長からのメッセージや、最新の活動報告などが掲載されています。'
        ],
        ['まゆみのつぶやきはどこで見られますか？', 'NEWSページの使い方を知りたい']
      );
    }
    return buildFeatureSupportReply(
      topic,
      isSupportBlogArchiveQuestion(messageNorm)
        ? [
          '過去の更新情報は、画面上部の📢ボタンから開く「お知らせ一覧」で確認できます。',
          'NEWS、カレンダー、ショップ、ホームの更新情報を新しい順でまとめて見られます。'
        ]
        : [
          'お知らせの見方です。',
          '1. 下部メニューの「💬 NEWS」で記事一覧を確認できます。',
          '2. 画面上部の📢ボタンでは、NEWS、カレンダー、ショップ、ホームの更新情報をまとめて確認できます。',
          '3. 新着があるとアイコンに赤いドットが表示されます。'
        ],
      ['ブログや過去のお知らせの見方を知りたい', 'まゆみのつぶやきはどこで見られますか？']
    );
  }

  if (topic === 'links') {
    return buildFeatureSupportReply(
      topic,
      [
        '公式サイトやSNSの開き方です。',
        '1. ホーム画面またはマイページの「🔗 公式サイト・SNS」を開きます。',
        '2. 公式ホームページ、Instagram、Facebook、公式LINEを選んで開けます。',
        '3. 診療や個別相談は公式LINEをご利用ください。'
      ],
      ['公式LINEやSNSの開き方を知りたい', '予約の方法を知りたい']
    );
  }

  if (topic === 'support-chat') {
    return buildFeatureSupportReply(
      topic,
      [
        'このチャットでは、現在アプリに実装されている機能の使い方をご案内しています。',
        'たとえば、登録方法、復元方法、パスコード、注文方法、注文履歴、スタンプ、特典、通知設定、NEWS、お知らせ一覧、更新方法などに回答できます。',
        '診療相談や個別のご予約内容の相談は公式LINEをご利用ください。'
      ],
      ['このアプリでできることを知りたい', '予約の方法を知りたい']
    );
  }

  if (topic === 'home') {
    return buildFeatureSupportReply(
      topic,
      [
        'ホーム画面でできることです。',
        '1. スタンプQRの読み取り',
        '2. 現在のスタンプカード確認',
        '3. おすすめ商品や最新のNEWS確認',
        '4. メニュー一覧への移動',
        '5. 公式サイト・SNSへのアクセス'
      ],
      ['スタンプの集め方を知りたい', 'メニュー一覧の見方を知りたい']
    );
  }

  if (topic === 'app-overview') {
    return getSupportOverviewReply();
  }

  return null;
}

function getSupportStatusReply(messageNorm) {
  const asksCurrent = hasAnySupportKeyword(messageNorm, ['今', '現在', 'いま', '状況', '状態', '確認']);
  const asksStatusOnly = asksCurrent || hasAnySupportKeyword(messageNorm, ['なってる', 'なっている', 'されてる', 'されている', '登録済', '未登録']);

  if (hasAnySupportKeyword(messageNorm, ['スタンプ']) && hasAnySupportKeyword(messageNorm, ['残り', '何個', 'いくつ', '現在', '今', '状況', '状態'])) {
    const remain = Math.max(0, 10 - stampCount);
    return buildSupportReply(
      stampCount >= 10
        ? [
          `現在は${stampCardNum}枚目のカードでスタンプ${stampCount}個です。10個達成済みです。`,
          hasCurrentCardReward()
            ? '次の流れ: 1. マイページの「スタンプ・特典履歴」を確認 2. 必要なら特典を使用 3. ホームの「新しいスタンプカードを取得」で次のカードを開始してください。'
            : '次の流れ: 1. ホームの「特典ルーレットを回す」でごほうびを受け取る 2. マイページの「スタンプ・特典履歴」で確認 3. ルーレットのあとに「新しいスタンプカードを取得」で次のカードを開始してください。',
          '補足: 来院スタンプは1日1回までです。'
        ]
        : [
          `現在は${stampCardNum}枚目のカードでスタンプ${stampCount}個です。あと${remain}個で特典ルーレットを回せます。`,
          '追加方法: ホーム画面の「カメラを起動して読み取る」から院内QRコードを読み取ってください。',
          '補足: 来院スタンプは1日1回までです。'
        ],
      ['スタンプの集め方を知りたい', 'スタンプ特典の使い方を知りたい'],
      true,
      'stamp'
    );
  }

  if (hasAnySupportKeyword(messageNorm, ['カート', '買い物かご']) && (asksCurrent || hasAnySupportKeyword(messageNorm, ['何個', 'いくつ', '合計']))) {
    const itemCount = cart.reduce(function (sum, item) { return sum + Number(item.qty || 0); }, 0);
    const total = cart.reduce(function (sum, item) {
      const product = PRODUCTS[item.idx];
      return sum + (product ? getProductPricing(product, Number(item.qty || 0)).total : 0);
    }, 0);
    return buildSupportReply(
      itemCount > 0
        ? [
          `現在のカートは${itemCount}点、合計は¥${total.toLocaleString()}です。`,
          'カート画面では個数変更や削除ができます。',
          '内容を確認したら「ご注文を確定する」を押してください。'
        ]
        : [
          '現在カートには商品が入っていません。',
          '下部メニューの「ショップ」で商品を選ぶとカートに追加できます。'
        ],
      ['カートの使い方を知りたい', '商品の注文方法を知りたい'],
      true,
      'cart'
    );
  }

  if ((hasAnySupportKeyword(messageNorm, ['プロフィール']) && asksStatusOnly) || hasAnySupportKeyword(messageNorm, ['会員id', 'memberid', '会員番号'])) {
    return buildSupportReply(
      _profile
        ? [
          `プロフィールは登録済みです。お名前は${_profile.name || '未設定'}、会員IDは${_profile.memberId || '未発行'}です。`,
          '変更したい場合は、マイページの「プロフィールを編集」からお名前、電話番号、生年月日、住所、画像を更新できます。'
        ]
        : [
          '現在プロフィールは未登録です。',
          '初回起動時の案内、またはマイページの「プロフィールを編集」から登録してください。'
        ],
      ['プロフィールの登録方法を知りたい', 'プロフィールの変更方法を知りたい'],
      true,
      'profile'
    );
  }

  if (hasAnySupportKeyword(messageNorm, ['通知', 'push', 'プッシュ']) && asksStatusOnly) {
    const isEnabled = isPushEnabled();
    return buildSupportReply(
      isEnabled
        ? [
          '現在この端末では通知がオンの状態です。',
          'オフにしたい場合は、マイページの通知設定ボタンから切り替えられます。'
        ]
        : [
          '現在この端末では通知はオフです。',
          'マイページの通知設定ボタンからオンにできます。'
        ],
      ['通知のオンオフ方法を知りたい', '最新のお知らせの見方を知りたい'],
      true,
      'notification'
    );
  }

  if (hasAnySupportKeyword(messageNorm, ['パスコード', 'ログイン時']) && asksStatusOnly) {
    return buildSupportReply(
      [
        'パスコードは、アプリ一覧の入口の画面でお使いいただくものです。',
        'このアプリを開くたびに入力していただく必要はありません。',
        'お忘れの場合は、入口の画面の「お困りのとき」から設定し直せます。'
      ],
      ['パスコードを忘れたときの再設定方法を知りたい'],
      true,
      'passcode'
    );
  }

  return null;
}

function getSupportFaqReply(messageNorm) {
  const source = getSupportFaqSource();
  const ranked = source.map(function (item) {
    return {
      item: item,
      score: scoreSupportFaq(messageNorm, item)
    };
  }).sort(function (a, b) {
    if (b.score !== a.score) return b.score - a.score;
    return Number(b.item.priority || 0) - Number(a.item.priority || 0);
  });

  if (ranked[0] && ranked[0].score >= 10) {
    return buildSupportReply(
      ranked[0].item.answer,
      ranked
        .filter(function (row) { return row.score >= 10 && row.item.question !== ranked[0].item.question; })
        .slice(0, 3)
        .map(function (row) { return row.item.question; })
    );
  }

  return null;
}

function getSupportOverviewReply() {
  return buildSupportReply(
    [
      'このアプリでは、現在次の機能をご利用いただけます。',
      '1. ホーム: スタンプQR読み取り、現在のスタンプカード確認、最新NEWS、メニュー一覧、公式サイト・SNSの確認',
      '2. ショップ: 商品確認、カート追加、ご注文の確定',
      '3. カレンダー: 月ごとの予定確認とイベント詳細の確認',
      '4. NEWS: 記事一覧の確認、カテゴリ絞り込み',
      '5. 画面上部の📢: NEWS、カレンダー、ショップ、ホームの更新情報を一覧確認',
      '6. マイページ: プロフィール、会員ID、通知設定、注文履歴、特典、パスコード、引き継ぎコードの確認',
      '7. ログイン・復元: 起動時パスコード、データ引き継ぎ・復元、パスコード再設定',
      '知りたい画面名や操作名をそのまま送っていただければ、手順を具体的にご案内します。'
    ],
    ['このアプリでできることを知りたい', '商品の注文方法を知りたい', 'スタンプの集め方を知りたい', 'プロフィールの登録方法を知りたい'],
    true,
    'app-overview'
  );
}

function getBuiltInSupportReply(messageNorm) {
  if (hasAllSupportKeywordGroups(messageNorm, [['初回', '初めて', 'はじめて', '最初', '始める'], ['登録', 'プロフィール', '開始', 'ようこそ']])) {
    return buildSupportReply(
      [
        '初回起動時は、まず「以前登録した方はこちら」と「はじめて登録する方はこちら」の選択画面が表示されます。',
        '今回が初めての方は、そのままプロフィール登録へ進み、お名前などを入力してください。',
        '以前登録したことがある方は、新規登録ではなく復元からお入りください。'
      ],
      ['初回起動時はどちらを選べばいいですか？', 'プロフィールの登録方法を知りたい']
    );
  }

  if (hasAnySupportKeyword(messageNorm, ['以前登録した方', 'はじめて登録する方', 'どちら'])) {
    return buildSupportReply(
      [
        '最初の選択画面のご案内です。',
        '1. 以前登録したことがある方、再インストール後の方、機種変更後の方は、入口の画面の「ログイン」からお入りください。',
        '2. 今回が初めての方は「はじめて登録する方はこちら」を選びます。',
        '3. 以前登録した方が新規登録へ進むと、別の会員IDが作られることがあります。'
      ],
      ['データの引き継ぎ・復元方法を知りたい', '会員登録が重複しないようにする方法を知りたい']
    );
  }

  if (hasAnySupportKeyword(messageNorm, ['会員id', 'memberid', '会員番号'])) {
    return buildSupportReply(
      _profile
        ? `会員IDはマイページ上部に表示されます。現在の会員IDは${_profile.memberId || '未発行'}です。`
        : '会員IDはプロフィール登録後に発行され、マイページ上部に表示されます。現在はプロフィール未登録です。',
      ['プロフィールの登録方法を知りたい', 'プロフィールの変更方法を知りたい']
    );
  }

  if (hasAnySupportKeyword(messageNorm, ['パスコード']) && hasAnySupportKeyword(messageNorm, ['毎回', '起動時', 'オン', 'オフ', '省略'])) {
    return buildSupportReply(
      [
        'アプリを開くたびにパスコードを入力していただく仕組みは廃止しました。',
        'パスコードは、アプリ一覧の入口の画面で一度だけお使いいただきます。',
        'そのあとは、どのアプリも聞かれずにお開きいただけます。'
      ],
      ['パスコードを忘れたときの再設定方法を知りたい']
    );
  }

  if (hasAnySupportKeyword(messageNorm, ['アイコン', 'アバター', 'バナー画像', '背景画像']) && hasAnySupportKeyword(messageNorm, ['変更', '編集', '設定'])) {
    return buildSupportReply(
      'プロフィール編集画面で、アイコン画像とバナー背景画像を変更できます。画像を選ぶとアプリ内で圧縮され、保存後にプロフィールやバナーへ反映されます。',
      ['プロフィールの変更方法を知りたい']
    );
  }

  if (hasAnySupportKeyword(messageNorm, ['プロフィール']) && hasAnySupportKeyword(messageNorm, ['登録', '登録方法', '会員登録']) && !hasAnySupportKeyword(messageNorm, ['変更', '編集'])) {
    return buildSupportReply(
      [
        'プロフィール登録の方法です。',
        '1. 初回起動時は「はじめて登録する方はこちら」を選びます。',
        '2. お名前、電話番号、生年月日、住所を入力して保存してください。',
        '3. すでに登録済みの方は新しく登録せず、入口の画面の「ログイン」からお入りください。',
        '補足: お名前は必須です。'
      ],
      ['初回起動時はどちらを選べばいいですか？', 'データの引き継ぎ・復元方法を知りたい']
    );
  }

  if (hasAnySupportKeyword(messageNorm, ['プロフィール']) && hasAnySupportKeyword(messageNorm, ['登録', '変更', '編集', '名前', '電話', '生年月日', '住所'])) {
    return buildSupportReply(
      [
        'プロフィール変更の方法です。',
        '1. マイページを開きます。',
        '2. 「プロフィールを編集」を押します。',
        '3. お名前、電話番号、生年月日、住所を入力または修正して保存します。',
        '補足: 保存後はマイページやバナー表示に反映されます。'
      ],
      ['プロフィールの登録方法を知りたい', 'プロフィールの変更方法を知りたい']
    );
  }

  if (hasAnySupportKeyword(messageNorm, ['通知', 'push', 'プッシュ']) && hasAnySupportKeyword(messageNorm, ['オン', 'オフ', '許可', '設定'])) {
    return buildSupportReply(
      [
        '通知設定の方法です。',
        '1. マイページを開きます。',
        '2. 「通知設定」ボタンを押して、通知をオンまたはオフに切り替えます。',
        '3. 端末側で拒否されている場合は、iPhoneやブラウザの通知設定もご確認ください。',
        '補足: 通知内容はブログ更新や重要なお知らせです。'
      ],
      ['通知のオンオフ方法を知りたい', '最新のお知らせの見方を知りたい']
    );
  }

  if (isSupportBlogArchiveQuestion(messageNorm)) {
    return buildSupportReply(
      [
        '過去のブログやお知らせの確認方法です。',
        '1. 画面上部の📢ボタンを押します。',
        '2. 「お知らせ一覧」で NEWS、カレンダー、ショップ、ホームの更新情報を新しい順に確認できます。',
        '3. NEWSページでは記事一覧を、📢のお知らせ一覧では更新情報の一覧を見られます。'
      ],
      ['ブログや過去のお知らせの見方を知りたい', 'お知らせ一覧の見方を知りたい']
    );
  }

  if (isSupportOrderHistoryQuestion(messageNorm)) {
    return buildSupportReply(
      [
        '注文履歴の確認方法です。',
        '1. 下部メニューからマイページを開きます。',
        '2. 「ご注文履歴」を開きます。',
        '3. 受付中の注文や、受け取り前の注文を確認できます。',
        '補足: プロフィール未登録の場合は履歴は表示されません。'
      ],
      ['商品の注文方法を知りたい', '注文履歴の確認方法を知りたい']
    );
  }

  if (hasAnySupportKeyword(messageNorm, ['キャンセル']) && hasAnySupportKeyword(messageNorm, ['注文', '履歴'])) {
    return buildSupportReply(
      [
        '注文キャンセルの方法です。',
        '1. マイページの「ご注文履歴」を開きます。',
        '2. 受付中の注文に表示される「キャンセルする」を押します。',
        '3. 確認後、キャンセルした注文は履歴から表示されなくなります。'
      ],
      ['注文履歴の確認方法を知りたい']
    );
  }

  if (hasAnySupportKeyword(messageNorm, ['受け取りました']) || (hasAnySupportKeyword(messageNorm, ['受取', '受け取り']) && hasAnySupportKeyword(messageNorm, ['注文', '履歴', '商品']))) {
    return buildSupportReply(
      [
        '受け取り完了の報告方法です。',
        '1. マイページの「ご注文履歴」を開きます。',
        '2. 対象注文の「受け取りました」を押します。',
        '3. 受取完了として更新されます。',
        '補足: キャンセル済みの注文には表示されません。'
      ],
      ['注文履歴の確認方法を知りたい']
    );
  }

  if (hasAnySupportKeyword(messageNorm, ['支払い', '決済', '現金'])) {
    return buildSupportReply(
      [
        '現在の支払い方法についてご案内します。',
        '商品注文の支払い方法は現在「現金払い」です。',
        '注文確定後、ご来院時にスタッフへお声がけください。'
      ],
      ['商品の注文方法を知りたい']
    );
  }

  if (hasAnySupportKeyword(messageNorm, ['注文', '購入']) || hasAllSupportKeywordGroups(messageNorm, [['ショップ', '商品'], ['方法', 'やり方', '買い方', '流れ']])) {
    return buildSupportReply(
      [
        '商品の注文手順です。',
        '1. 下部メニューの「ショップ」を開きます。',
        '2. 商品カードをタップして詳細を開きます。',
        '3. 個数を選んで「カートに追加する」を押します。',
        '4. カートで内容を確認し、「ご注文を確定する」を押します。',
        '5. 注文後はマイページの「ご注文履歴」で状態を確認できます。'
      ],
      ['カートの使い方を知りたい', '注文履歴の確認方法を知りたい']
    );
  }

  if (hasAnySupportKeyword(messageNorm, ['カート', '買い物かご']) && hasAnySupportKeyword(messageNorm, ['追加', '入れる', '個数', '削除', '変更', '見る'])) {
    return buildSupportReply(
      [
        'カートの使い方です。',
        '1. 商品をカートに追加します。',
        '2. カート画面で個数変更や削除ができます。',
        '3. 商品がない場合は空画面になり、「ショップへ」から戻れます。'
      ],
      ['カートの使い方を知りたい', '商品の注文方法を知りたい']
    );
  }

  if (hasAnySupportKeyword(messageNorm, ['ショップ', '商品'])) {
    return buildSupportReply(
      [
        'ショップの見方です。',
        '1. 下部メニューの「ショップ」を開きます。',
        '2. 商品カードをタップすると詳細が開きます。',
        '3. 「商品説明をみる」で説明確認、個数選択、「カートに追加する」で購入準備ができます。'
      ],
      ['商品の注文方法を知りたい', 'カートの使い方を知りたい']
    );
  }

  if (hasAnySupportKeyword(messageNorm, ['新しいカード', '次のカード', 'カードを取得', 'カード開始'])) {
    return buildSupportReply(
      [
        '新しいスタンプカードの始め方です。',
        '1. スタンプが10個たまると、ホームに「特典ルーレットを回す」ボタンが表示されます。',
        '2. 特典ルーレットを回すと、「新しいスタンプカードを取得」ボタンが表示されます。',
        '3. そのボタンを押すと次のスタンプカードが始まります。'
      ],
      ['スタンプ特典の使い方を知りたい', 'スタンプの集め方を知りたい']
    );
  }

  if (hasAnySupportKeyword(messageNorm, ['特典', 'プレゼント', '期限', '使用', 'チケット'])) {
    return buildSupportReply(
      [
        'スタンプ特典の使い方です。',
        '1. マイページの「スタンプ・特典履歴」を開きます。',
        '2. 未使用の特典を確認し、必要な場合は「使用する」を押します。',
        '3. 特典は達成当日から使用でき、使用すると履歴から表示されなくなります。',
        '4. 受取期限は獲得から1か月です。',
        '補足: 一度使用すると再度は使用できません。受け取りの際は受付へお声かけください'
      ],
      ['スタンプ特典の使い方を知りたい', 'スタンプの集め方を知りたい']
    );
  }

  if (hasAnySupportKeyword(messageNorm, ['1日', '一日', '何回']) && hasAnySupportKeyword(messageNorm, ['スタンプ'])) {
    return buildSupportReply(
      '来院スタンプは1日1回までです。同じ日に再度読み取ると「本日はすでにスタンプを取得済みです」と表示されます。',
      ['スタンプの集め方を知りたい']
    );
  }

  if (hasAnySupportKeyword(messageNorm, ['qr', 'qrコード', 'qrcode', 'カメラ', 'スキャン', '読み取り'])) {
    return buildSupportReply(
      [
        'スタンプ取得の手順です。',
        '1. ホーム画面の「カメラを起動して読み取る」を押します。',
        '2. カメラ許可の確認が出た場合は「許可」を選びます。',
        '3. 院内のQRコードを読み取ります。',
        '4. 読み取りが成功するとスタンプが追加されます。',
        '補足: すでに拒否している場合は「設定を開く」から許可してください。プロフィール未登録の場合は先に登録してください。'
      ],
      ['スタンプの集め方を知りたい', 'スタンプ特典の使い方を知りたい']
    );
  }

  if (hasAnySupportKeyword(messageNorm, ['スタンプ'])) {
    return buildSupportReply(
      [
        'スタンプ機能のご案内です。',
        '1. スタンプはホーム画面で管理します。',
        '2. 院内QRコードを読むと1日1回まで追加されます。',
        '3. 10個たまると特典ルーレットを回せます。',
        '4. ルーレットの結果はマイページで確認できます。'
      ],
      ['スタンプの集め方を知りたい', 'スタンプ特典の使い方を知りたい']
    );
  }

  if (hasAnySupportKeyword(messageNorm, ['予約', 'よやく', 'アポイント', '予約したい', '予約方法'])) {
    return buildSupportReply(
      [
        'ご予約についてのご案内です。',
        '当院のご予約は「公式LINE」にて承っております。',
        'お手数ですが、公式LINEの友達登録をしていただき、トーク画面から予約をご依頼ください。',
        '公式LINEへは、ホーム画面またはマイページの「公式サイト・SNS」からアクセスできます。'
      ],
      ['公式LINEやSNSの開き方を知りたい', 'メニュー一覧の見方を知りたい']
    );
  }

  if (hasAnySupportKeyword(messageNorm, ['メニュー', '施術'])) {
    return buildSupportReply(
      [
        'メニュー一覧の見方です。',
        '1. ホームの「メニュー一覧を見る🍴」を押します。',
        '2. 右上のカテゴリ選択で絞り込みできます。',
        '3. 各メニューをタップすると詳細や画像を確認できます。',
        '補足: 実際のご予約は公式LINEからお願いいたします。'
      ],
      ['メニュー一覧の見方を知りたい', '予約の方法を知りたい']
    );
  }

  if (hasAnySupportKeyword(messageNorm, ['カレンダー', 'イベント', '予定', '日程'])) {
    return buildSupportReply(
      [
        'カレンダーの見方です。',
        '1. 下部メニューの「カレンダー」を開きます。',
        '2. 左右の矢印で月を切り替えます。',
        '3. 日付をタップするとその日の予定を確認できます。',
        '4. 下部には今月のイベント一覧も表示されます。'
      ],
      ['イベントカレンダーの見方を知りたい']
    );
  }

  if (hasAnySupportKeyword(messageNorm, ['お知らせ一覧', '通知一覧', '拡声器'])) {
    return buildSupportReply(
      [
        'お知らせ一覧の見方です。',
        '1. 画面上部の📢ボタンを押します。',
        '2. NEWS、カレンダー、ショップ、ホームの更新情報を新しい順に確認できます。',
        '3. カテゴリ選択で絞り込みできます。',
        '補足: 新着があると📢に赤いドットが表示されます。'
      ],
      ['お知らせ一覧の見方を知りたい', '最新のお知らせの見方を知りたい']
    );
  }

  if (hasAnySupportKeyword(messageNorm, ['news', 'ニュース', 'お知らせ'])) {
    return buildSupportReply(
      [
        'NEWSページの見方です。',
        '1. 下部メニューの「NEWS」を開きます。',
        '2. 記事を一覧で確認できます。',
        '3. 記事をタップすると詳細が開きます。',
        '4. 右上のカテゴリ選択で絞り込みできます。',
        '補足: 画面上部の📢は更新情報一覧、NEWSは記事一覧です。'
      ],
      ['NEWSページの使い方を知りたい', 'お知らせ一覧の見方を知りたい']
    );
  }

  if (hasAnySupportKeyword(messageNorm, ['更新', '再読み込み', 'リロード', '最新情報'])) {
    return buildSupportReply(
      [
        '最新情報の更新方法です。',
        '1. 画面上部の🔄ボタンを押します。',
        '2. ブログ、お知らせ、カレンダー、商品、メニュー一覧、FAQ、注文履歴などの最新情報を再取得します。',
        '3. 再インストールせず、その場で最新状態に反映します。'
      ],
      ['最新情報への更新方法を知りたい']
    );
  }

  if (hasAnySupportKeyword(messageNorm, ['line', 'ライン', 'instagram', 'facebook', 'ホームページ', '公式サイト', 'sns', '問い合わせ', 'お問い合わせ'])) {
    return buildSupportReply(
      [
        '公式サイトやSNSの開き方です。',
        '1. ホーム画面またはマイページの「公式サイト・SNS」を開きます。',
        '2. 公式ホームページ、Instagram、Facebook、公式LINEを選んで開けます。',
        '補足: 診療や個別相談は公式LINEをご利用ください。'
      ],
      ['公式LINEやSNSの開き方を知りたい']
    );
  }

  if (hasAnySupportKeyword(messageNorm, ['ホーム', 'トップ'])) {
    return buildSupportReply(
      [
        'ホーム画面でできることです。',
        '1. スタンプQRの読み取り',
        '2. 現在のスタンプカード確認',
        '3. メニュー一覧への移動',
        '4. 最新のお知らせ確認',
        '5. 公式サイトやSNSへのアクセス'
      ],
      ['ホーム画面の見方を知りたい', 'スタンプの集め方を知りたい']
    );
  }

  if (hasAnySupportKeyword(messageNorm, ['アプリ', '使い方', 'できること', '機能', '何ができる'])) {
    return getSupportOverviewReply();
  }

  // --- トラブルシューティング ---
  if (hasAnySupportKeyword(messageNorm, ['表示されない', 'おかしい', '崩れ', '不具合', 'バグ'])) {
    return buildSupportReply(
      [
        '画面表示のトラブルについてです。',
        '以下をお試しください：',
        '1. 画面右上の🔄ボタンで情報を再取得',
        '2. アプリを一度閉じて再起動',
        '3. インターネット接続を確認'
      ],
      ['最新情報への更新方法を知りたい']
    );
  }

  if (hasAnySupportKeyword(messageNorm, ['エラー', '失敗', '同期', '問題'])) {
    return buildSupportReply(
      [
        'データ取得エラーについてです。',
        'インターネット接続が不安定な可能性があります。',
        'Wi-Fiや4G/5G回線が安定している環境で🔄ボタンを押して再度お試しください。',
        '一部データの取得に失敗しても、他のデータは正常に更新されます。'
      ],
      ['最新情報への更新方法を知りたい']
    );
  }

  if (hasAnySupportKeyword(messageNorm, ['重い', '遅い', 'フリーズ', '動かない'])) {
    return buildSupportReply(
      [
        'アプリの動作が遅い場合の対処法です。',
        '1. 他のアプリを閉じてメモリを開放してください。',
        '2. 端末を再起動してみてください。',
        '3. 🔄ボタンでアプリを最新状態に更新してください。'
      ],
      ['最新情報への更新方法を知りたい']
    );
  }

  if (hasAnySupportKeyword(messageNorm, ['引き継ぎ', '機種変更', 'データ移行'])) {
    return buildSupportReply(
      [
        '端末の引き継ぎについてです。',
        'アプリ一覧の入口の画面の「お困りのとき」から進めます。',
        '引き継ぎコードがある場合は「引き継ぎコードをお持ちの方」からお進みください。',
        '引き継ぎコードがない場合は、お名前またはフリガナのどちらかと、生年月日を入力すると復元できます。',
        '機種変更前は、マイページの「↺ 引き継ぎコードの発行」からコードを出しておくとスムーズです。'
      ],
      ['引き継ぎコードの発行方法を知りたい', 'パスコードを忘れたときの再設定方法を知りたい']
    );
  }

  if (hasAnySupportKeyword(messageNorm, ['削除', 'アンインストール', '復元', '再インストール'])) {
    return buildSupportReply(
      [
        'アプリの削除・復元についてです。',
        '再インストール後は、アプリ一覧の入口の画面からこれまでと同じお名前とパスコードでお入りいただけます。',
        '引き継ぎコードがある場合はコードで復元できます。ない場合も、お名前またはフリガナのどちらかと、生年月日で復元できます。',
        '再インストール前にマイページで引き継ぎコードを発行しておくと、よりスムーズです。'
      ],
      ['データの引き継ぎ・復元方法を知りたい', '引き継ぎコードの発行方法を知りたい']
    );
  }

  if (hasAnySupportKeyword(messageNorm, ['個人情報', 'プライバシー', 'セキュリティ'])) {
    return buildSupportReply(
      [
        '個人情報の取り扱いについてです。',
        'プロフィールに登録いただいた情報は、まゆみ助産院の業務（注文管理・会員管理など）のためにのみ使用されます。',
        '第三者への提供は行いません。'
      ],
      ['プロフィールの登録方法を知りたい']
    );
  }

  if (hasAnySupportKeyword(messageNorm, ['対応端末', 'iphone', 'android', 'ブラウザ', 'safari'])) {
    return buildSupportReply(
      [
        'アプリの対応端末についてです。',
        'iPhone と Android のどちらでもご利用いただけます。',
        'ホーム画面へ追加する場合は、iPhone は Safari、Android は Chrome から行ってください。',
        'すでに会員登録済みの方は、ホーム画面追加後に新規登録せず「以前登録した方はこちら」からお入りください。'
      ],
      ['ホーム画面への追加方法を知りたい', '会員登録が重複しないようにする方法を知りたい']
    );
  }

  if (hasAnySupportKeyword(messageNorm, ['チャットボット', 'ボット', 'サポート']) && hasAnySupportKeyword(messageNorm, ['何', 'できる', '使い方', '開き方'])) {
    return buildSupportReply(
      [
        'チャットサポートについてです。',
        'アプリの使い方に関する質問にチャット形式で回答するサポート機能です。',
        '注文方法、スタンプの集め方、通知設定、プロフィール登録などの操作方法を案内します。',
        '画面右下の「💬 使い方相談」ボタン、またはマイページの「🤖 使い方サポート」からご利用いただけます。'
      ],
      ['このアプリでできることを知りたい']
    );
  }

  return null;
}

async function loadSupportFaq(force) {
  if (!force && supportFaqItems.length) {
    renderSupportSuggestions(getDefaultSupportQuestions(4));
    return supportFaqItems;
  }

  const res = await getFromGAS('getSupportFaq');
  if (res && res.status === 'ok' && Array.isArray(res.faqs) && res.faqs.length) {
    supportFaqItems = res.faqs.map(function (item) {
      return {
        rowIdx: item && item.rowIdx,
        category: String(item && item.category || ''),
        question: String(item && item.question || ''),
        keywords: String(item && item.keywords || ''),
        answer: String(item && item.answer || ''),
        priority: Number(item && item.priority || 0),
        updatedAt: String(item && item.updatedAt || '')
      };
    });
  } else {
    supportFaqItems = SUPPORT_FAQ_FALLBACK.slice();
  }

  if (document.getElementById('page-notices').classList.contains('active')) {
    renderPushNotices();
  }
  renderSupportSuggestions(getDefaultSupportQuestions(4));
  return supportFaqItems;
}

function getLocalSupportReply(message) {
  const messageNorm = normalizeSupportText(message);
  const statusReply = getSupportStatusReply(messageNorm);
  const featureReply = getFeatureSupportReply(messageNorm);
  const builtInReply = getBuiltInSupportReply(messageNorm);
  const faqReply = getSupportFaqReply(messageNorm);

  if (statusReply) {
    return statusReply;
  }
  if (featureReply) return featureReply;
  if (builtInReply) return builtInReply;
  if (faqReply) return faqReply;

  if (isLikelyAppSupportQuestion(messageNorm)) {
    return getSupportOverviewReply();
  }

  return buildSupportReply(
    [
      'このチャットでは、現在アプリに実装されている機能の使い方をご案内しています。',
      'ご案内できる主な内容: ホーム、予約、スタンプ、メニュー一覧、ショップ、カレンダー、NEWS、通知設定、プロフィール、注文履歴、特典。',
      '知りたい画面名や操作名をそのまま送ってください。例: 「予約の方法」「注文履歴の見方」「通知をオンにする方法」',
      '診療や個別相談は公式LINEをご利用ください。'
    ],
    ['予約の方法を知りたい', 'このアプリでできることを知りたい', '商品の注文方法を知りたい', 'スタンプの集め方を知りたい'],
    false
  );
}

function persistSupportChatHistory() {
  const clean = supportChatHistory
    .filter(function (item) { return !item.pending; })
    .slice(-20)
    .map(function (item) {
      return { role: item.role, text: item.text };
    });
  supportChatHistory = clean;
  try {
    localStorage.setItem('mayumi_support_chat_history', JSON.stringify(clean));
  } catch (e) { }
}

function persistSupportTopic() {
  try {
    if (lastSupportTopic) {
      localStorage.setItem('mayumi_support_chat_topic', lastSupportTopic);
    } else {
      localStorage.removeItem('mayumi_support_chat_topic');
    }
  } catch (e) { }
}

function ensureSupportChatWelcome() {
  if (supportChatHistory.length) return;
  lastSupportTopic = '';
  persistSupportTopic();
  supportChatHistory = [{
    role: 'bot',
    text: 'アプリの使い方をご案内します。機能ごとに、どこから使うか・何ができるか・できないこと・困ったときの対処まで、できるだけ具体的にお答えします。ホーム、予約、スタンプ、メニュー一覧、ショップ、カレンダー、NEWS、通知設定、プロフィール、注文履歴などをそのまま質問してください。'
  }];
  persistSupportChatHistory();
}

function updateSupportChatSendingState() {
  const input = document.getElementById('supportChatInput');
  const sendBtn = document.getElementById('supportChatSendBtn');
  if (input) input.disabled = isSupportChatSending;
  if (sendBtn) {
    sendBtn.disabled = isSupportChatSending;
    sendBtn.textContent = isSupportChatSending ? '送信中...' : '送信';
  }

  document.querySelectorAll('#supportChatSuggestions .support-chip').forEach(function (chip) {
    chip.disabled = isSupportChatSending;
  });
}

function renderSupportSuggestions(questions) {
  const container = document.getElementById('supportChatSuggestions');
  if (!container) return;

  const sourceQuestions = (questions && questions.length ? questions : getDefaultSupportQuestions(4))
    .filter(Boolean);
  const unique = Array.from(new Set(sourceQuestions)).slice(0, 4);
  container.innerHTML = '';

  unique.forEach(function (question) {
    const btn = document.createElement('button');
    btn.type = 'button';
    btn.className = 'support-chip';
    btn.textContent = question;
    btn.disabled = isSupportChatSending;
    btn.addEventListener('click', function () {
      askSuggestedSupportQuestion(question);
    });
    container.appendChild(btn);
  });
}

function renderSupportChatMessages() {
  const container = document.getElementById('supportChatMessages');
  if (!container) return;

  container.innerHTML = '';
  supportChatHistory.forEach(function (message) {
    const bubble = document.createElement('div');
    bubble.className = 'support-msg ' + (message.role === 'user' ? 'user' : 'bot');
    if (message.pending) bubble.className += ' pending';

    const label = document.createElement('div');
    label.className = 'support-msg-label';
    label.textContent = message.role === 'user' ? 'あなた' : 'サポート';

    const body = document.createElement('div');
    body.className = 'support-msg-body';
    if (message.pending) {
      body.innerHTML = '<span class="support-loading"><span class="support-loading-dot"></span><span class="support-loading-dot"></span><span class="support-loading-dot"></span><span>回答を準備しています...</span></span>';
    } else {
      body.innerHTML = escapeHtml(message.text).replace(/\n/g, '<br>');
    }

    bubble.appendChild(label);
    bubble.appendChild(body);
    container.appendChild(bubble);
  });

  container.scrollTop = container.scrollHeight;
}

async function openSupportChat() {
  ensureSupportChatWelcome();
  openModal('supportChatModal');
  renderSupportChatMessages();
  renderSupportSuggestions();
  updateSupportChatSendingState();
  await loadSupportFaq();

  setTimeout(function () {
    const input = document.getElementById('supportChatInput');
    if (input) input.focus();
  }, 120);
}

function askSuggestedSupportQuestion(question) {
  if (isSupportChatSending) return;
  const input = document.getElementById('supportChatInput');
  if (input) input.value = question;
  sendSupportChat(question);
}


async function sendSupportChat(prefilledText) {
  if (isSupportChatSending) return;

  const input = document.getElementById('supportChatInput');
  const message = String(typeof prefilledText === 'string' ? prefilledText : (input ? input.value : '')).trim();
  if (!message) return;

  ensureSupportChatWelcome();
  isSupportChatSending = true;
  updateSupportChatSendingState();
  supportChatHistory.push({ role: 'user', text: message });
  if (input) input.value = '';

  const pendingMessage = { role: 'bot', text: '', pending: true };
  supportChatHistory.push(pendingMessage);
  renderSupportSuggestions([]);
  renderSupportChatMessages();

  try {
    const startedAt = Date.now();
    if (!supportFaqItems.length) {
      await loadSupportFaq();
    }

    const localReply = getLocalSupportReply(message);
    const elapsed = Date.now() - startedAt;
    if (elapsed < 250) {
      await new Promise(function (resolve) { setTimeout(resolve, 250 - elapsed); });
    }

    supportChatHistory = supportChatHistory.filter(function (item) { return item !== pendingMessage; });
    supportChatHistory.push({ role: 'bot', text: localReply.answer });
    lastSupportTopic = localReply.topic || resolveSupportTopic(normalizeSupportText(message)) || lastSupportTopic;
    renderSupportSuggestions(localReply.suggestions || []);
    persistSupportChatHistory();
    persistSupportTopic();
    renderSupportChatMessages();
  } catch (err) {
    supportChatHistory = supportChatHistory.filter(function (item) { return item !== pendingMessage; });
    supportChatHistory.push({
      role: 'bot',
      text: '回答の準備中にエラーが発生しました。もう一度お試しいただくか、知りたい操作名を短く送ってください。'
    });
    renderSupportSuggestions(getDefaultSupportQuestions(4));
    persistSupportChatHistory();
    renderSupportChatMessages();
  } finally {
    isSupportChatSending = false;
    updateSupportChatSendingState();
  }
}


// ===== プロフィール管理 =====
// デフォルトアバター画像
const DEFAULT_AVATAR = 'data:image/svg+xml;base64,PHN2ZyB4bWxucz0iaHR0cDovL3d3dy53My5vcmcvMjAwMC9zdmciIHdpZHRoPSI4MCIgaGVpZ2h0PSI4MCIgdmlld0JveD0iMCAwIDgwIDgwIj48cmVjdCB3aWR0aD0iODAiIGhlaWdodD0iODAiIHJ4PSI0MCIgZmlsbD0iI2I1YzlhOCIvPjx0ZXh0IHg9IjQwIiB5PSI0OCIgdGV4dC1hbmNob3I9Im1pZGRsZSIgZmlsbD0id2hpdGUiIGZvbnQtc2l6ZT0iMzIiPvCfkak8L3RleHQ+PC9zdmc+';
let _avatarData = null;
try { _avatarData = localStorage.getItem('mayumi_avatar') || null; } catch (e) { }
let _bannerData = null;
try { _bannerData = localStorage.getItem('mayumi_banner') || null; } catch (e) { }

// 画像リサイズ・圧縮ヘルパー
function compressImage(file, maxWidth, maxHeight, quality, callback) {
  const reader = new FileReader();
  reader.onload = function (e) {
    const img = new Image();
    img.onload = function () {
      const canvas = document.createElement('canvas');
      let width = img.width;
      let height = img.height;
      if (width > height) {
        if (width > maxWidth) {
          height *= maxWidth / width;
          width = maxWidth;
        }
      } else {
        if (height > maxHeight) {
          width *= maxHeight / height;
          height = maxHeight;
        }
      }
      canvas.width = width;
      canvas.height = height;
      const ctx = canvas.getContext('2d');
      ctx.drawImage(img, 0, 0, width, height);
      callback(canvas.toDataURL('image/jpeg', quality));
    };
    img.onerror = () => callback(null);
    img.src = e.target.result;
  };
  reader.onerror = () => callback(null);
  reader.readAsDataURL(file);
}

function handleAvatarChange(input) {
  const file = input.files[0];
  if (!file) return;
  showToast('画像を処理中...');
  compressImage(file, 800, 800, 0.7, (dataUrl) => {
    if (!dataUrl) {
      showToast('画像の読み込みに失敗しました');
      return;
    }
    _avatarData = dataUrl;
    localStorage.removeItem('mayumi_avatar_url');
    // プレビュー更新
    const preview = document.getElementById('avatarPreview');
    if (preview) preview.src = _avatarData;
  });
}

function handleBannerChange(input) {
  const file = input.files[0];
  if (!file) return;
  showToast('画像を処理中...');
  compressImage(file, 1200, 1000, 0.7, (dataUrl) => {
    if (!dataUrl) {
      showToast('画像の読み込みに失敗しました');
      return;
    }
    _bannerData = dataUrl;
    // プレビュー更新
    const preview = document.getElementById('bannerPreview');
    if (preview) preview.style.backgroundImage = `url(${_bannerData})`;
  });
}





async function applyRecoveredUserState(user, passcode, successMessage) {
  const u = user || {};
  let recoveredRewards = [];
  let recoveredStampHistory = [];
  try {
    if (Array.isArray(u.rewards)) {
      recoveredRewards = normalizeRewardList(u.rewards);
    } else {
      recoveredRewards = normalizeRewardList(JSON.parse(String(u.rewards || '[]')));
    }
  } catch (e) {
    recoveredRewards = [];
  }
  try {
    if (Array.isArray(u.stampHistory)) {
      recoveredStampHistory = normalizeStampHistoryList(u.stampHistory);
    } else {
      recoveredStampHistory = normalizeStampHistoryList(JSON.parse(String(u.stampHistory || '[]')));
    }
  } catch (e) {
    recoveredStampHistory = [];
  }
  const profile = {
    memberId: u.memberId,
    name: u.name,
    kana: u.kana,
    phone: u.phone,
    avatar: u.avatar,
    memo: u.memo,
    status: u.status,
    birthday: u.birthday,
    address: u.address,
    regDate: u.regDate
  };

  _profile = profile;
  CUSTOMER_NAME = profile && profile.name ? profile.name : '';
  stampCount = Number(u.stampCount || 0) || 0;
  stampCardNum = Number(u.stampCardNum || 1) || 1;
  EARNED_REWARDS = recoveredRewards;
  STAMP_HISTORY = recoveredStampHistory;
  const recoveredLastStampAt = deriveLastStampAt({
    lastStampAt: u.lastStampAt,
    lastStampDate: u.lastStampDate,
    stampHistory: recoveredStampHistory
  }, recoveredStampHistory);
  localStorage.setItem('mayumi_profile', JSON.stringify(profile));
  localStorage.setItem('mayumi_stamp', String(stampCount));
  localStorage.setItem('mayumi_stamp_card', String(stampCardNum));
  localStorage.setItem('mayumi_earned_rewards', JSON.stringify(EARNED_REWARDS));
  localStorage.setItem(STAMP_HISTORY_STORAGE_KEY, JSON.stringify(STAMP_HISTORY));
  if (u.lastStampDate) localStorage.setItem('mayumi_last_stamp_date', u.lastStampDate);
  else localStorage.removeItem('mayumi_last_stamp_date');
  if (recoveredLastStampAt) localStorage.setItem(LAST_STAMP_AT_STORAGE_KEY, recoveredLastStampAt);
  else localStorage.removeItem(LAST_STAMP_AT_STORAGE_KEY);
  if (u.stampAchievedAt) localStorage.setItem('mayumi_stamp_10_date', u.stampAchievedAt);
  else localStorage.removeItem('mayumi_stamp_10_date');
  await storeLocalPasscode(passcode);
  isPasscodeAuthenticated = true;
  markPasscodeUnlockSkippedOnce();

  try { closePasscodeOverlay(); } catch (e) { }
  flushPendingIncomingStampAction();
  try { closeSetupModal(); } catch (e) { }
  const onboarding = document.getElementById('onboardingScreen');
  const migrationOverlay = document.getElementById('migrationOverlay');
  if (onboarding) onboarding.classList.remove('show');
  if (migrationOverlay) migrationOverlay.classList.remove('open');
  updateProfileUI();
  updateStampUI();
  renderEarnedRewards();
  cacheDeviceSessions(Array.isArray(u.deviceSessions) ? u.deviceSessions : []);
  syncCurrentDeviceSession({ silent: true }).catch(function (error) {
    console.error('syncCurrentDeviceSession after recovery error:', error);
  });
  const homePage = document.getElementById('page-home');
  if (homePage) homePage.classList.add('active');
  switchPage('home');
  fetchLatestManagedContent({
    refreshSupportFaq: false,
    refreshOrderHistory: true
  }).catch(function (e) {
    console.error('recovery refresh error:', e);
  });
  showToast(successMessage || 'ログインしました🌿');
}


function openPasscodeOverlay() {
  // 起動時のパスコード入力は廃止した。入口の画面で一度ログインしていただく。
}

function closePasscodeOverlay() {
  // 起動時のパスコード入力は廃止したので、閉じるものが無い。
}

function shouldRequirePasscodeLock() {
  // 入口の画面でパスコードを入れていただくので、開くたびに同じものは聞かない。
  // パスコードの設定・再設定の画面はマイページに残してある。
  return false;
}



async function restoreAccountByForm(options) {
  const settings = options || {};
  const nameInput = document.getElementById(settings.nameId);
  const kanaInput = document.getElementById(settings.kanaId);
  const phoneInput = document.getElementById(settings.phoneId);
  const birthdayInput = document.getElementById(settings.birthdayId);
  const passcodeInput = document.getElementById(settings.passcodeId);
  const transferCodeInput = document.getElementById(settings.transferCodeId);
  const newPasscodeInput = document.getElementById(settings.newPasscodeId);
  const btn = document.getElementById(settings.buttonId);
  const name = normalizeNameInput(nameInput ? nameInput.value : '');
  const kana = normalizeKanaInput(kanaInput ? kanaInput.value : '');
  const phone = normalizePhoneInput(phoneInput ? phoneInput.value : '');
  const birthday = normalizeDateOnlyInput(birthdayInput ? birthdayInput.value : '');
  const passcode = normalizePasscodeInput(passcodeInput ? passcodeInput.value : '');
  const transferCode = normalizeTransferCodeInput(transferCodeInput ? transferCodeInput.value : '');
  const newPasscode = normalizePasscodeInput(newPasscodeInput ? newPasscodeInput.value : '');
  const finalPasscode = newPasscode || passcode;

  if (!transferCode && !name && !kana) {
    showToast('お名前またはフリガナを入力してください');
    return;
  }
  if (!transferCode && kana && !isValidKanaValue(kana)) {
    showToast('ふりがなはひらがなで入力してください');
    return;
  }
  if (!transferCode && !birthday) {
    showToast('生年月日を入力してください');
    return;
  }
  if (passcode && !isValidPasscodeValue(passcode)) {
    showToast('現在のパスコードは4桁または6桁の数字で入力してください');
    return;
  }
  if (transferCode && !isValidTransferCodeValue(transferCode)) {
    showToast('引き継ぎコードは8桁の数字で入力してください');
    return;
  }
  if (!isValidPasscodeValue(finalPasscode)) {
    showToast('この端末で使うパスコードを4桁または6桁の数字で入力してください');
    return;
  }

  const isConfirmed = await showAppConfirm('入力された情報でログインしますか？\n現在の端末のデータは上書きされます。', {
    title: 'ログイン・復元',
    confirmLabel: 'ログインする',
    cancelLabel: '戻る'
  });
  if (!isConfirmed) return;

  if (btn) {
    btn.disabled = true;
    btn.dataset.originalText = btn.dataset.originalText || btn.textContent;
    btn.textContent = 'ログイン中...';
  }
  showToast('会員データを確認しています...');

  try {
    const res = await postToGAS({
      type: 'recoverAccount',
      name: name,
      kana: kana,
      phone: phone,
      birthday: birthday,
      passcode: passcode,
      transferCode: transferCode,
      newPasscode: newPasscode
    });

    if (res && res.status === 'ok' && res.user) {
      const u = res.user;
      await applyRecoveredUserState(u, finalPasscode, 'おかえりなさい、' + u.name + ' 様！\nデータを復元しました🌿');
      return;
    }

    await showAppAlert(res && res.message ? res.message : '一致する会員情報が見つかりませんでした。入力内容を確認してください。', {
      title: '復元エラー',
      confirmLabel: '閉じる'
    });
  } catch (e) {
    console.error('restoreAccount error:', e);
    showToast('通信エラーが発生しました');
  } finally {
    if (btn) {
      btn.disabled = false;
      btn.textContent = btn.dataset.originalText || 'ログインして復元する ↺';
    }
  }
}

async function resetForgottenPasscodeByForm(options) {
  const settings = options || {};
  const nameInput = document.getElementById(settings.nameId);
  const phoneInput = document.getElementById(settings.phoneId);
  const birthdayInput = document.getElementById(settings.birthdayId);
  const passcodeInput = document.getElementById(settings.passcodeId);
  const btn = document.getElementById(settings.buttonId);
  const name = normalizeNameInput(nameInput ? nameInput.value : '');
  const phone = normalizePhoneInput(phoneInput ? phoneInput.value : '');
  const birthday = normalizeDateOnlyInput(birthdayInput ? birthdayInput.value : '');
  const newPasscode = normalizePasscodeInput(passcodeInput ? passcodeInput.value : '');

  if (!name || !phone || !birthday || !newPasscode) {
    showToast('お名前・電話番号・生年月日・新しいパスコードを入力してください');
    return;
  }
  if (!isValidPasscodeValue(newPasscode)) {
    showToast('新しいパスコードは4桁または6桁の数字で入力してください');
    return;
  }

  const isConfirmed = await showAppConfirm('入力された情報でパスコードを再設定しますか？\n再設定後、この端末へログインします。', {
    title: 'パスコードの再設定',
    confirmLabel: '再設定する',
    cancelLabel: '戻る'
  });
  if (!isConfirmed) return;

  if (btn) {
    btn.disabled = true;
    btn.dataset.originalText = btn.dataset.originalText || btn.textContent;
    btn.textContent = '再設定中...';
  }
  showToast('会員情報を確認しています...');

  try {
    const res = await postToGAS({
      type: 'resetForgottenPasscode',
      memberId: _profile && _profile.memberId ? _profile.memberId : '',
      name: name,
      phone: phone,
      birthday: birthday,
      newPasscode: newPasscode
    });

    if (res && res.status === 'ok' && res.user) {
      const u = res.user;
      await applyRecoveredUserState(u, newPasscode, 'パスコードを再設定しました。\n' + u.name + ' 様としてログインしました🌿');
      return;
    }

    await showAppAlert(res && res.message ? res.message : '本人確認ができませんでした。入力内容を確認してください。', {
      title: '再設定エラー',
      confirmLabel: '閉じる'
    });
  } catch (e) {
    console.error('resetForgottenPasscode error:', e);
    showToast('通信エラーが発生しました');
  } finally {
    if (btn) {
      btn.disabled = false;
      btn.textContent = btn.dataset.originalText || '再設定してログインする';
    }
  }
}



function toggleSetupView(view) {
  // パスコードの入力・変更・復元の画面は、入口の画面へ移したのでここには無い。
  // 残っているのは会員登録（プロフィール）のフォームだけ。
  const setup = document.getElementById('setupFormContent');
  if (setup) setup.style.display = 'block';
}







async function saveProfile() {
  const nameEl = document.getElementById('setupName');
  const nameErr = document.getElementById('setupNameErr');
  const kanaEl = document.getElementById('setupKana');
  const kanaErr = document.getElementById('setupKanaErr');
  const birthdayEl = document.getElementById('setupBirthday');
  const birthdayErr = document.getElementById('setupBirthdayErr');
  const name = normalizeNameInput(nameEl ? nameEl.value : '');
  const kana = normalizeKanaInput(kanaEl ? kanaEl.value : '');
  const phone = document.getElementById('setupPhone').value.trim();
  const birthday = birthdayEl ? birthdayEl.value : '';
  const address = document.getElementById('setupAddress').value.trim();
  const isNew = !_profile;
  let passcode = '';

  if (isNew) {
    const passcodeEl = document.getElementById('setupPasscode');
    const passcodeErr = document.getElementById('setupPasscodeErr');
    passcode = normalizePasscodeInput(passcodeEl.value);
    if (!isValidPasscodeValue(passcode)) {
      passcodeEl.classList.add('error');
      passcodeErr.classList.add('show');
      passcodeEl.focus();
      return;
    }
    passcodeEl.classList.remove('error');
    passcodeErr.classList.remove('show');
  }

  // バリデーション
  if (!name) {
    nameEl.classList.add('error');
    nameErr.classList.add('show');
    nameEl.focus();
    return;
  }
  if (nameEl) nameEl.value = name;
  nameEl.classList.remove('error');
  nameErr.classList.remove('show');

  // ふりがなはひらがなのみ（復元時の照合に使うため）
  if (!isValidKanaValue(kana)) {
    if (kanaEl) {
      kanaEl.classList.add('error');
      kanaEl.focus();
    }
    if (kanaErr) {
      kanaErr.textContent = kana
        ? 'ふりがなはひらがなで入力してください'
        : 'フリガナを入力してください';
      kanaErr.classList.add('show');
    }
    return;
  }
  if (kanaEl) {
    kanaEl.value = kana;
    kanaEl.classList.remove('error');
  }
  if (kanaErr) kanaErr.classList.remove('show');

  // 生年月日は復元時の必須条件なので登録時にも必須
  if (!birthday) {
    if (birthdayEl) {
      birthdayEl.classList.add('error');
      birthdayEl.focus();
    }
    if (birthdayErr) birthdayErr.classList.add('show');
    return;
  }
  if (birthdayEl) birthdayEl.classList.remove('error');
  if (birthdayErr) birthdayErr.classList.remove('show');

  if (isNew) {
    const candidates = await checkExistingMemberCandidates(name, kana, phone, birthday);
    const movedToRestore = await promptRecoveryCandidates(candidates, {
      name: name,
      kana: kana,
      phone: phone,
      birthday: birthday
    });
    if (movedToRestore) return;
  }

  const now = new Date();
  // 登録/更新日時を yyyy/M/d H:mm 形式にする
  const regDate = formatCustomerDateYmd(now);

  const memberId = isNew
    ? 'MYM-' + String(Math.floor(Math.random() * 9000) + 1000)
    : (_profile.memberId || 'MYM-' + String(Math.floor(Math.random() * 9000) + 1000));

  _profile = { name, kana, phone, birthday, address, regDate, memberId };
  try {
    localStorage.setItem('mayumi_profile', JSON.stringify(_profile));
    localStorage.setItem('member_id', memberId); // 互換性のため個別にも保存
    if (_avatarData) localStorage.setItem('mayumi_avatar', _avatarData);
    if (_bannerData) localStorage.setItem('mayumi_banner', _bannerData);
  } catch (e) { }
  if (isNew && passcode) {
    await storeLocalPasscode(passcode);
    isPasscodeAuthenticated = true;
  }
  CUSTOMER_NAME = name;

  // UIを先に更新する
  closeSetupModal();
  if (isNew) {
    const homePage = document.getElementById('page-home');
    if (homePage) homePage.classList.add('active');
    switchPage('home');
  }
  updateProfileUI();
  showToast(isNew ? '登録完了しました 🌿' : 'プロフィールを更新しました ✅');

  // GASへユーザー情報を同期（非同期で実行し、待たずに次へ進む）
  (async function () {
    let avatarUrl = localStorage.getItem('mayumi_avatar_url');
    const avatarFallback = (_avatarData && _avatarData.startsWith('data:image/')) ? _avatarData : '';
    if (!avatarUrl && _avatarData && _avatarData.startsWith('data:image')) {
      try {
        const mimeMatch = _avatarData.match(/data:(image\/.+);base64,/);
        const mimeType = mimeMatch ? mimeMatch[1] : 'image/png';
        const ext = mimeType.split('/')[1] || 'png';
        const fname = "avatar_" + memberId + "." + ext;
        const res = await postToGAS({
          type: 'uploadImage',
          filename: fname,
          mimeType: mimeType,
          base64: _avatarData.split(',')[1]
        });
        if (res && res.url) {
          avatarUrl = res.url;
          localStorage.setItem('mayumi_avatar_url', avatarUrl);
        }
      } catch (e) { console.log('Avatar upload error:', e); }
    }

    await postToGAS({
      type: 'updateUser',
      memberId: memberId,
      avatar: avatarUrl || avatarFallback,
      name: name,
      phone: phone,
      birthday: birthday,
      address: address,
      kana: kana,
      // **memo は送らない。**（2026-09-05 に削除）
      // `memo: ''` を送っていたため、お客様がプロフィールを保存するたびに
      // **受付の覚え書きが空で上書きされていた。**
      // 受け取る側は、送られてこなければ今の値を残す作りになっている
      //   GAS    data.memo !== undefined ? data.memo : 今の値（管理者・お客様.js 6902行）
      //   サーバー "memo" in d のときだけ書き換える（writes.py 439行）
      // 消したいときは管理アプリから消す。
      passcode: isNew ? passcode : undefined,
      pushSubscription: getCurrentPushSubscriptionValue(isPushEnabled())
    });
    await syncCurrentDeviceSession({ silent: true });
    await syncRewardStatus(true);

    // OneSignal タグ設定
    if (window.OneSignalRef) {
      // OneSignalRef.User.addTag("status", status);
    }
  })();
}

function openMigrationModal() {
  // パスコード設定をお願いする案内は廃止した。入口の画面で設定していただく。
}


function openEditProfile() {
  if (!_profile) { openSetupModal(false); return; }
  toggleSetupView('setup'); // Ensure setup view is visible and not restore or change
  // 編集モード：現在の値をセット
  document.getElementById('setupName').value = _profile.name || '';
  const editKanaEl = document.getElementById('setupKana');
  if (editKanaEl) editKanaEl.value = _profile.kana || '';
  document.getElementById('setupPhone').value = _profile.phone || '';
  document.getElementById('setupBirthday').value = _profile.birthday || '';
  document.getElementById('setupAddress').value = _profile.address || '';
  // アバタープレビュー設定
  const preview = document.getElementById('avatarPreview');
  if (preview) preview.src = _avatarData || DEFAULT_AVATAR;
  // バナープレビュー設定
  const bannerPreview = document.getElementById('bannerPreview');
  if (bannerPreview) {
    bannerPreview.style.backgroundImage = _bannerData ? `url(${_bannerData})` : '';
  }
  document.getElementById('setupTitle').textContent = 'プロフィールを編集';
  document.getElementById('setupDesc').textContent = '項目を入力して、プロフィールを変更できます。';
  document.getElementById('setupBtn').textContent = '変更を保存する ✅';
  document.getElementById('setupCancelBtn').style.display = 'block';
  document.getElementById('avatarEditWrap').style.display = 'block';

  // Hide passcode field when editing (passcode has its own modal)
  const passcodeEl = document.getElementById('setupPasscode');
  if (passcodeEl && passcodeEl.parentElement) {
    passcodeEl.parentElement.style.display = 'none';
  }

  // Hide login switch link
  const restoreLinkWrap = document.getElementById('setupRestoreLinkWrap');
  if (restoreLinkWrap) restoreLinkWrap.style.display = 'none';

  document.getElementById('setupOverlay').classList.add('open');
}

function openSetupModal(isFirst) {
  const shouldShowChoice = !_profile;
  toggleSetupView(shouldShowChoice ? 'choice' : 'setup');
  document.getElementById('setupName').value = '';
  const setupKanaEl = document.getElementById('setupKana');
  if (setupKanaEl) setupKanaEl.value = '';
  document.getElementById('setupPhone').value = '';
  document.getElementById('setupPasscode').value = '';
  const defStatus = document.querySelector('input[name="setupStatus"][value="妊娠中"]');
  if (defStatus) defStatus.checked = true;
  // アバタープレビューリセット
  const preview = document.getElementById('avatarPreview');
  if (preview) preview.src = DEFAULT_AVATAR;
  // バナープレビューリセット
  const bannerPreview = document.getElementById('bannerPreview');
  if (bannerPreview) bannerPreview.style.backgroundImage = '';
  document.getElementById('setupTitle').textContent = 'ようこそ！';
  document.getElementById('setupDesc').textContent = 'まゆみ助産院アプリへようこそ。\nはじめにプロフィールを登録してください。';
  document.getElementById('setupBtn').textContent = '登録してアプリを始める 🌿';
  document.getElementById('setupCancelBtn').style.display = 'none';
  document.getElementById('avatarEditWrap').style.display = 'block';

  // Show passcode field
  const passcodeEl = document.getElementById('setupPasscode');
  if (passcodeEl && passcodeEl.parentElement) {
    passcodeEl.parentElement.style.display = 'block';
  }

  // Show login switch link
  const restoreLinkWrap = document.getElementById('setupRestoreLinkWrap');
  if (restoreLinkWrap) restoreLinkWrap.style.display = 'block';

  document.getElementById('setupOverlay').classList.add('open');
}

function closeSetupModal() {
  document.getElementById('setupOverlay').classList.remove('open');
  // エラー状態リセット
  document.getElementById('setupName').classList.remove('error');
  document.getElementById('setupNameErr').classList.remove('show');
  [['setupKana', 'setupKanaErr'], ['setupBirthday', 'setupBirthdayErr']].forEach(function (pair) {
    const input = document.getElementById(pair[0]);
    const err = document.getElementById(pair[1]);
    if (input) input.classList.remove('error');
    if (err) err.classList.remove('show');
  });
  const passcodeEl = document.getElementById('setupPasscode');
  const passcodeErr = document.getElementById('setupPasscodeErr');
  if (passcodeEl) passcodeEl.classList.remove('error');
  if (passcodeErr) passcodeErr.classList.remove('show');
}

function updateProfileUI() {
  updatePasscodeLoginUI();
  if (!_profile) return;
  const set = (id, val) => { const el = document.getElementById(id); if (el) el.textContent = val; };
  set('homeBannerName', _profile.name + '様');
  set('mypageBannerName', _profile.name + '様');
  set('mypageMemberId', '会員ID：' + (_profile.memberId || '---'));
  set('profileName', _profile.name);
  set('profilePhone', _profile.phone || '未登録');
  set('profileBirthday', _profile.birthday ? formatCustomerDateYmd(_profile.birthday) : '未登録');
  set('profileAddress', _profile.address || '未登録');
  set('profileRegDate', _profile.regDate ? formatCustomerDateYmd(_profile.regDate) : '---');
  // アバター画像更新
  const avatarSrc = _avatarData || DEFAULT_AVATAR;
  const profileAvatar = document.getElementById('profileAvatar');
  if (profileAvatar) profileAvatar.src = avatarSrc;

  // バナー背景画像更新
  const banners = [
    document.getElementById('homeBanner'),
    document.getElementById('stampBanner'),
    document.getElementById('mypageBanner')
  ];
  // ホームのいちばん上は、お客様が自分の画像を選んでいなければ院内の写真にする（院長の依頼 2026-11-03）。
  // スタンプ・マイページの帯は今までどおり緑のまま。
  const HOME_BANNER_DEFAULT = 'img/home-banner.jpg';
  banners.forEach(banner => {
    if (banner) {
      const image = _bannerData || (banner.id === 'homeBanner' ? HOME_BANNER_DEFAULT : '');
      if (image) {
        banner.style.backgroundImage = `url(${image})`;
        banner.style.backgroundSize = 'cover';
        banner.style.backgroundPosition = 'center';
        banner.classList.add('has-bg');
      } else {
        banner.style.backgroundImage = '';
        banner.classList.remove('has-bg');
      }
    }
  });
  renderFavoriteList();
  renderUserDevices();
  renderRetryQueueStatus();
  renderAccessibilitySettings();
  renderCurrentDeviceGuidance();
}

function renderFavoriteList() {
  const list = document.getElementById('favoriteList');
  if (!list) return;
  const favorites = getFavoriteEntries();
  if (!favorites.length) {
    list.innerHTML = '<div style="text-align:center;font-size:13px;color:var(--text-light);padding:22px 0">お気に入りはまだありません</div>';
    return;
  }
  list.innerHTML = favorites.map(function (entry) {
    const subtitle = escapeHtml(entry.subtitle || '');
    const title = escapeHtml(entry.title || '');
    const dateLabel = escapeHtml(entry.dateLabel || '');
    const encodedKey = encodeURIComponent(entry.key || '');
    return `<div class="favorite-card"><div class="favorite-main" onclick="openFavoriteEntry('${encodedKey}')"><div class="favorite-meta">${subtitle}${dateLabel ? '<span class="favorite-date">' + dateLabel + '</span>' : ''}</div><div class="favorite-title">${title}</div></div><button class="favorite-remove-btn" type="button" onclick="removeFavoriteEntry('${encodedKey}')">削除</button></div>`;
  }).join('');
}

function openFavoriteEntry(key) {
  const resolvedKey = decodeURIComponent(String(key || ''));
  const entry = getFavoriteEntries().find(function (item) {
    return item && item.key === resolvedKey;
  });
  if (!entry) return;
  switchPage(entry.page || 'home');
  if (entry.kind === 'product') {
    const productIndex = PRODUCTS.findIndex(function (item) { return buildContentItemKey('product', item) === resolvedKey; });
    if (productIndex >= 0) openProductModal(productIndex);
  }
  if (entry.kind === 'blog') {
    const blogItem = blogItems.find(function (item) { return buildContentItemKey('blog', item) === resolvedKey; });
    if (blogItem) openBlogDetail(blogItem);
  }
  if (entry.kind === 'menu') {
    const menuIndex = USER_MENUS.findIndex(function (item) { return buildContentItemKey('menu', item) === resolvedKey; });
    if (menuIndex >= 0) openMenuDetail(menuIndex);
  }
  if (entry.kind === 'calendar') {
    const calendarIndex = calendarData.findIndex(function (item) { return buildContentItemKey('calendar', item) === resolvedKey; });
    if (calendarIndex >= 0) openCalendarEventDetail(calendarIndex);
  }
}

function removeFavoriteEntry(key) {
  const resolvedKey = decodeURIComponent(String(key || ''));
  saveFavoriteEntries(getFavoriteEntries().filter(function (entry) {
    return entry.key !== resolvedKey;
  }));
  showToast('お気に入りから外しました');
  refreshActiveDetailViews();
}

async function syncCurrentDeviceSession(options) {
  if (!_profile || !_profile.memberId) return;
  const opts = options || {};
  const response = await postToGAS(Object.assign({
    type: 'syncUserDeviceSession',
    memberId: _profile.memberId
  }, buildCurrentDeviceSessionPayload()), {
    skipRetryQueue: opts.skipRetryQueue === true,
    silent: opts.silent === true
  });
  if (response && response.status === 'ok' && Array.isArray(response.devices)) {
    cacheDeviceSessions(response.devices);
    renderUserDevices();
  }
}

async function loadUserDevices() {
  if (!_profile || !_profile.memberId) {
    cacheDeviceSessions([]);
    renderUserDevices();
    return;
  }
  const response = await getFromGAS('getUserDevices', { memberId: _profile.memberId });
  if (response && response.status === 'ok' && Array.isArray(response.devices)) {
    cacheDeviceSessions(response.devices);
  }
  renderUserDevices();
}

function renderUserDevices() {
  const list = document.getElementById('deviceSessionList');
  if (!list) return;
  const devices = getCachedDeviceSessions();
  if (!devices.length) {
    list.innerHTML = '<div style="text-align:center;font-size:13px;color:var(--text-light);padding:22px 0">この端末情報は次回同期時に表示されます</div>';
    return;
  }
  const currentDeviceId = getCurrentDeviceSessionId();
  list.innerHTML = devices.map(function (device) {
    const isCurrent = String(device.deviceId || '') === currentDeviceId;
    const flags = [];
    if (device.passcodeEnabled) flags.push('パスコードON');
    if (device.pushEnabled) flags.push('通知ON');
    return `<div class="device-session-card"><div class="device-session-head"><div><div class="device-session-title">${escapeHtml(device.label || 'この端末')}</div><div class="device-session-sub">${escapeHtml(device.platform || '')}${device.appVersion ? ' / ' + escapeHtml(device.appVersion) : ''}</div></div><div class="device-session-chip">${isCurrent ? '使用中' : '登録済み'}</div></div><div class="device-session-meta">最終利用: ${escapeHtml(formatCustomerDateYmdHm(device.lastSeenAt) || formatCustomerDateYmd(device.lastSeenAt) || '---')}</div><div class="device-session-flags">${flags.length ? flags.map(function (flag) { return '<span>' + escapeHtml(flag) + '</span>'; }).join('') : '<span>設定情報なし</span>'}</div>${isCurrent ? '' : '<button class="btn secondary device-session-remove" type="button" onclick="removeUserDeviceSession(\'' + escapeHtml(device.deviceId) + '\')">この端末を一覧から外す</button>'}</div>`;
  }).join('');
}

async function removeUserDeviceSession(deviceId) {
  if (!_profile || !_profile.memberId || !deviceId) return;
  const confirmed = await showAppConfirm('この端末を一覧から外しますか？\n古い端末や使っていない端末だけを外してください。', {
    title: '端末一覧',
    confirmLabel: '外す',
    cancelLabel: '戻る',
    confirmVariant: 'danger'
  });
  if (!confirmed) return;
  const response = await postToGAS({
    type: 'removeUserDeviceSession',
    memberId: _profile.memberId,
    deviceId: deviceId
  });
  if (response && (response.status === 'ok' || response.status === 'queued')) {
    cacheDeviceSessions((response && response.devices) || getCachedDeviceSessions().filter(function (device) {
      return device.deviceId !== deviceId;
    }));
    renderUserDevices();
    showToast(response.status === 'queued' ? '通信回復後に端末一覧へ反映します' : '端末一覧から外しました');
  }
}

// ===== アプリの切り替え =====
// 入口へ戻るだけ。ログイン状態も端末の記録も触らないので、
// 一覧から選び直せばすぐ戻ってこられる。
// ログインを解きたいときは、入口の画面のログアウトを使う。

const LAUNCHER_PAGE_URL = 'start/';

// アプリを切り替えるための出口。ログイン状態は保ったままにして、
// 入口ではアプリ一覧が出るようにする。
// ログインを解きたいときは、入口の画面のログアウトを使う。
function goToAppList() {
  location.href = LAUNCHER_PAGE_URL;
}

async function checkExistingMemberCandidates(name, kana, phone, birthday) {
  if (!name && !kana && !phone && !birthday) return [];
  const response = await getFromGAS('getRecoveryCandidates', {
    name: name,
    kana: kana,
    phone: phone,
    birthday: birthday
  });
  if (response && response.status === 'ok' && Array.isArray(response.candidates)) {
    return response.candidates;
  }
  return [];
}


async function promptRecoveryCandidates(candidates, formValues) {
  if (!candidates || !candidates.length) return false;
  // 復元の画面は入口へ移した。ここで新しく登録されると同じ方が二重になるので、
  // 登録を止めて、入口のログイン画面へお戻りいただく。
  const shouldMove = await showAppConfirm(
    'すでにご登録の記録が見つかりました。\n新しく登録すると、同じお名前で別の会員として増えてしまいます。\n\n'
    + 'ログイン画面から、これまでと同じお名前とパスコードでお入りください。\n'
    + 'パスコードが分からない場合も、ログイン画面の「お困りのとき」からお手続きいただけます。',
    {
      title: 'すでにご登録があります',
      confirmLabel: 'ログイン画面へ',
      cancelLabel: 'このまま新規登録する'
    }
  );
  if (!shouldMove) return false;
  location.href = 'start/';
  return true;
}

function 起動の伏せを解く_() {
  // **もう伏せていない**（2026-09-20）。
  // 一時期、起動のあいだ画面やスタンプの数を伏せていたが、
  //   ・画面全体を伏せる → 待っているあいだ真っ白になった
  //   ・スタンプの数だけ伏せる → 解く前に何かで止まると、数が出ないままになった（実際に起きた）
  // 設計図の見本の数字を空にしたので、**そもそも間違った数は出ない。**伏せる必要がない。
  // 呼び出し側をそのままにしたいので、関数は残してある。
  try { document.body.classList.remove('起動中'); } catch (e) { }
}

function checkFirstLaunch() {
  if (!_profile) {
    isPasscodeAuthenticated = false;
    // 初回起動：オンボーディングを即座に表示
    const screen = document.getElementById('onboardingScreen');
    if (screen) screen.classList.add('show');
    起動の伏せを解く_();
  } else {
    CUSTOMER_NAME = _profile.name;
    updateProfileUI();
    activatePageSilently(getPreferredStartupPage());
    // **ここではまだ見せない。**端末に残っている古いスタンプの数が先に出てしまう。
    // サーバーの数が返ってから initApp で見せる（それまでに時間がかかっても 3秒で出る）。

    if (needsRequiredPasscodeSetup()) {
      openMigrationModal();
      return;
    }

    if (consumePasscodeUnlockSkippedOnce()) {
      isPasscodeAuthenticated = true;
      scheduleProfileRecoveryPrompt();
      return;
    }

    // 入口で一度パスコードを入れていただいているので、開くたびには聞かない。
    // 設定画面の表示は isPasscodeLoginEnabled() のままにしておきたいので、
    // ここだけ shouldRequirePasscodeLock() で先に止める。
    if (!shouldRequirePasscodeLock() || !isPasscodeLoginEnabled()) {
      isPasscodeAuthenticated = true;
      closePasscodeOverlay();
      scheduleProfileRecoveryPrompt();
      return;
    }

    isPasscodeAuthenticated = false;
    openPasscodeOverlay();
  }
}

function startAppFromOnboarding() {
  const screen = document.getElementById('onboardingScreen');
  screen.classList.remove('show');
  setTimeout(() => {
    openSetupModal(true);
  }, 600); // フェードアウトを待つ
}

function normalizeOpenPageTarget(value) {
  const raw = String(value || '').trim().toLowerCase();
  const map = {
    home: 'home',
    shop: 'shop',
    news: 'blog',
    blog: 'blog',
    calendar: 'calendar',
    notices: 'notices',
    notice: 'notices',
    menu: 'menu-list',
    'menu-list': 'menu-list',
    mypage: 'mypage',
    profile: 'mypage'
  };
  return map[raw] || '';
}

function openPageFromNotificationTarget(target) {
  const page = normalizeOpenPageTarget(target);
  if (!page) return false;
  if (!_profile && page !== 'home') {
    openSetupModal(true);
    return true;
  }
  switchPage(page);
  return true;
}

function replaceCurrentWindowSearchParams(params) {
  const nextUrl = window.location.pathname + (params.toString() ? '?' + params.toString() : '');
  window.history.replaceState({}, document.title, nextUrl);
}

function getIncomingUrlSearchParams(rawUrl) {
  const text = String(rawUrl || '').trim();
  if (!text) return new URLSearchParams();
  try {
    return new URL(text).searchParams;
  } catch (e) { }
  const queryIndex = text.indexOf('?');
  if (queryIndex >= 0) {
    return new URLSearchParams(text.slice(queryIndex + 1));
  }
  if (text.includes('=')) {
    return new URLSearchParams(text);
  }
  return new URLSearchParams();
}

function shouldHandleIncomingUrl(rawUrl) {
  const urlText = String(rawUrl || '').trim();
  const now = Date.now();
  if (urlText && urlText === lastHandledIncomingUrl && (now - lastHandledIncomingUrlAt) < 5000) {
    return false;
  }
  lastHandledIncomingUrl = urlText;
  lastHandledIncomingUrlAt = now;
  return true;
}

function executeIncomingStampAction(options) {
  const opts = options || {};
  if (opts.showScanToast) {
    showToast('QRコードを読み取りました🎉');
  }
  if (_profile) {
    addStamp();
    switchPage('home');
  } else {
    showToast('まずはプロフィールを登録してください🌿');
  }
  if (typeof opts.afterHandled === 'function') {
    opts.afterHandled();
  }
}

function queueIncomingStampAction(options) {
  const opts = options || {};
  const delayMs = Math.max(0, Number(opts.delayMs || 0));
  setTimeout(function () {
    if (_profile && shouldRequirePasscodeLock() && !isPasscodeAuthenticated) {
      pendingIncomingStampAction = function () {
        executeIncomingStampAction(opts);
      };
      openPasscodeOverlay();
      showToast('パスコードを入力するとスタンプを反映します');
      return;
    }
    executeIncomingStampAction(opts);
  }, delayMs);
}

function flushPendingIncomingStampAction() {
  if (typeof pendingIncomingStampAction !== 'function') return;
  const action = pendingIncomingStampAction;
  pendingIncomingStampAction = null;
  action();
}

function processIncomingUrlParams(params, options) {
  const opts = options || {};
  const restorePage = normalizeAppPageName(params.get('restorePage'));
  if (restorePage) {
    clearPendingAppReloadTarget();
    clearPendingUpdateRestorePage();
    if (getActivePageName() !== restorePage && _profile) {
      switchPage(restorePage);
    }
    if (opts.cleanupWindowUrl) {
      params.delete('restorePage');
      replaceCurrentWindowSearchParams(params);
    }
    return;
  }
  const openTarget = params.get('open');
  if (openTarget) {
    setTimeout(function () {
      openPageFromNotificationTarget(openTarget);
    }, 400);
    if (opts.cleanupWindowUrl) {
      params.delete('open');
      replaceCurrentWindowSearchParams(params);
    }
    return;
  }
  if (params.get('action') === 'add_stamp') {
    if (!shouldHandleIncomingUrl(opts.rawUrl || params.toString())) {
      if (opts.cleanupWindowUrl) {
        params.delete('action');
        replaceCurrentWindowSearchParams(params);
      }
      return;
    }
    queueIncomingStampAction({
      delayMs: opts.delayMs == null ? 800 : opts.delayMs,
      showScanToast: !!opts.showScanToast,
      afterHandled: opts.cleanupWindowUrl ? function () {
        params.delete('action');
        replaceCurrentWindowSearchParams(params);
      } : null
    });
  }
}

// ===== URLパラメータからのスタンプ付与処理 =====
function checkUrlParams() {
  const params = new URLSearchParams(window.location.search);
  processIncomingUrlParams(params, {
    cleanupWindowUrl: true,
    rawUrl: window.location.href
  });
}

async function initNativeDeepLinkHandling() {
  if (nativeDeepLinkListenerReady) return;
  const appPlugin = window.Capacitor && Capacitor.Plugins ? Capacitor.Plugins.App : null;
  if (!appPlugin) return;
  nativeDeepLinkListenerReady = true;

  const handleNativeUrl = function (rawUrl, delayMs) {
    if (!rawUrl) return;
    processIncomingUrlParams(getIncomingUrlSearchParams(rawUrl), {
      rawUrl: rawUrl,
      delayMs: delayMs
    });
  };

  try {
    if (typeof appPlugin.addListener === 'function') {
      appPlugin.addListener('appUrlOpen', function (event) {
        handleNativeUrl(event && event.url, 250);
      });
    }
    if (typeof appPlugin.getLaunchUrl === 'function') {
      const launchData = await appPlugin.getLaunchUrl();
      handleNativeUrl(launchData && launchData.url, 250);
    }
  } catch (e) {
    console.error('native deep link init error:', e);
  }
}

// OneSignalの状態監視（後半の初期化ブロックでまとめて処理されるため、ここはコメントアウト）
/*
window.OneSignalDeferred = window.OneSignalDeferred || [];
OneSignalDeferred.push(function (OneSignal) { ... });
*/

// ネイティブ環境でのプッシュ状態同期
async function syncNativePushStatus() {
  const Push = await waitForCapacitorPushPlugin(2000);
  if (!Push) return;
  try {
    const perm = await Push.checkPermissions();
    if (perm.receive === 'granted') {
      if (getStoredPushPreference() === 'false') {
        updatePushUI('off');
      } else {
        localStorage.setItem(PUSH_ENABLED_STORAGE_KEY, 'true');
        updatePushUI('on');
      }
    } else {
      localStorage.setItem(PUSH_ENABLED_STORAGE_KEY, 'false');
      setStoredNativePushPlayerId('');
      setStoredNativePushToken('');
      updatePushUI('off');
    }
  } catch (e) {
    console.error('Native status sync error:', e);
  }
}
// 起動時とマイページ表示時に同期
syncNativePushStatus();

// 通知の有効/無効を切り替え
// ===== 通知がオフの方へのご案内（2026-12-06 院長のご依頼） =====
// これからはアプリを中心にお知らせをお届けするので、通知がオフの方に、開いたときに
// やさしくお声がけする。**強制はしない。**「今はしない」（または「わかりました」）で閉じ、2週間は出さない。
// 一度オンにした方・登録前の方・ほかの案内が出ているときには出さない。
const PUSH_INVITE_LAST_SHOWN_KEY = 'push_invite_last_shown_at';
const PUSH_INVITE_INTERVAL_MS = 14 * 24 * 60 * 60 * 1000;

// どの案内を出すか（2026-12-08 院長のご依頼で、オンにできない方にも案内を足した）
//   'offer'       … 「通知をオンにする」ボタンで、その場でオンにできる方
//   'add-to-home' … iPhone でブラウザから開いている方。ホーム画面に追加しないと通知が届かない
//   'settings'    … スマホ本体（ブラウザ）の設定で通知を断っている方。アプリのボタンではオンにできない
//   ''            … 案内しない（通知の仕組みが無い端末など）
function pushInviteKind() {
  if (isLikelyCapacitorRuntime()) return 'offer';
  const ua = (window.navigator && window.navigator.userAgent) || '';
  const isIos = /iPhone|iPad|iPod/.test(ua);
  const isStandalone = (window.matchMedia && window.matchMedia('(display-mode: standalone)').matches) ||
    (window.navigator && window.navigator.standalone === true);
  if (isIos && !isStandalone) return 'add-to-home';
  if (!('Notification' in window)) return '';
  if (Notification.permission === 'denied') return 'settings';
  return 'offer';
}

function buildPushSettingsGuide() {
  const ua = (window.navigator && window.navigator.userAgent) || '';
  if (/iPhone|iPad|iPod/.test(ua)) {
    return 'iPhone の「設定」アプリ →「通知」→\n「まゆみ助産院」を開き、\n「通知を許可」をオンにしてください。';
  }
  if (/Android/.test(ua)) {
    return 'スマホの「設定」→「アプリ」→\n「まゆみ助産院」（または Chrome）→「通知」を開き、\nオンにしてください。';
  }
  return 'お使いのブラウザの設定で、\nこのサイトの通知を「許可」にしてください。';
}

async function maybeInvitePushNotification() {
  try {
    if (isPushEnabled()) return;
    if (!_profile || !_profile.memberId) return;
    if (document.querySelector('.modal-bg.open')) return;
    const lastShown = Number(localStorage.getItem(PUSH_INVITE_LAST_SHOWN_KEY) || 0);
    if (Date.now() - lastShown < PUSH_INVITE_INTERVAL_MS) return;
    const kind = pushInviteKind();
    if (!kind) return;
    localStorage.setItem(PUSH_INVITE_LAST_SHOWN_KEY, String(Date.now()));
    const intro =
      'まゆみ助産院では、これからこのアプリを中心に、\n' +
      '休診日のお知らせ・イベントのご案内・新しい情報などを\nお届けしていきます。\n\n';
    if (kind === 'add-to-home') {
      // iPhone のブラウザでは通知が届かない。ホーム画面に追加した「アプリ」から開けば届く
      await showAppAlert(
        intro +
        'iPhone では、このページを「ホーム画面に追加」して、\nそこから開くと通知を受け取れます。\n\n' +
        '① Safari の下の共有ボタン（□に↑）を押す\n' +
        '②「ホーム画面に追加」を選ぶ\n' +
        '③ ホーム画面の「まゆみ助産院」から開き、\n　 マイページの「通知設定」でオンにする\n\n' +
        '※ LINE などから開いている方は、右下のメニューから\n「Safari で開く」を選んでから行ってください。',
        { title: '🔔 お知らせを受け取りませんか？', confirmLabel: 'わかりました' }
      );
      return;
    }
    if (kind === 'settings') {
      await showAppAlert(
        intro +
        '今は、スマホの設定で通知が「許可しない」に\nなっています。\n\n' +
        buildPushSettingsGuide() + '\n\n' +
        'オンにしたあと、アプリを開き直してください。',
        { title: '🔔 通知がオフになっています', confirmLabel: 'わかりました' }
      );
      return;
    }
    const accepted = await showAppConfirm(
      intro +
      '通知をオンにしていただくと、\n大切なお知らせを見逃さずに受け取れます。\n\n' +
      '通知はマイページの「通知設定」から\nいつでもオン・オフを変えられます。',
      {
        title: '🔔 お知らせを受け取りませんか？',
        confirmLabel: '通知をオンにする',
        cancelLabel: '今はしない'
      }
    );
    if (accepted) await togglePush();
  } catch (e) {
    console.error('push invite error:', e);
  }
}

async function togglePush() {
  const Push = await waitForCapacitorPushPlugin(4000);

  // ネイティブ環境 (Capacitor) の場合
  if (Push) {
    console.log('togglePush: Native environment detected (v2-debug)');
    try {
      if (isPushEnabled()) {
        const shouldDisable = await showAppConfirm('プッシュ通知をオフにしますか？', {
          title: '通知設定',
          confirmLabel: 'オフにする',
          cancelLabel: '戻る',
          confirmVariant: 'danger'
        });
        if (!shouldDisable) return;

        if (typeof Push.unregister === 'function') {
          try {
            await Push.unregister();
          } catch (unregisterError) {
            console.error('togglePush Native unregister error:', unregisterError);
          }
        }

        const unsubscribeResult = await postToGAS({
          type: 'unsubscribePush',
          playerId: getStoredNativePushPlayerId(),
          memberId: _profile && _profile.memberId ? _profile.memberId : '',
          pushToken: getStoredNativePushToken()
        });
        if (unsubscribeResult && unsubscribeResult.warning) {
          console.warn('unsubscribePush warning:', unsubscribeResult.warning);
        }

        await applyPushEnabledState(false, {
          clearNativePlayerId: true,
          clearNativeToken: true
        });
        showToast('通知をオフにしました');
        return;
      }

      let perm = await Push.checkPermissions();
      console.log('togglePush: current perm:', perm.receive);

      if (perm.receive !== 'granted') {
        perm = await Push.requestPermissions();
      }
      if (perm.receive === 'granted') {
        await Push.register();
        await applyPushEnabledState(true);
        showToast('通知を有効にしました！ ✅');
      } else {
        await applyPushEnabledState(false, { syncProfile: false });
        await showAppAlert('通知が許可されませんでした。\niPhoneの設定またはブラウザ設定で通知を許可してください。', {
          title: '通知設定',
          confirmLabel: '閉じる'
        });
      }
    } catch (e) {
      console.error('togglePush Native error:', e);
      showToast('エラーが発生しました');
    }
    return;
  }

  // Capacitor環境だと推測されるがプラグインが見つからない場合、1回だけ警告を出してWebフローへ。
  if (isLikelyCapacitorRuntime() && !Push) {
    console.warn('Native environment suspected but Push plugin not found. Falling back to Web/OneSignal...');
  }

  // Web環境 (OneSignal SDK) の場合
  console.log('togglePush: Web environment flow (v2-debug)');
  for (let i = 0; i < 30; i++) {
    if (window.OneSignalRef && window.OneSignalRef.Notifications) break;
    await new Promise(r => setTimeout(r, 100));
  }

  const OS = window.OneSignalRef;
  if (!OS || !OS.Notifications) {
    await handleNativeNotificationFallback();
    return;
  }

  try {
    const permissionGranted = await getOneSignalPermissionState(OS);
    const sub = getOneSignalPushSubscription(OS);
    if (!sub) {
      await handleNativeNotificationFallback();
      return;
    }

    console.log('togglePush: OneSignal available. Permission status:', permissionGranted);
    if (permissionGranted) {
      const isOn = !!sub.optedIn;
      console.log('togglePush: Current subscription status:', isOn);
      if (isOn) {
        const shouldOptOut = await showAppConfirm('プッシュ通知をオフにしますか？', {
          title: '通知設定',
          confirmLabel: 'オフにする',
          cancelLabel: '戻る',
          confirmVariant: 'danger'
        });
        if (shouldOptOut) {
          await syncWebPushState({
            oneSignal: OS,
            syncProfile: true,
            targetEnabled: false,
            reconcile: false
          });
          showToast('通知をオフにしました');
        }
      } else {
        console.log('togglePush: Opting in...');
        const enabled = await syncWebPushState({
          oneSignal: OS,
          syncProfile: true,
          targetEnabled: true,
          reconcile: false
        });
        if (enabled) {
          showToast('有効化しました！ ✅');
        } else {
          await showAppAlert('通知が許可されませんでした。\nSafariの設定を確認してください。', {
            title: '通知設定',
            confirmLabel: '閉じる'
          });
        }
      }
      return;
    }

    console.log('togglePush: Requesting initial permission...');
    await OS.Notifications.requestPermission();
    const finalStatus = await syncWebPushState({
      oneSignal: OS,
      syncProfile: true,
      targetEnabled: true,
      reconcile: false
    });
    console.log('togglePush: Permission result status:', finalStatus);
    if (finalStatus) {
      showToast('有効化しました！ ✅');
    } else {
      await showAppAlert('通知が許可されませんでした。\nSafariの設定を確認してください。', {
        title: '通知設定',
        confirmLabel: '閉じる'
      });
    }
  } catch (e) {
    console.error('togglePush Web error:', e);
    showToast('通知設定中にエラーが発生しました');
  }
}

async function handleNativeNotificationFallback() {
  // OneSignalが使えない場合（SDKエラーなど）の保険として、標準ブラウザ通知での切り替えを試みる
  if (isPushEnabled()) {
    await applyPushEnabledState(false, { syncProfile: false });
    showToast('通知設定（ブラウザ版）をオフにしました');
    return;
  }

  if (!('Notification' in window)) {
    showToast('通知が利用できません。ブラウザの設定で通知を許可してください。');
    return;
  }

  try {
    const perm = await Notification.requestPermission();
    if (perm === 'granted') {
      await applyPushEnabledState(true, { syncProfile: false });
      showToast('通知設定（ブラウザ版）をオンにしました！ ✅');
    } else {
      await applyPushEnabledState(false, { syncProfile: false });
      await showAppAlert('通知が許可されませんでした。\nブラウザの設定で通知（プッシュ通知）が許可されているか確認してください。', {
        title: '通知設定',
        confirmLabel: '閉じる'
      });
    }
  } catch (e) {
    console.error('Notification fallback error:', e);
    showToast('通知設定中にエラーが発生しました');
  }
}

// ※ 重複定義のため削除（3180行目付近に集約）

// ===== 初期化 (並列実行で高速化) =====
// ===== 入口を経由してから使っていただく設定 =====
// ログインしていない方は、アプリを開いた時点で入口へ移る。
// ログインは入口（/start/）だけで行い、このアプリでは会員登録もパスコードも聞かない。
// ログイン済みの方は、入口の記録からお名前を引き継ぐので何も聞かれない（ファイル冒頭を参照）。
const REQUIRE_LAUNCHER_LOGIN = true;

function shouldSendToLauncher() {
  let enabled = REQUIRE_LAUNCHER_LOGIN;
  try {
    if (localStorage.getItem('mayumi_require_login') === 'true') enabled = true;
  } catch (e) { /* プライベートモードでは読めない */ }
  if (!enabled) return false;
  try {
    const session = localStorage.getItem('mayumi_launcher_session');
    if (session && JSON.parse(session).role) return false;   // ログイン済み
  } catch (e) { /* 壊れていれば未ログイン扱い */ }
  return true;
}

async function initApp() {
  if (initAppStarted) return;
  initAppStarted = true;
  // 入口を通っていない方には、まずログインしていただく。
  if (shouldSendToLauncher()) {
    location.replace('start/');
    return;
  }
  await initSecureLocalStore();
  applyAccessibilitySettings();
  renderRetryQueueStatus();
  renderCurrentDeviceGuidance();

  // 最初に初回起動チェックを行い、UI（オンボーディング or ホーム）を表示する
  checkFirstLaunch();

  const versionGate = await ensureSupportedAppVersion();
  if (versionGate.blocked) {
    起動の伏せを解く_();
    return;
  }
  if (versionGate.needsWebUpdate) {
    await applyPendingAppUpdate();
    return;
  }

  // **待たずに、その場で数を出す。**（院長の希望 2026-09-20「開いたらすぐに正しい画面を」）
  //
  // 端末には前回の数が残っている。ふだんはそれが正しいので、すぐ出して構わない。
  // 食い違うのは**管理画面で数を訂正した直後だけ**で、そのときは下の取り直しで
  // 静かに書き換わる。めったに無いことのために、毎回みんなを待たせない。
  //
  // 設計図（index.html）の見本の数字は空にしてあるので、**間違った数が焼き付いて
  // 見えることはない**。出るのは端末に入っている本物の数だけ。
  updateStampUI();
  起動の伏せを解く_();

  // 取り直しは後ろで走らせる。違っていたら静かに書き換わる。
  loadStampRewards().catch(function () { /* 取れなくても、いま出ている数のままでよい */ });
  checkUrlParams();
  await initNativeDeepLinkHandling();

  // Capacitor環境 (iOS/Androidネイティブアプリ) の場合の通知設定
  (function () {
    let retryCount = 0;
    const maxRetries = 50; // 5 seconds total

    async function attemptInit() {
      console.log('Native Features: Checking for Capacitor... (Retry: ' + retryCount + ')');

      if (window.Capacitor && Capacitor.Plugins && Capacitor.Plugins.PushNotifications) {
        console.log('Native Features: Capacitor found! Initializing...');
        await runNativeInit();
      } else if (retryCount < maxRetries) {
        retryCount++;
        setTimeout(attemptInit, 100);
      } else {
        console.error('Native Features: Capacitor failure (Timeout 5s).');
      }
    }

    async function runNativeInit() {
      const { PushNotifications, Badge } = Capacitor.Plugins;

      PushNotifications.addListener('registration', async (token) => {
        console.log('--- CAPACITOR PUSH REGISTERED (v2-debug) ---');
        console.log('Push token: ' + token.value);
        setStoredNativePushToken(token.value);
        try {
          // OneSignal API への登録
          const payload = {
            app_id: "5f6e01a9-64ac-4cf6-9ea6-438a721d55fb",
            device_type: 0, // iOS
            identifier: token.value,
            language: 'ja',
            tags: {
              [ONE_SIGNAL_APP_SCOPE_KEY]: ONE_SIGNAL_APP_SCOPE_VALUE
            },
            test_type: 1 // Sandbox (Xcodeからのデバッグ実行時に必要)
          };
          console.log('OneSignal Registering Payload (v2-debug):', JSON.stringify(payload));

          const response = await fetch('https://onesignal.com/api/v1/players', {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify(payload)
          });
          const resData = await response.json();
          console.log('OneSignal API Response (v2-debug):', resData);
          const playerId = resData && resData.id ? String(resData.id) : '';
          if (playerId) {
            setStoredNativePushPlayerId(playerId);
          }
          await applyPushEnabledState(true, {
            subscriptionValue: playerId || token.value
          });
        } catch (e) {
          console.error('OneSignal API Registration Error (v2-debug):', e);
          await applyPushEnabledState(true, {
            subscriptionValue: token.value
          });
        }
      });

      PushNotifications.addListener('registrationError', (err) => {
        console.error('Push Registration Listener Error:', err);
      });

      try {
        let perm = await PushNotifications.checkPermissions();
        console.log('Current Native Perm:', perm.receive);

        if (perm.receive === 'granted') {
          if (getStoredPushPreference() === 'false') {
            if (typeof PushNotifications.unregister === 'function') {
              try {
                await PushNotifications.unregister();
                console.log('Native push kept disabled by saved preference');
              } catch (unregisterError) {
                console.error('Push unregister on init failed:', unregisterError);
              }
            }
            setStoredNativePushPlayerId('');
            setStoredNativePushToken('');
            updatePushUI('off');
          } else {
            await PushNotifications.register();
            console.log('Native Push Registration Call Sent');
          }
        } else if (perm.receive === 'prompt') {
          localStorage.setItem(PUSH_ENABLED_STORAGE_KEY, 'false');
          setStoredNativePushPlayerId('');
          setStoredNativePushToken('');
          updatePushUI('off');
          console.log('Native push permission prompt deferred until user taps the toggle');
        } else {
          localStorage.setItem(PUSH_ENABLED_STORAGE_KEY, 'false');
          setStoredNativePushPlayerId('');
          setStoredNativePushToken('');
          updatePushUI('off');
          console.warn('Native Push Permission not granted.');
        }
      } catch (e) {
        console.error('Push Initialization Exception:', e);
      }

      PushNotifications.addListener('pushNotificationReceived', async (n) => {
        console.log('Native Push Received:', n);
        showToast('通知を受信しました: ' + (n.title || '新しい通知'));
        refreshNoticeFeed().catch(function (error) {
          console.error('refreshNoticeFeed from native push error:', error);
        });
        try {
          // @capawesome/capacitor-badge スタイル
          const count = await Badge.get();
          await Badge.set({ count: (count.count || 0) + 1 });
        } catch (e) {
          console.error('Badge Update Exception:', e);
        }
      });

      PushNotifications.addListener('pushNotificationActionPerformed', async (action) => {
        console.log('Native Push Action:', action);
        try {
          await Badge.clear();
        } catch (e) { }
        const payload = action && action.notification && action.notification.data ? action.notification.data : {};
        const target = payload.openPage || payload.targetPage || payload.page || '';
        if (target) {
          setTimeout(function () {
            openPageFromNotificationTarget(target);
          }, 250);
        }
      });

      try {
        await Badge.set({ count: 0 });
        console.log('Badge cleared on startup (v2-debug)');
      } catch (e) { }
    }

    // 実行開始
    attemptInit();
  })();

  // データを並列で取得（確実に動作する個別ロード方式）
  fetchLatestManagedContent({
    refreshSupportFaq: true,
    refreshMenus: false,
    refreshOrderHistory: false
  }).then(() => {
    isDataLoaded = true;
    const initializedBaseline = ensureSeenBaselineInitialized();
    if (initializedBaseline) {
      renderBlogList('homeNewsList', 3);
      if (document.getElementById('page-blog').classList.contains('active')) renderDividedBlogList();
      if (document.getElementById('page-notices').classList.contains('active')) renderPushNotices();
      renderMenus();
      renderCalendarEventLists();
      loadProducts().catch(function (error) {
        console.error('loadProducts baseline refresh error:', error);
      });
    }
    updateNavBadges();
    // 通知がオフの方へのご案内。画面が落ち着いてから出す（2026-12-06）
    setTimeout(function () { maybeInvitePushNotification(); }, 1500);
    loadUserDevices().catch(function (error) {
      console.error('loadUserDevices error:', error);
    });
    syncCurrentDeviceSession({ silent: true }).catch(function (error) {
      console.error('syncCurrentDeviceSession init error:', error);
    });
    flushRetryQueue().catch(function (error) {
      console.error('flushRetryQueue init error:', error);
    });
  }).catch(e => console.error('Initial load error:', e));
}
initApp().catch(e => console.error('initApp error:', e));

// アプリ再表示時にデータを自動更新（タスクキル後の再起動対応）
let lastFetchTime = Date.now();
document.addEventListener('visibilitychange', function () {
  if (document.visibilityState === 'hidden') {
    appHiddenAt = Date.now();
    return;
  }

  if (document.visibilityState === 'visible') {
    if (needsRequiredPasscodeSetup()) {
      openMigrationModal();
      appHiddenAt = 0;
      return;
    }
    if (shouldRequirePasscodeLock() &&
      isPasscodeAuthenticated &&
      appHiddenAt &&
      (Date.now() - appHiddenAt) >= PASSCODE_RESUME_LOCK_DELAY_MS) {
      isPasscodeAuthenticated = false;
      openPasscodeOverlay();
    }
    appHiddenAt = 0;

    ensureSupportedAppVersion().then(function (versionGate) {
      if (versionGate && versionGate.blocked) {
        showToast('アプリの更新が必要です');
        return;
      }

      const elapsed = Date.now() - lastFetchTime;
      // 前回取得から1分以上経過していたら再取得
      if (elapsed > 60000) {
        lastFetchTime = Date.now();
        const activePageId = document.querySelector('.page.active')?.id || '';
        const fetchTask = activePageId === 'page-notices'
          ? refreshNoticeFeed()
          : fetchLatestManagedContent({
            refreshSupportFaq: true,
            refreshMenus: false,
            refreshOrderHistory: false
          });
        fetchTask.then(() => {
          isDataLoaded = true;
          updateNavBadges();
        }).catch(function () { });
      } else {
        // 1分以内でもバッジの再チェック（未読状態の維持）
        updateNavBadges();
      }

      syncCurrentDeviceSession({ silent: true }).catch(function (error) {
        console.error('syncCurrentDeviceSession resume error:', error);
      });
      flushRetryQueue().catch(function (error) {
        console.error('flushRetryQueue resume error:', error);
      });

      // アプリ復帰時にバッジをクリア (iOS用)
      if (window.Capacitor) {
        import('@capawesome/capacitor-badge').then(({ Badge }) => {
          Badge.clear().catch(e => console.error('Badge clear error on resume:', e));
        }).catch(e => console.error('Badge import error on resume:', e));
      }
    }).catch(function (e) {
      console.error('visibilitychange update check error:', e);
    });
  }
});

setInterval(function () {
  if (document.visibilityState !== 'visible' || !isDataLoaded) return;
  const activePageId = document.querySelector('.page.active')?.id || '';
  if (activePageId !== 'page-notices') return;

  const elapsed = Date.now() - lastFetchTime;
  if (elapsed <= 60000) return;

  lastFetchTime = Date.now();
  refreshNoticeFeed().then(function () {
    isDataLoaded = true;
    updateNavBadges();
  }).catch(function (e) {
    console.error('periodic notice feed refresh error:', e);
  });
}, 90000);

window.addEventListener('online', function () {
  flushRetryQueue().catch(function (error) {
    console.error('flushRetryQueue online error:', error);
  });
});

if ('serviceWorker' in navigator) {
  navigator.serviceWorker.addEventListener('controllerchange', function () {
    if (!appUpdateContext.needsReload) return;
    if (appUpdateContext.reloadTimerId) {
      clearTimeout(appUpdateContext.reloadTimerId);
      appUpdateContext.reloadTimerId = 0;
    }
    const pendingTarget = getPendingAppReloadTarget();
    clearPendingAppReloadTarget();
    if (pendingTarget) {
      window.location.href = pendingTarget;
      return;
    }
    const url = new URL(window.location.href);
    if (!url.searchParams.get('upd')) {
      url.searchParams.set('upd', Date.now());
      window.location.href = url.toString();
    }
  });
}



(async function () {
  const isNative = isLikelyCapacitorRuntime() ||
    String(window.location && window.location.href ? window.location.href : '').includes('localhost');

  if (!isNative) {
    // 1. OneSignal SDK の読み込み
    const script = document.createElement('script');
    script.src = "https://cdn.onesignal.com/sdks/web/v16/OneSignalSDK.page.js";
    script.async = true;
    document.head.appendChild(script);

    window.OneSignalDeferred = window.OneSignalDeferred || [];
    OneSignalDeferred.push(async function (OneSignal) {
      window.OneSignalRef = OneSignal;

      // --- 1. OneSignal 初期化 (パス自動検知版) ---
      const appBase = window.location.pathname.substring(0, window.location.pathname.lastIndexOf('/') + 1) || '/';
      console.log('OneSignal: Auto-detected base path:', appBase);

      OneSignal.init({
        appId: "5f6e01a9-64ac-4cf6-9ea6-438a721d55fb",
        serviceWorkerPath: appBase + 'OneSignalSDKWorker.js',
        serviceWorkerParam: { scope: appBase },
        allowLocalhostAsSecureOrigin: true,
      }).then(() => {
        console.log('OneSignal: Init Success!');
        return ensureOneSignalAppScope(OneSignal);
      }).catch(e => {
        console.error('OneSignal: Init Error:', e);
      }).finally(() => {
        syncWebPushState({
          oneSignal: OneSignal,
          syncProfile: false
        }).catch(err => {
          console.error('OneSignal: Initial push sync error:', err);
        });

        // 15秒おきに購読状態を同期
        const syncInterval = setInterval(async () => {
          try {
            await syncWebPushState({
              oneSignal: OneSignal,
              syncProfile: false
            });
          } catch (err) {
            console.error('OneSignal: Push sync error:', err);
          }
        }, 15000);

        setTimeout(() => clearInterval(syncInterval), 120000); // 2分間トライ
      });

      // イベントリスナーの集約
      OneSignal.Notifications.addEventListener("permissionChange", function (perm) {
        syncWebPushState({
          oneSignal: OneSignal,
          syncProfile: false,
          reconcile: false
        }).catch(err => {
          console.error('OneSignal: permissionChange sync error:', err, perm);
        });
      });
      OneSignal.User.PushSubscription.addEventListener("change", function (e) {
        syncWebPushState({
          oneSignal: OneSignal,
          syncProfile: false,
          reconcile: false
        }).catch(err => {
          console.error('OneSignal: subscriptionChange sync error:', err, e);
        });
      });
    });
  }
})();

let _qrScanning = false;
let _qrStream = null;
let _qrStarting = false;

async function openScannerModal() {
  if (typeof stampCount !== 'undefined' && stampCount >= 10) {
    showToast('10個達成！新しいカードを取得してください');
    return;
  }
  const permissionState = await getCameraPermissionState();
  if (permissionState === 'denied') {
    await showCameraPermissionRecoveryDialog('denied');
    return;
  }
  const shouldOpen = await showCameraPermissionRecoveryDialog(permissionState);
  if (!shouldOpen) return;
  const modal = document.getElementById('scannerModal');
  if (modal) modal.classList.add('open');
  await startScanner();
}

function closeScannerModal(e) {
  if (e) {
    if (e.currentTarget.id === 'scannerModal' || e.target.tagName.toLowerCase() === 'button') {
      const modal = document.getElementById('scannerModal');
      if (modal) modal.classList.remove('open');
      stopScanner();
    }
  } else {
    const modal = document.getElementById('scannerModal');
    if (modal) modal.classList.remove('open');
    stopScanner();
  }
}

async function startScanner() {
  if (_qrStarting) return;
  const video = document.getElementById('qr-video');
  const canvasElement = document.getElementById('qr-canvas');
  if (!video || !canvasElement) return;
  if (!navigator.mediaDevices || typeof navigator.mediaDevices.getUserMedia !== 'function') {
    showAppAlert('この端末ではカメラを起動できませんでした。\nブラウザまたは端末の設定をご確認ください。', {
      title: 'カメラを利用できません',
      confirmLabel: '閉じる'
    }).then(function () {
      closeScannerModal();
    });
    return;
  }
  const canvas = canvasElement.getContext('2d');
  const scanLine = document.getElementById('qr-scan-line');
  const permissionState = await getCameraPermissionState();

  if (permissionState === 'denied') {
    closeScannerModal();
    await showCameraPermissionRecoveryDialog('denied');
    return;
  }

  _qrStarting = true;
  _qrScanning = true;
  scanLine.style.display = 'block';
  scanLine.classList.add('scanning');

  navigator.mediaDevices.getUserMedia({ video: { facingMode: 'environment' } })
    .then(function (stream) {
      _qrStarting = false;
      _qrStream = stream;
      video.srcObject = stream;
      video.setAttribute('playsinline', true);
      video.play();
      requestAnimationFrame(tick);
    })
    .catch(async function (err) {
      console.error("Camera error:", err);
      _qrStarting = false;
      _qrScanning = false;
      if (scanLine) {
        scanLine.style.display = 'none';
        scanLine.classList.remove('scanning');
      }

      let helpMsg = 'カメラの起動に失敗しました。';
      const errorName = String(err && err.name || '');
      const isPermissionError = errorName === 'NotAllowedError' || errorName === 'PermissionDeniedError' || errorName === 'SecurityError';
      if (errorName === 'NotAllowedError' || errorName === 'PermissionDeniedError') {
        helpMsg = 'カメラの使用が許可されていません。\nこのあと表示される確認で「許可」を選ぶか、iPhone / Android の設定でブラウザまたはアプリのカメラを許可してください。';
      } else if (errorName === 'NotReadableError' || errorName === 'TrackStartError') {
        helpMsg = 'ほかのアプリでカメラを使用している可能性があります。\nほかのアプリを閉じてから、もう一度お試しください。';
      } else if (errorName === 'NotFoundError' || errorName === 'DevicesNotFoundError') {
        helpMsg = 'この端末で利用できるカメラが見つかりませんでした。';
      } else if (location.protocol !== 'https:') {
        helpMsg = '接続が保護されていないため、カメラを利用できません。\nHTTPSで開き直してください。';
      }

      if (isPermissionError) {
        closeScannerModal();
        const latestPermissionState = await getCameraPermissionState();
        const inferredState = latestPermissionState === 'unknown' ? 'denied' : latestPermissionState;
        const shouldRetry = await showCameraPermissionRecoveryDialog(inferredState);
        if (shouldRetry) {
          const modal = document.getElementById('scannerModal');
          if (modal) modal.classList.add('open');
          await startScanner();
        }
        return;
      }

      const shouldRetry = await showAppConfirm(helpMsg + '\n\nもう一度カメラを起動しますか？', {
        title: 'カメラを利用できません',
        confirmLabel: 'もう一度試す',
        cancelLabel: '閉じる'
      });

      if (shouldRetry) {
        await startScanner();
      } else {
        closeScannerModal();
      }
    });

  let frameCount = 0;
  function tick() {
    if (!_qrScanning) return;
    if (video.readyState === video.HAVE_ENOUGH_DATA) {
      frameCount++;
      if (frameCount % 3 === 0) { // Throttle processing rate
        canvasElement.height = video.videoHeight;
        canvasElement.width = video.videoWidth;
        canvas.drawImage(video, 0, 0, canvasElement.width, canvasElement.height);
        var imageData = canvas.getImageData(0, 0, canvasElement.width, canvasElement.height);

        if (typeof jsQR !== 'undefined') {
          var code = jsQR(imageData.data, imageData.width, imageData.height, {
            inversionAttempts: "dontInvert",
          });

          if (code && code.data.includes('action=add_stamp')) {
            _qrScanning = false;
            closeScannerModal();
            processIncomingUrlParams(getIncomingUrlSearchParams(code.data), {
              rawUrl: code.data,
              delayMs: 400,
              showScanToast: true
            });
            return;
          }
        }
      }
    }
    requestAnimationFrame(tick);
  }
}

function stopScanner() {
  _qrStarting = false;
  _qrScanning = false;
  const scanLine = document.getElementById('qr-scan-line');
  const video = document.getElementById('qr-video');
  if (scanLine) {
    scanLine.style.display = 'none';
    scanLine.classList.remove('scanning');
  }
  if (_qrStream) {
    _qrStream.getTracks().forEach(track => track.stop());
    _qrStream = null;
  }
  if (video) {
    try { video.pause(); } catch (e) { }
    video.srcObject = null;
  }
}

// メニュー一覧取得
async function loadMenus(options) {
  const container = document.getElementById('menuListContainer');
  const opts = options || {};
  if (!container && !opts.allowMissingContainer) return;

  if (container && !opts.silent) {
    container.innerHTML = '<div class="loading-wrap"><div class="spinner"></div></div>';
  }

  const res = await getFromGAS('getMenus');
  if (res && res.status === 'ok') {
    USER_MENUS = normalizeUserMenus(res.menus || []);

    // Add originalIndex to each menu to ensure detail modal always opens correct item
    USER_MENUS.forEach((m, idx) => {
      m.originalIndex = idx;
    });

    updateMenuCategoryFilter();
    if (container) renderMenus();
    if (document.getElementById('page-notices').classList.contains('active')) {
      renderPushNotices();
    }
  } else {
    if (container && !opts.silent) {
      container.innerHTML = '<div class="empty-state">読み込みに失敗しました</div>';
    }
  }
}

function normalizeUserMenus(items) {
  return (items || []).map(function (item) {
    const imageUrls = normalizeManagedImageList(item && (item.imageUrls || item.imageUrl));
    return {
      rowIdx: item && item.rowIdx,
      date: String(item && item.date || ''),
      updatedAt: String(item && item.updatedAt || item && item.date || ''),
      noticeListedAt: String(item && item.noticeListedAt || ''),
      name: String(item && item.name || ''),
      category: String(item && item.category || ''),
      imageUrl: imageUrls[0] || String(item && item.imageUrl || ''),
      imageUrls: imageUrls,
      description: String(item && item.description || ''),
      reservationStatus: String(item && item.reservationStatus || ''),
      noticeStatus: normalizeNoticeVisibilityStatus(item && item.noticeStatus),
      sortOrder: Number(item && item.sortOrder || 0)
    };
  }).filter(function (item) {
    return item.name;
  }).sort(function (a, b) {
    // 手動並び順が最優先
    if (a.sortOrder !== b.sortOrder) return b.sortOrder - a.sortOrder;
    // 同じ場合は更新日時順
    const timeA = new Date(a.updatedAt || a.date || 0).getTime();
    const timeB = new Date(b.updatedAt || b.date || 0).getTime();
    return timeB - timeA;
  });
}

const MENU_EVENT_CATEGORY = 'イベント';
const MENU_REGULAR_CATEGORY = '通常メニュー';
// カレンダー側で「イベント」として登録された予定を指すカテゴリ名
const CALENDAR_EVENT_CATEGORY = 'イベント';

// カテゴリ未設定のメニューは通常メニュー扱いにする。
function getMenuGroup(menu) {
  return String(menu && menu.category || '').trim() === MENU_EVENT_CATEGORY
    ? MENU_EVENT_CATEGORY
    : MENU_REGULAR_CATEGORY;
}

// 管理画面のカレンダー登録で選ばれた「対象メニュー」で結び付ける。
// メニュー名ではなく行番号を持つので、メニュー名を変えても紐づけは切れない。
function findNextMenuEventDate(menu) {
  const next = findNextMenuEvent(menu);
  return next ? next.dateKey : '';
}

// これからの開催のうち、お見せする1回（2026-11-22）。
// 予約システムとつながっている回は bookingState（open / full / closed）を持つ。受付中の回があればいちばん近い受付中の回、
// 無ければいちばん近い回（その状態が「満席」「受付停止」として出る）。つながっていない回は受付中として扱う（これまでどおり）。
function findNextMenuEvent(menu) {
  const menuRowIdx = Number(menu && menu.rowIdx || 0);
  if (!menuRowIdx) return null;
  const todayKey = formatCalendarDateKey(new Date());
  let firstAny = null;
  let firstOpen = null;
  (calendarData || []).forEach(function (event) {
    if (Number(event && event.menuRowIdx || 0) !== menuRowIdx) return;
    const dateKey = String(event && event.date || '').slice(0, 10);
    if (!dateKey || dateKey < todayKey) return;
    const state = String(event && event.bookingState || '');
    // 締切を過ぎた回（2026-11-23）。お申し込みはもうできないので、次の開催として出さない
    if (state === 'ended') return;
    const item = { dateKey: dateKey, state: state };
    if (!firstAny || dateKey < firstAny.dateKey) firstAny = item;
    if ((state === '' || state === 'open') && (!firstOpen || dateKey < firstOpen.dateKey)) firstOpen = item;
  });
  return firstOpen || firstAny;
}

// 予約は公式LINEで受け付ける。アプリからは確定できない。
const RESERVATION_LINE_URL = 'https://lin.ee/o2XfGzp';

// イベント・教室は、予約サイトで開催の回を選んで予約していただく（院長の依頼 2026-11-22）。
// LINE の中で開く入口（LIFF）なので、お客様の LINE でそのままログインされる。予約サイトの一覧に
// 「○月○日開催予定・予約受付中・予約する」が出る。
const EVENT_BOOKING_ON_SITE = false;
const RESERVATION_SITE_URL = 'https://liff.line.me/2011155691-7JvgSpyH/';

// 通常のメニュー（母乳外来・鍼灸整体・ビジリス・訪問診療）は、予約システムのそのメニューへ直接開く
// （院長 2026-12-18「メニュー一覧の各メニューからアプリから直接予約システムに飛べる」・同日「公開して」）。
// 管理画面のメニュー編集で「予約システムのメニュー」を結んだメニューだけ（reserveMenuId）。結んでいなければ公式LINE。
// 行き先は LIFF のうしろに go/menu/番号/ を付けたもの。LIFF はその道を予約サイトへそのまま渡す。
// go/menu/ はコースの選べるまとまり（母乳外来の初診・再診、鍼灸の30・45・60分）ならまとまりの画面へ送る。
// イベントは今まで通り EVENT_BOOKING_ON_SITE（false＝公式LINE）に従う
// **2027年4月までは false**（院長 2026-12-18「ポチコから予約をできるようにしているので4月までは LINE に」）。
// 4月に LINE と予約システムをつないで使い始める日に true にして公開する。結んだメニューはそのまま残してある
const MENU_BOOKING_ON_SITE = false;

function openReservationSite(path, event) {
  if (event) { event.stopPropagation(); event.preventDefault(); }
  const url = RESERVATION_SITE_URL + (path || '');
  const opened = window.open(url, '_blank', 'noopener');
  if (!opened) {
    window.location.href = url;
  }
}

function openMenuReservation(reserveMenuId, event) {
  const id = parseInt(reserveMenuId, 10);
  if (!id) { openReservationLine(event); return; }
  openReservationSite('go/menu/' + id + '/', event);
}

// マイページの「ご予約の確認・変更」→ 予約システムの「ご予約の一覧」
function openMyReservations(event) {
  openReservationSite('mine/', event);
}

function showReserveEntry() {
  const box = document.getElementById('reserveEntry');
  if (box) box.hidden = !MENU_BOOKING_ON_SITE;
}
document.addEventListener('DOMContentLoaded', showReserveEntry);

function openEventReservation(event) {
  if (event) { event.stopPropagation(); event.preventDefault(); }
  const opened = window.open(RESERVATION_SITE_URL, '_blank', 'noopener');
  if (!opened) {
    window.location.href = RESERVATION_SITE_URL;
  }
}

function openReservationLine(event) {
  // カード全体が詳細を開くようになっているため、ボタンのタップを伝えない
  if (event) { event.stopPropagation(); event.preventDefault(); }
  const opened = window.open(RESERVATION_LINE_URL, '_blank', 'noopener');
  if (!opened) {
    window.location.href = RESERVATION_LINE_URL;
  }
}

// 予約ボタンを出すかどうか。
// イベントは開催予定があるときだけ。通常メニューは管理画面で
// 「予約対象外」にした場合だけ隠す。未設定の古いメニューは出したままにする。
function shouldShowMenuReservationButton(menu) {
  if (getMenuGroup(menu) === MENU_EVENT_CATEGORY) {
    return isMenuAcceptingReservation(menu);
  }
  return String(menu && menu.reservationStatus || '').trim() !== '予約対象外';
}

// メニュー名の後ろに付く印。空のときに余白だけ残ると、その分だけ名前が入らなくなる。
function buildMenuNameBadgeMarkup(menu) {
  const parts = [];
  const unread = buildUnreadBadgeHtml('menu', menu);
  if (unread) parts.push(unread);
  if (isFavoriteKey(buildContentItemKey('menu', menu))) {
    parts.push('<span class="item-favorite-badge inline">★</span>');
  }
  return parts.length ? ' ' + parts.join(' ') : '';
}

// 予約するボタンの行き先。イベントは EVENT_BOOKING_ON_SITE に従う。
// 通常メニューは結んだ予約システムのメニューへ直接。結んでいなければ公式LINE
function menuReservationHandler(menu) {
  if (getMenuGroup(menu) === MENU_EVENT_CATEGORY) {
    return EVENT_BOOKING_ON_SITE ? 'openEventReservation(event)' : 'openReservationLine(event)';
  }
  const id = parseInt(menu && menu.reserveMenuId, 10);
  if (MENU_BOOKING_ON_SITE && id) return 'openMenuReservation(' + id + ', event)';
  return 'openReservationLine(event)';
}

function buildMenuReservationButtonMarkup(menu) {
  if (!shouldShowMenuReservationButton(menu)) return '';
  // イベントを予約サイトへ進めるのは、院長が始めると決めてから（2026-11-22「予約システムに飛ぶのはまだ」）。
  // それまでは全部公式LINE。始めるときは EVENT_BOOKING_ON_SITE を true にする
  return `
                <button type="button" class="menu-book-btn" onclick="${menuReservationHandler(menu)}">予約する</button>`;
}

// 受付中かどうかの判定は表示と絞り込みで共通にする。
// イベントはカレンダーの予定があるかで決まり、通常メニューは管理画面の設定に従う。
// 管理アプリで決めた予約受付ステータス（2026-11-24）。イベントでも「予約対象外」「満席」はこちらを優先する
function getMenuReservationStatus(menu) {
  return String(menu && menu.reservationStatus || '').trim();
}

function isMenuAcceptingReservation(menu) {
  if (getMenuGroup(menu) === MENU_EVENT_CATEGORY) {
    const status = getMenuReservationStatus(menu);
    if (status === '予約対象外' || status === '満席') return false;
    const next = findNextMenuEvent(menu);
    return !!next && (next.state === '' || next.state === 'open');
  }
  return String(menu && menu.reservationStatus || '').trim() === '予約受付中';
}

// イベントの受付状況はカレンダーの予定から決まる。
// 開催予定があれば「◯月◯日開催予定／予約受付中」、無ければ「予約対象外」。
function buildMenuScheduleMarkup(menu) {
  if (getMenuGroup(menu) !== MENU_EVENT_CATEGORY) {
    // 通常メニューは、管理アプリで決めた予約受付ステータスをそのまま出す（2026-11-24）
    const status = getMenuReservationStatus(menu);
    if (!status) return '';
    const closed = status === '予約受付中' ? '' : ' closed';
    return `
              <div class="menu-schedule">
                <span class="menu-schedule-status${closed}">${escapeHtml(status)}</span>
              </div>`;
  }
  const next = findNextMenuEvent(menu);
  const fixedStatus = getMenuReservationStatus(menu);
  if (!next || fixedStatus === '予約対象外') {
    return `
              <div class="menu-schedule">
                <span class="menu-schedule-status closed">予約対象外</span>
              </div>`;
  }
  const parts = next.dateKey.split('-');
  const label = `${Number(parts[1])}月${Number(parts[2])}日開催予定`;
  // 予約システムで止めた回は「受付停止」、定員になった回は「満席」（2026-11-22）
  const isFull = next.state === 'full' || fixedStatus === '満席';
  const statusText = isFull ? '満席' : next.state === 'closed' ? '受付停止' : '予約受付中';
  const statusClass = isFull || next.state === 'closed' ? ' closed' : '';
  return `
              <div class="menu-schedule">
                <span class="menu-schedule-date">${escapeHtml(label)}</span>
                <span class="menu-schedule-status${statusClass}">${statusText}</span>
              </div>`;
}

function renderMenus() {
  const container = document.getElementById('menuListContainer');
  if (!container) return;

  const filterVal = document.getElementById('menuCategoryFilter') ? document.getElementById('menuCategoryFilter').value : '全て';

  const acceptingOnlyEl = document.getElementById('menuAcceptingOnly');
  const acceptingOnly = !!(acceptingOnlyEl && acceptingOnlyEl.checked);

  let filteredMenus = USER_MENUS;
  if (filterVal !== '全て') {
    filteredMenus = filteredMenus.filter(function (m) {
      return String(m.category || '').trim() === filterVal;
    });
  }
  if (acceptingOnly) {
    filteredMenus = filteredMenus.filter(isMenuAcceptingReservation);
  }

  if (filteredMenus.length === 0) {
    const message = acceptingOnly
      ? '現在ご予約を受け付けているメニューはありません'
      : '該当するメニューはありません';
    container.innerHTML = `<div class="empty-state">${message}</div>`;
    return;
  }

  // イベントを先に、通常メニューを後に並べ、それぞれ見出しを付ける
  const groups = [MENU_EVENT_CATEGORY, MENU_REGULAR_CATEGORY]
    .map(function (groupName) {
      return { name: groupName, items: filteredMenus.filter(function (m) { return getMenuGroup(m) === groupName; }) };
    })
    .filter(function (group) { return group.items.length > 0; });

  let html = '';
  groups.forEach(group => {
    if (groups.length > 1) {
      html += `<h3 class="menu-group-heading">${escapeHtml(group.name)}</h3>`;
    }
    group.items.forEach(m => {
    html += `
          <div class="news-item" onclick="openMenuDetail(${m.originalIndex})" style="padding:15px; border-radius:16px; margin-bottom:15px; box-shadow:0 4px 12px rgba(0,0,0,0.05); background:#fff; border:1px solid #f0ede8; cursor:pointer; display:flex; align-items:center; gap:15px;">
            ${m.imageUrl ?
        `<img src="${getContentDisplayImageUrl(m.imageUrl)}" class="menu-list-thumb" alt="${escapeHtml(m.name || 'メニュー画像')}">` :
        `<div class="menu-list-thumb-empty" style="background:var(--bg-gray); border-radius:10px; flex-shrink:0; display:flex; align-items:center; justify-content:center; color:var(--text-light); font-size:24px;">🍴</div>`
      }
            <div class="menu-card-body">
              <div class="menu-card-line">
                <span class="menu-card-category">${escapeHtml(m.category || '')}</span>
                ${buildMenuScheduleMarkup(m)}
              </div>
              <div class="menu-card-line">
                <h3 class="menu-card-name">${escapeHtml(m.name || '')}${buildMenuNameBadgeMarkup(m)}</h3>
                ${buildMenuReservationButtonMarkup(m)}
              </div>
            </div>
            <div style="color:var(--text-light); font-size:18px; margin-left:5px; flex-shrink:0;">›</div>
          </div>
        `;
    });
  });
  container.innerHTML = html;
}

function openMenuDetail(idx) {
  const m = USER_MENUS[idx];
  if (!m) return;
  markContentItemSeen('menu', m);

  const imageHtml = buildDetailImageGalleryHtml(m.imageUrls || m.imageUrl, m.name || 'Menu Image', 'margin-bottom:20px;');

  const formattedDesc = renderManagedTextHtml(m.description || '', {
    inlineImageClass: 'blog-inline-image blog-inline-image--detail',
    inlineImageAlt: (m.name || 'メニュー画像')
  }) || '概要説明はありません。';

  document.getElementById('menuDetailContent').innerHTML = `
        <div style="margin-bottom:12px;">
          <span class="blog-detail-cat">${escapeHtml(m.category || 'メニュー')}</span>
        </div>
        <div class="blog-detail-title" style="margin-bottom:16px;">${escapeHtml(m.name || '')}</div>
        ${imageHtml}
        <div class="blog-detail-body managed-rich-text" style="font-size:15px; line-height:1.8; color:var(--text-main);">${formattedDesc}</div>
        ${shouldShowMenuReservationButton(m) ? `<button type="button" class="btn primary" style="margin-top:16px;" onclick="${menuReservationHandler(m)}">📅 このメニューを予約する</button>` : ''}
        <div style="margin-top:14px;">${buildFavoriteActionMarkup('menu', m)}</div>
      `;
  renderMenus();
  updateNavBadges();
  openModal('menuDetailModal');
}

/**
 * 「天然だし調味粉」専用の価格計算ロジック (アプリ用)
 */
function isDashiProductName(name) {
  const text = String(name || '').trim();
  return text === '天然だし調味粉' || text === '天然だし調理粉';
}

function calculateDashiPricing(qty) {
  const count = Math.max(0, Number(qty) || 0);
  if (count <= 0) return { totalRevenue: 0, avgUnitPrice: 2980 };

  let totalRevenue = 0;
  if (count <= 2) {
    totalRevenue = 2380 * count;
  } else if (count === 3) {
    totalRevenue = (2380 * 2) + 2235;
  } else if (count === 4) {
    totalRevenue = (2380 * 3) + 2086;
  } else if (count === 5) {
    totalRevenue = (2380 * 4) + 1937;
  } else {
    totalRevenue = 2235 * count;
  }

  return {
    totalRevenue: totalRevenue,
    avgUnitPrice: totalRevenue / count
  };
}

// **描く前に、出す画面を決めておく**（2026-09-21）。
// initApp は端末の記録を読むのに少し待つ作りで、そのあいだ「どの画面も選ばれていない」
// 状態で描かれていた。枠だけが出て、少し後に中身が現れる。これがちらつきの正体。
// ここは待たずにその場で終わるので、描く前に間に合う。
// （設計図では最初からホームを選んである。前に見ていた画面が別なら、ここで入れ替える）
try {
  if (_profile) {
    var 出す画面 = getPreferredStartupPage();
    if (出す画面 && 出す画面 !== 'home') activatePageSilently(出す画面);
  }
} catch (e) { /* ここで止まっても、initApp があとで選び直す */ }

if (document.readyState === 'loading') { document.addEventListener('DOMContentLoaded', initApp); } else { initApp(); }
