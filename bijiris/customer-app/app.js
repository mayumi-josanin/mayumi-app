const CUSTOMER_KEY = "mayumi_survey_customer";
const DRAFTS_KEY = "mayumi_survey_drafts";
const PENDING_KEY = "mayumi_survey_pending_submission";
const TICKET_CARD_OVERRIDE_KEY = "mayumi_survey_ticket_card_overrides";
const BIJIRIS_FAVORITES_KEY = "mayumi_bijiris_favorites";
const BIJIRIS_READER_STATE_KEY = "mayumi_bijiris_reader_state";
const PUSH_ENABLED_STORAGE_KEY = "mayumi_customer_push_enabled";
const PUSH_APP_ID_STORAGE_KEY = "mayumi_customer_push_app_id";
// サーバーへ送った通知設定の内容。同じ内容なら送り直さない。
const PUSH_SYNC_SIGNATURE_KEY = "mayumi_customer_push_synced";
const PHOTO_FILE_LIMIT = 6;
const PHOTO_MAX_SIZE = 1400;
const PHOTO_JPEG_QUALITY = 0.74;
const RESPONSE_EDIT_WINDOW_MS = 24 * 60 * 60 * 1000;
const TICKET_CARD_ACQUIRE_COOLDOWN_MS = 24 * 60 * 60 * 1000;
const BIJIRIS_NEW_BADGE_DAYS = 7;
const BIJIRIS_HISTORY_LIMIT = 8;
const APP_VERSION = "20260603-01";
const CACHE_PREFIX = "mayumi-customer-survey-";
// **sw.js の CACHE_NAME と必ず同じにする。**（npm run check で確かめる）
// ここが古いままだと、下の pruneAppCaches() が「いまの保存」まで古いものとして消し、
// 開くたびにネットから取り直すことになる（2026-12-06 まで v180 のままだった）。
const ACTIVE_CACHE_NAME = "mayumi-customer-survey-v190";
const AUTO_CACHE_MAINTENANCE_INTERVAL_MS = 6 * 60 * 60 * 1000;
const AUTO_CACHE_MAINTENANCE_KEY = "mayumi_customer_cache_maintenance_at";
// 前回開いたときの中身。Apps Script は応答までに数秒かかるので、
// それを待つ間じゅう「読み込み中です。」だけが出ているのを避ける。
// 先に前回の内容を出し、返ってきたら差し替える。
const LAST_SNAPSHOT_KEY = "mayumi_customer_last_snapshot";
const SNAPSHOT_MAX_AGE_MS = 7 * 24 * 60 * 60 * 1000;
const DEFAULT_ONESIGNAL_APP_ID = "88023099-c99e-44c6-9f7c-2ef08d363768";
const ONE_SIGNAL_APP_SCOPE_KEY = "app_scope";
const ONE_SIGNAL_APP_SCOPE_VALUE = "mayumi_bijiris";
const SESSION_SURVEY_ID = "survey_bijiris_session";
const SESSION_TYPE_QUESTION_ID = "q_bijiris_session_type";
const SESSION_TICKET_PLAN_QUESTION_ID = "q_bijiris_session_ticket_plan";
const SESSION_TICKET_SHEET_QUESTION_ID = "q_bijiris_session_ticket_sheet";
const SESSION_TICKET_ROUND_QUESTION_ID = "q_bijiris_session_ticket_round";
const SESSION_TREATMENT_COUNT_QUESTION_ID = "q_bijiris_session_treatment_count";
const LEGACY_SESSION_MONITOR_PHOTOS_QUESTION_ID = "q_bijiris_session_monitor_photos";
const LEGACY_SESSION_TICKET_END_PHOTOS_QUESTION_ID = "q_bijiris_session_ticket_end_photos";
const SESSION_MONITOR_PHOTOS_QUESTION_IDS = [
  "q_bijiris_session_monitor_photos_6",
  "q_bijiris_session_monitor_photos_10",
  LEGACY_SESSION_MONITOR_PHOTOS_QUESTION_ID,
];
const SESSION_TICKET_END_PHOTOS_QUESTION_IDS = [
  "q_bijiris_session_ticket_end_photos_6",
  "q_bijiris_session_ticket_end_photos_10",
  LEGACY_SESSION_TICKET_END_PHOTOS_QUESTION_ID,
];
const SESSION_CONCERN_QUESTION_ID = "q_bijiris_session_concern";
const SESSION_CONCERN_OTHER_QUESTION_ID = "q_bijiris_session_concern_other";
const SESSION_CONCERN_OTHER_OPTION = "その他（長文）";
const SESSION_LIFE_CHANGES_QUESTION_ID = "q_bijiris_session_life_changes";
const SESSION_LIFE_CHANGES_OTHER_QUESTION_ID = "q_bijiris_session_life_changes_other";
const TICKET_END_SURVEY_ID = "survey_bijiris_ticket_end";
const BIJIRIS_RECOMMENDATION_TOPICS = [
  {
    id: "toilet",
    answerTerms: ["トイレ", "尿", "尿もれ", "尿意", "夜中", "パッド", "くしゃみ", "咳"],
    postTerms: ["トイレ", "尿", "尿もれ", "頻尿", "夜間", "尿意", "咳", "くしゃみ", "パッド"],
  },
  {
    id: "pelvic",
    answerTerms: ["骨盤", "骨盤底筋", "体幹", "インナーマッスル", "内側", "締める感覚"],
    postTerms: ["骨盤", "骨盤底筋", "体幹", "インナー", "内側", "支える力"],
  },
  {
    id: "belly",
    answerTerms: ["お腹", "下腹", "便秘", "便通", "ぽっこり"],
    postTerms: ["お腹", "下腹", "便秘", "便通", "腹圧", "ぽっこり"],
  },
  {
    id: "posture",
    answerTerms: ["姿勢", "猫背", "反り腰", "立ち姿", "歩き方"],
    postTerms: ["姿勢", "猫背", "反り腰", "立ち方", "歩き方"],
  },
  {
    id: "lower-body",
    answerTerms: ["下半身", "股関節", "お尻", "ヒップ", "太もも", "腰"],
    postTerms: ["下半身", "股関節", "お尻", "ヒップ", "太もも", "腰"],
  },
  {
    id: "postpartum-aging",
    answerTerms: ["産後", "出産後", "年齢", "更年期", "予防", "将来"],
    postTerms: ["産後", "出産後", "年齢", "更年期", "予防", "将来"],
  },
  {
    id: "daily-life",
    answerTerms: ["外出", "旅行", "移動", "会議", "授業", "運動", "抱っこ", "日常"],
    postTerms: ["外出", "旅行", "移動", "会議", "授業", "運動", "抱っこ", "日常"],
  },
  {
    id: "self-care",
    answerTerms: ["セルフケア", "呼吸", "ストレッチ", "整える"],
    postTerms: ["セルフケア", "呼吸", "ストレッチ", "整える", "ホームケア"],
  },
];
const LEGACY_TICKET_INFO_QUESTION_IDS = {
  size: "q_ticket_end_ticket_size",
  sheet: "q_ticket_end_ticket_sheet",
  round: "q_ticket_end_ticket_round",
};
const TICKET_END_COUNT_QUESTION_ID = LEGACY_TICKET_INFO_QUESTION_IDS.size;
const TICKET_END_SHEET_QUESTION_ID = LEGACY_TICKET_INFO_QUESTION_IDS.sheet;
const TICKET_END_ROUND_QUESTION_ID = LEGACY_TICKET_INFO_QUESTION_IDS.round;
const MEASUREMENT_METRICS = [
  { key: "waist", label: "ウエスト", color: "#c95f50", unit: "cm" },
  { key: "hip", label: "ヒップ", color: "#4e8c73", unit: "cm" },
  { key: "thighRight", label: "太もも右", color: "#c78a2c", unit: "cm" },
  { key: "thighLeft", label: "太もも左", color: "#6e7fba", unit: "cm" },
];
const MEASUREMENT_PERIOD_OPTIONS = [
  { value: "1m", label: "過去1ヶ月" },
  { value: "6m", label: "過去半年" },
  { value: "1y", label: "過去1年" },
  { value: "all", label: "全期間" },
];
const DEFAULT_MEASUREMENT_VISIBILITY = {
  waist: true,
  hip: true,
  thighRight: true,
  thighLeft: true,
  whr: true,
};
const BIJIRIS_CONCERN_GUIDES = [
  {
    id: "female",
    label: "女性",
    groups: [
      {
        id: "female-pelvic-floor",
        label: "産後女性を含む骨盤底筋まわりのお悩み",
        concerns: [
          { id: "female-01", label: "産後の骨盤底筋のゆるみ感が気になる", terms: ["産後", "骨盤底筋", "ゆるみ"] },
          { id: "female-02", label: "くしゃみ、咳、大笑いでヒヤッとする", terms: ["くしゃみ", "咳", "尿もれ"] },
          { id: "female-03", label: "骨盤まわりを土台からケアしたい", terms: ["骨盤", "土台", "ケア"] },
        ],
      },
      {
        id: "female-toilet",
        label: "トイレまわりのお悩み",
        concerns: [
          { id: "female-04", label: "尿漏れが気になる", terms: ["尿もれ", "トイレ"] },
          { id: "female-05", label: "頻尿が気になる", terms: ["頻尿", "尿意"] },
          { id: "female-06", label: "急な尿意が気になる", terms: ["急な尿意", "尿意", "トイレ"] },
          { id: "female-07", label: "便秘がち", terms: ["便秘", "便通", "お腹"] },
          { id: "female-08", label: "お通じのリズムが気になる", terms: ["お通じ", "便通", "排便"] },
        ],
      },
      {
        id: "female-body-shape",
        label: "体型・見た目のお悩み",
        concerns: [
          { id: "female-09", label: "産後のぽっこりお腹が気になる", terms: ["産後", "ぽっこり", "お腹"] },
          { id: "female-10", label: "年齢とともに体型の変化が気になる", terms: ["年齢", "体型", "変化"] },
          { id: "female-11", label: "下半身太りが気になる", terms: ["下半身", "太もも", "ヒップ"] },
          { id: "female-12", label: "ヒップの下垂が気になる", terms: ["ヒップ", "下垂", "ヒップアップ"] },
        ],
      },
      {
        id: "female-posture",
        label: "姿勢・日常動作のお悩み",
        concerns: [
          { id: "female-13", label: "産後に姿勢が崩れやすくなった", terms: ["産後", "姿勢", "猫背"] },
          { id: "female-14", label: "抱っこや家事で下腹や骨盤まわりが気になる", terms: ["抱っこ", "家事", "骨盤"] },
          { id: "female-15", label: "姿勢を整えたい", terms: ["姿勢", "立ち方", "歩き方"] },
        ],
      },
      {
        id: "female-delicate",
        label: "デリケートゾーンまわりのお悩み",
        concerns: [
          { id: "female-16", label: "デリケートゾーンのケアを意識したい", terms: ["デリケート", "ケア", "骨盤底筋"] },
          { id: "female-17", label: "膣トレを始めてみたい", terms: ["膣トレ", "骨盤底筋", "インナー"] },
        ],
      },
      {
        id: "female-circulation",
        label: "冷え・巡りのお悩み",
        concerns: [
          { id: "female-18", label: "冷えやすさが気になる", terms: ["冷え", "巡り", "むくみ"] },
        ],
      },
    ],
  },
  {
    id: "male",
    label: "男性",
    groups: [
      {
        id: "male-toilet",
        label: "トイレまわりのお悩み",
        concerns: [
          { id: "male-01", label: "頻尿が気になる", terms: ["頻尿", "トイレ", "尿意"] },
          { id: "male-02", label: "ちょい漏れが気になる", terms: ["ちょい漏れ", "尿もれ", "排尿"] },
          { id: "male-03", label: "急な尿意で不安がある", terms: ["急な尿意", "尿意", "トイレ"] },
          { id: "male-04", label: "トイレ悩みをケアしたい", terms: ["トイレ", "ケア", "骨盤底筋"] },
        ],
      },
      {
        id: "male-delicate",
        label: "デリケートなお悩み",
        concerns: [
          { id: "male-05", label: "EDケアを意識したい", terms: ["ED", "デリケート", "骨盤底筋"] },
          { id: "male-06", label: "デリケートなお悩みを人知れずケアしたい", terms: ["デリケート", "人知れず", "ケア"] },
        ],
      },
      {
        id: "male-posture",
        label: "姿勢・骨盤まわりのお悩み",
        concerns: [
          { id: "male-07", label: "長時間の座り仕事で骨盤まわりが気になる", terms: ["座り仕事", "骨盤", "姿勢"] },
          { id: "male-08", label: "猫背や前かがみ姿勢が気になる", terms: ["猫背", "前かがみ", "姿勢"] },
          { id: "male-09", label: "腰まわりの違和感が気になる", terms: ["腰", "骨盤", "違和感"] },
        ],
      },
      {
        id: "male-lower-body",
        label: "下半身・体型のお悩み",
        concerns: [
          { id: "male-10", label: "下半身の筋力低下が気になる", terms: ["下半身", "筋力", "太もも"] },
          { id: "male-11", label: "ヒップラインの崩れが気になる", terms: ["ヒップ", "ライン", "お尻"] },
          { id: "male-12", label: "むくみや冷えが気になる", terms: ["むくみ", "冷え", "巡り"] },
          { id: "male-13", label: "運動不足が気になる", terms: ["運動不足", "下半身", "体幹"] },
          { id: "male-14", label: "筋トレが続かない", terms: ["筋トレ", "ホームケア", "セルフケア"] },
        ],
      },
    ],
  },
];

function parseLaunchRoute() {
  try {
    const params = new URLSearchParams(window.location.search);
    return {
      page: String(params.get("page") || "").trim(),
      postId: String(params.get("postId") || "").trim(),
    };
  } catch {
    return {
      page: "",
      postId: "",
    };
  }
}

const SESSION_CONCERN_CATEGORIES = [
  {
    id: "toilet",
    label: "【トイレ・デリケートなお悩み】",
    options: [
      "咳やくしゃみ、大笑いをした時に少し気になることがある",
      "ジャンプや運動、重いものを持った時に気になることがある",
      "急にトイレに行きたくなり、間に合うか不安になることがある",
      "以前よりトイレが近くなった気がする",
      "夜中にトイレで目が覚めることがある",
      "外出先でトイレの場所が気になりやすい",
      "トイレのあとも、すっきりしない感じがある",
      "尿の出が弱い、出にくいと感じることがある",
      "トイレに時間がかかることがある",
      "ナプキンやパッドが手放せず不安を感じることがある",
    ],
  },
  {
    id: "belly",
    label: "【お腹まわり・便通のお悩み】",
    options: [
      "便秘が気になる",
      "すっきり出にくいと感じることがある",
      "お腹に力を入れにくい感じがある",
      "下腹が張りやすい",
      "下腹ぽっこりが気になる",
      "お腹まわりの支えが弱くなった気がする",
      "インナーマッスルの衰えが気になる",
      "お腹まわりをすっきり整えたい",
      "お腹の奥に力が入りにくい感じがある",
      "体の内側から支えられていない感じがある",
    ],
  },
  {
    id: "pelvic",
    label: "【骨盤まわり・内側の筋力のお悩み】",
    options: [
      "骨盤まわりが不安定に感じる",
      "骨盤底筋をうまく使えていない気がする",
      "締める感覚がわかりにくい",
      "自分では鍛えにくい部分をケアしたい",
      "体の内側の支える力が弱くなった気がする",
      "体幹の弱さが気になる",
      "出産後から骨盤まわりの変化が気になる",
      "年齢とともに筋力の低下を感じる",
      "将来のために早めにケアしておきたい",
      "骨盤の底から支える感覚を取り戻したい",
    ],
  },
  {
    id: "posture",
    label: "【姿勢・体型のお悩み】",
    options: [
      "姿勢の崩れが気になる",
      "猫背が気になる",
      "反り腰が気になる",
      "立ち姿をきれいに見せたい",
      "歩き方や姿勢を整えたい",
      "下腹ぽっこりが気になる",
      "ヒップラインの変化が気になる",
      "ヒップアップしたい",
      "体のラインをすっきり整えたい",
      "無理なく体の土台から整えたい",
    ],
  },
  {
    id: "lower-body",
    label: "【腰まわり・下半身のお悩み】",
    options: [
      "腰まわりに負担を感じやすい",
      "股関節まわりが硬く感じる",
      "お尻の筋肉をうまく使えていない気がする",
      "太ももばかり疲れやすい",
      "長時間立っているとつらい",
      "歩くと疲れやすい",
      "階段の上り下りが気になる",
      "下半身の筋力低下が気になる",
      "下半身を安定させたい",
      "お尻や骨盤まわりをしっかり使えるようになりたい",
    ],
  },
  {
    id: "postpartum-aging",
    label: "【産後・年齢による変化】",
    options: [
      "出産後から体の変化が気になっている",
      "出産後から骨盤まわりが不安定に感じる",
      "出産後、お腹やお尻まわりが戻りにくいと感じる",
      "以前より体を支える力が弱くなった気がする",
      "年齢とともに変化を感じるようになった",
      "更年期以降、トイレや骨盤まわりの悩みが増えた",
      "今は大きな悩みはないが、予防として始めたい",
      "将来のために骨盤底筋ケアを取り入れたい",
      "出産後、咳や抱っこで気になることが増えた",
      "これから先の体の変化に備えて整えておきたい",
    ],
  },
  {
    id: "daily-life",
    label: "【日常生活で気になること】",
    options: [
      "外出や旅行の時に少し不安がある",
      "長時間の移動が気になる",
      "会議や授業中にトイレが気になることがある",
      "運動や趣味を思いきり楽しみにくい",
      "ジャンプやランニングを控えることがある",
      "重い荷物を持つ時に不安がある",
      "お子さまの抱っこなどで気になることがある",
      "夜ぐっすり眠りたい",
      "日常のちょっとした動作に不安がある",
      "トイレを気にせず過ごせる時間を増やしたい",
    ],
  },
];

const appState = {
  customer: normalizeCustomerProfile(loadLocal(CUSTOMER_KEY, { name: "", nameKana: "", historyMatchMode: "device" })),
  drafts: loadLocal(DRAFTS_KEY, {}),
  pendingSubmission: loadLocal(PENDING_KEY, null),
  ticketCardOverride: normalizeActiveTicketCardOverride(loadLocal(TICKET_CARD_OVERRIDE_KEY, null)),
  serverTicketCard: null,
  serverTicketStampAdjustment: 0,
  // 期間中のモニターの方か（サーバーの顧客の形の monitorActive。院長 2026-11-30）
  monitorActive: false,
  // 計測写真一覧（サーバーの顧客の形の measurementPhotos。管理画面の「計測写真」と同じもの。院長 2026-12-07）。
  // 届いていなければ null（そのときは前のとおり、アンケートの回答に付いた写真から作る）
  measurementPhotoDays: null,
  // モニターを終えた方の回数券の特別料金（サーバーの monitor_discount が決める。院長 2026-12-03）。対象外は null
  monitorDiscount: null,
  // モニターの募集とこの方のお申し込みの状態（サーバーの monitor_apply。院長 2026-12-03）。募集が無ければ null
  monitorRecruit: null,
  // キャンペーンのボタン（サーバーの campaign_buttons。院長 2026-12-04）。出す期間中のものだけ届く
  campaignButtons: [],
  bijirisFavoritesByCustomer: loadLocal(BIJIRIS_FAVORITES_KEY, {}),
  bijirisReaderStateByCustomer: loadLocal(BIJIRIS_READER_STATE_KEY, {}),
  surveys: [],
  history: [],
  measurements: [],
  // 院長が「出す」にした分析シート（2026-11-15）。見る口の URL は15分で切れるので、時刻も持つ
  analysisSheets: [],
  analysisSheetsLoadedAt: 0,
  analysisSheetsError: "",
  bijirisPosts: [],
  publicInfo: {
    dataPolicyText: "",
    requireConsent: true,
    consentText: "",
    milestoneRewardConfig: { enabled: true, milestones: [] },
    campaignStampEnabled: true,
    version: "",
    pushAppId: "",
  },
  selectedSurveyId: "",
  installPrompt: null,
  panelMode: "form",
  confirmPayload: null,
  editingResponseId: "",
  lastSubmittedResponse: null,
  lastSubmissionWasEdit: false,
  historySurveyId: "",
  historyResponseId: "",
  historyLoading: false,
  historyLoadError: "",
  ticketAcquirePending: false,
  selectedBijirisPostId: "",
  selectedBijirisCategory: "all",
  selectedBijirisCategoryPath: [],
  selectedBijirisConcernAudience: BIJIRIS_CONCERN_GUIDES[0].id,
  selectedBijirisConcernId: "",
  bijirisSearchQuery: "",
  showFavoriteBijirisOnly: false,
  showReadLaterBijirisOnly: false,
  showUnreadBijirisOnly: false,
  bijirisLoading: false,
  bijirisLoadError: "",
  // カテゴリは複数同時に開ける。値は開いているカテゴリIDの配列。
  concernOpenCategoriesByQuestion: {},
  selectedMeasurementPeriod: "6m",
  measurementMetricVisibility: { ...DEFAULT_MEASUREMENT_VISIBILITY },
  selectedMeasurementPhotoComparisonId: "",
  pushSupported: false,
  pushEnabled: false,
  pushActualEnabled: false,
  pushBusy: false,
  pushInitialized: false,
  pushServerSignature: "",
  launchRoute: parseLaunchRoute(),
};

const api = window.MayumiSurveyApi;
const toast = document.querySelector("#toast");
const surveyList = document.querySelector("#surveyList");
const answerPanel = document.querySelector("#answerPanel");
const historyList = document.querySelector("#historyList");
const measurementPanel = document.querySelector("#measurementPanel");
const bijirisPanel = document.querySelector("#bijirisPanel");
const homeTicketStatus = document.querySelector("#homeTicketStatus");
const homeCampaignStatus = document.querySelector("#homeCampaignStatus");
const homeMilestoneReward = document.querySelector("#homeMilestoneReward");
const customerForm = document.querySelector("#customerForm");
const appUpdateButton = document.querySelector("#appUpdateButton");
const installButton = document.querySelector("#installButton");
const registrationLead = document.querySelector("#registrationLead");
const bottomNav = document.querySelector("#bottomNav");
const measurementRefreshButton = document.querySelector("#measurementRefreshButton");
const bijirisRefreshButton = document.querySelector("#bijirisRefreshButton");
const pushStatusText = document.querySelector("#pushStatusText");
const pushHelpText = document.querySelector("#pushHelpText");
const pushToggleButton = document.querySelector("#pushToggleButton");
const bijirisNavBadge = document.querySelector("#bijirisNavBadge");

function loadLocal(key, fallback) {
  try {
    const value = localStorage.getItem(key);
    return value ? JSON.parse(value) : fallback;
  } catch {
    return fallback;
  }
}

function saveLocal(key, value) {
  try {
    localStorage.setItem(key, JSON.stringify(value));
  } catch {
    // Ignore localStorage quota errors.
  }
}

// いま入口にお入りの会員ID。取れないときは空。
function いま入口にお入りの会員ID_() {
  try {
    return 入口の会員ID_(localStorage.getItem(MAYUMI_MEMBER_TOKEN_KEY) || "");
  } catch {
    return "";
  }
}

// 前回の中身を控える。取れた分だけ上書きする（履歴だけ、豆知識だけ、でも成り立つ）。
function saveSnapshot(patch) {
  const current = loadLocal(LAST_SNAPSHOT_KEY, {}) || {};
  saveLocal(LAST_SNAPSHOT_KEY, {
    ...current,
    ...patch,
    owner: normalizeText(appState.customer?.name),
    // お名前は変わりうるし、同姓同名もある。控えの持ち主は会員IDで持つ。
    ownerMemberId: いま入口にお入りの会員ID_(),
    savedAt: Date.now(),
  });
}

function readSnapshot() {
  const snapshot = loadLocal(LAST_SNAPSHOT_KEY, null);
  if (!snapshot || typeof snapshot !== "object") return null;
  // 古すぎるものは出さない。開いた瞬間に何週間も前の回数券が見えると誤解を生む。
  if (!snapshot.savedAt || Date.now() - snapshot.savedAt > SNAPSHOT_MAX_AGE_MS) return null;
  return snapshot;
}

// 通信を待たずに、前回の内容で画面を埋める。
// 履歴と回数券はご本人のものだけ。ご家族と端末を共有している場合に、
// 別の方の記録が一瞬でも見えないよう、入口の会員IDが一致するときだけ使う。
// お名前だけで見ると、端末に古いお名前が残っているときにすり抜ける。
function hydrateFromSnapshot() {
  const snapshot = readSnapshot();
  if (!snapshot) return;

  if (Array.isArray(snapshot.surveys) && snapshot.surveys.length) {
    appState.surveys = snapshot.surveys;
    if (snapshot.publicInfo) appState.publicInfo = { ...appState.publicInfo, ...snapshot.publicInfo };
  }
  if (Array.isArray(snapshot.posts) && snapshot.posts.length) {
    appState.bijirisPosts = sortBijirisPosts(snapshot.posts.map(normalizeBijirisPost).filter((post) => post.id));
  }

  const いまの会員 = いま入口にお入りの会員ID_();
  const 控えの持ち主 = normalizeText(snapshot.ownerMemberId);
  // 持ち主が分からない控え（会員IDを持たせる前のもの）は使わない。
  if (!いまの会員 || 控えの持ち主 !== いまの会員) return;
  if (Array.isArray(snapshot.history)) appState.history = snapshot.history;
  if (Array.isArray(snapshot.measurements)) {
    appState.measurements = snapshot.measurements.map(normalizeMeasurementRecord);
  }
  if (snapshot.serverTicketCard !== undefined) appState.serverTicketCard = snapshot.serverTicketCard;
  if (snapshot.serverTicketStampAdjustment !== undefined) {
    appState.serverTicketStampAdjustment = snapshot.serverTicketStampAdjustment;
  }
  if (snapshot.monitorActive !== undefined) appState.monitorActive = snapshot.monitorActive === true;
  if (Array.isArray(snapshot.measurementPhotoDays)) appState.measurementPhotoDays = snapshot.measurementPhotoDays;
  if (snapshot.monitorDiscount !== undefined) appState.monitorDiscount = snapshot.monitorDiscount || null;
  if (snapshot.monitorRecruit !== undefined) appState.monitorRecruit = snapshot.monitorRecruit || null;
  if (Array.isArray(snapshot.campaignButtons)) appState.campaignButtons = snapshot.campaignButtons;
}

function removeLocal(key) {
  try {
    localStorage.removeItem(key);
  } catch {
    // Ignore storage errors.
  }
}

function cloneData(value) {
  return JSON.parse(JSON.stringify(value));
}

function getConfiguredPushAppId() {
  return String(appState.publicInfo?.pushAppId || window.MAYUMI_ONESIGNAL_APP_ID || DEFAULT_ONESIGNAL_APP_ID || "").trim();
}

async function ensureOneSignalAppScope(oneSignal) {
  if (!oneSignal?.User?.addTag) return;
  try {
    await oneSignal.User.addTag(ONE_SIGNAL_APP_SCOPE_KEY, ONE_SIGNAL_APP_SCOPE_VALUE);
  } catch (error) {
    reportClientError("customer.push.scopeTag", error);
  }
}

function getStoredPushPreference() {
  try {
    return localStorage.getItem(PUSH_ENABLED_STORAGE_KEY) === "true";
  } catch {
    return false;
  }
}

function savePushPreference(enabled) {
  try {
    localStorage.setItem(PUSH_ENABLED_STORAGE_KEY, enabled ? "true" : "false");
  } catch {
    // Ignore storage errors.
  }
}

function getStoredPushAppId() {
  try {
    return String(localStorage.getItem(PUSH_APP_ID_STORAGE_KEY) || "").trim();
  } catch {
    return "";
  }
}

function saveStoredPushAppId(appId) {
  try {
    localStorage.setItem(PUSH_APP_ID_STORAGE_KEY, String(appId || "").trim());
  } catch {
    // Ignore storage errors.
  }
}

function normalizeText(value) {
  return String(value ?? "").trim();
}

function normalizeKana(value) {
  return String(value ?? "").replace(/\s+/g, "").trim();
}

// 全角で入力された数字・小数点も受け付ける（「２２．５」を未記入扱いにしない）。
function toHalfWidthNumberText(value) {
  return String(value)
    .replace(/[０-９]/g, (char) => String.fromCharCode(char.charCodeAt(0) - 0xfee0))
    .replace(/[．。]/g, ".")
    .replace(/[－ー−―‐]/g, "-");
}

function normalizeMeasurementValue(value) {
  if (value === null || value === undefined || value === "") return "";
  const normalized = toHalfWidthNumberText(value).replace(/[^\d.-]/g, "");
  if (!normalized) return "";
  const parsed = Number(normalized);
  if (!Number.isFinite(parsed)) return "";
  return Math.round(parsed * 10) / 10;
}

function normalizeMeasurementTargets(value) {
  const targets = {
    waist: normalizeMeasurementValue(value?.waist),
    hip: normalizeMeasurementValue(value?.hip),
    thighRight: normalizeMeasurementValue(value?.thighRight),
    thighLeft: normalizeMeasurementValue(value?.thighLeft),
  };
  return Object.values(targets).some((item) => item !== "") ? targets : null;
}

function isPushFeatureSupported() {
  return window.isSecureContext && "Notification" in window && "serviceWorker" in navigator;
}

function normalizeCustomerProfile(value) {
  return {
    name: normalizeText(value?.name),
    memberNumber: normalizeText(value?.memberNumber).toUpperCase(),
    nameKana: normalizeKana(value?.nameKana),
    historyMatchMode: value?.historyMatchMode === "name" ? "name" : "device",
    measurementTargets: normalizeMeasurementTargets(value?.measurementTargets),
    lastTicketCardAcquiredAt: normalizeText(value?.lastTicketCardAcquiredAt),
    ticketStampAdjustment: Math.floor(Number(value?.ticketStampAdjustment)) || 0,
  };
}

function normalizeActiveTicketCardOverride(value) {
  if (!value || typeof value !== "object") return null;
  const directPlan = normalizeText(value.plan);
  const directSheetNumber = Math.floor(Number(value.sheetNumber) || 0);
  if (directPlan && directSheetNumber > 0) {
    return { plan: directPlan, sheetNumber: directSheetNumber };
  }

  const legacyEntry = Object.entries(value).find(([plan, override]) => {
    const normalizedPlan = normalizeText(plan);
    const sheetNumber = Math.floor(
      Number(typeof override === "object" && override ? override.sheetNumber : override) || 0,
    );
    return normalizedPlan && sheetNumber > 0;
  });
  if (!legacyEntry) return null;
  return {
    plan: normalizeText(legacyEntry[0]),
    sheetNumber: Math.floor(
      Number(
        typeof legacyEntry[1] === "object" && legacyEntry[1]
          ? legacyEntry[1].sheetNumber
          : legacyEntry[1],
      ) || 0,
    ),
  };
}

function saveActiveTicketCardOverride() {
  saveLocal(TICKET_CARD_OVERRIDE_KEY, appState.ticketCardOverride);
}

function getActiveTicketCardOverride() {
  return normalizeActiveTicketCardOverride(appState.ticketCardOverride);
}

function setActiveTicketCardOverride(plan, sheetNumber) {
  const normalizedPlan = normalizeText(plan);
  const normalizedSheetNumber = Math.floor(Number(sheetNumber) || 0);
  if (!normalizedPlan || normalizedSheetNumber <= 0) return;
  appState.ticketCardOverride = {
    plan: normalizedPlan,
    sheetNumber: normalizedSheetNumber,
  };
  saveActiveTicketCardOverride();
}

function clearActiveTicketCardOverride() {
  if (!appState.ticketCardOverride) return;
  appState.ticketCardOverride = null;
  saveActiveTicketCardOverride();
}

function syncActiveTicketCardOverrideWithHistory() {
  const activeOverride = getActiveTicketCardOverride();
  if (!activeOverride) return;
  const latestResponse = getLatestTicketResponseByPlan(activeOverride.plan);
  if (!latestResponse) return;
  const ticketMap = new Map(getResponseTicketInfo(latestResponse).map((item) => [item.label, item.value]));
  const latestSheetNumber = parseTicketSheet(ticketMap.get("何枚目") || "");
  if (latestSheetNumber < activeOverride.sheetNumber) return;
  clearActiveTicketCardOverride();
}

function normalizeServerActiveTicketCard(value) {
  if (!value || typeof value !== "object") return null;
  const plan = normalizeText(value.plan);
  const sheetNumber = Math.floor(Number(value.sheetNumber) || parseTicketSheet(value.sheetLabel || ""));
  const round = Math.max(0, Math.floor(Number(value.round) || parseTicketStep(value.roundLabel || "")));
  if (!plan || sheetNumber <= 0) return null;
  const expiresOn = /^\d{4}-\d{2}-\d{2}$/.test(String(value.expiresOn || "")) ? String(value.expiresOn) : "";
  return {
    plan,
    sheetNumber,
    round,
    ...(expiresOn ? { expiresOn } : {}),
    // お支払いの確認待ち（2026-11-16）。サーバーは未払いのときだけ paid:false を送る
    ...(value.paid === false ? { paid: false } : {}),
  };
}

// 回数券の有効期限（院長の依頼 2026-11-16）。6回券は追加した日から2か月・10回券は3か月。
// 院長が顧客管理で延ばすことがある。30日を切ったら色を変え、過ぎたらそう書く（回数券は使えるまま）
// いまのカードがサーバーのカードと同じときだけ、サーバーの期限・お支払いを使う
function getServerCardFor(card) {
  const server = appState.serverTicketCard;
  if (!card || !server) return null;
  if (normalizeText(server.plan) !== normalizeText(card.ticketPlan) || `${server.sheetNumber}枚目` !== card.ticketSheetLabel) return null;
  return server;
}

function getTicketExpiryInfo(card) {
  const server = getServerCardFor(card);
  if (!server?.expiresOn) return null;
  if (card.ticketCount && card.currentRound >= card.ticketCount) return null;
  const [y, m, d] = server.expiresOn.split("-").map(Number);
  const expires = new Date(y, m - 1, d);
  const today = new Date();
  today.setHours(0, 0, 0, 0);
  return { daysLeft: Math.round((expires - today) / 86400000), dateText: `${y}年${m}月${d}日` };
}

// **有効期限が切れた回数券は使えない**（院長 2026-11-16。延ばした期限も同じ。延ばせば使える）
function isTicketCardExpired(card) {
  const info = getTicketExpiryInfo(card);
  return Boolean(info && info.daysLeft < 0);
}

function renderTicketExpiry(card) {
  const info = getTicketExpiryInfo(card);
  if (!info) return "";
  const { daysLeft, dateText } = info;
  if (daysLeft < 0) {
    return `<div class="ticket-expiry expired">有効期限 ${dateText}（有効期限が切れたため、この回数券はご利用いただけません。新しい回数券をお選びください）</div>`;
  }
  return `<div class="ticket-expiry ${daysLeft <= 30 ? "soon" : ""}">有効期限 ${dateText}（${daysLeft === 0 ? "今日まで" : `あと${daysLeft}日`}）</div>`;
}

function normalizeServerCustomerProfile(value) {
  return {
    name: normalizeText(value?.name),
    memberNumber: normalizeText(value?.memberNumber).toUpperCase(),
    nameKana: normalizeKana(value?.nameKana),
    activeTicketCard: normalizeServerActiveTicketCard(value?.activeTicketCard),
    measurementTargets: normalizeMeasurementTargets(value?.measurementTargets),
    pushStatus: normalizePushStatus(value?.pushStatus),
    lastTicketCardAcquiredAt: normalizeText(value?.lastTicketCardAcquiredAt),
  };
}

function normalizePushPermission(value) {
  const normalized = normalizeText(value).toLowerCase();
  return ["granted", "denied", "default", "unsupported"].includes(normalized) ? normalized : "";
}

function normalizePushStatus(value) {
  if (!value || typeof value !== "object") return null;
  const hasEnabled = Object.prototype.hasOwnProperty.call(value, "enabled");
  const hasSupported = Object.prototype.hasOwnProperty.call(value, "supported");
  const permission = normalizePushPermission(value.permission);
  if (!hasEnabled && !hasSupported && !permission) return null;
  return {
    enabled: value.enabled === true,
    supported: value.supported === true,
    permission: permission || (value.supported === false ? "unsupported" : ""),
    updatedAt: normalizeText(value.updatedAt),
  };
}

function getCurrentPushStatusPayload(overrides = {}) {
  const supported = overrides.supported === true
    ? true
    : overrides.supported === false
      ? false
      : appState.pushSupported === true;
  const enabled = overrides.enabled === true;
  const permission = normalizePushPermission(
    overrides.permission !== undefined
      ? overrides.permission
      : supported
        ? Notification.permission
        : "unsupported",
  ) || (supported ? "default" : "unsupported");
  return {
    enabled,
    supported,
    permission,
  };
}

async function syncPushStatusToServer(pushStatus) {
  if (!hasCustomerSession()) return;
  const normalized = normalizePushStatus(pushStatus);
  if (!normalized) return;
  const signature = JSON.stringify({
    name: appState.customer.name,
    nameKana: appState.customer.nameKana,
    enabled: normalized.enabled,
    supported: normalized.supported,
    permission: normalized.permission,
  });
  // 送った印はメモリだけに持っていたため、アプリを開くたびに送り直していた。
  // Apps Script は同時実行を順番待ちにするので、この1回が起動の待ち時間に
  // そのまま乗っていた（実測で8秒かかることもあった）。端末に残して、
  // 通知の設定が実際に変わったときだけ送る。
  if (signature === appState.pushServerSignature) return;
  if (signature === loadLocal(PUSH_SYNC_SIGNATURE_KEY, "")) {
    appState.pushServerSignature = signature;
    return;
  }
  try {
    const result = await api.request("/api/public/customer-profile/push", {
      method: "POST",
      body: {
        customer: appState.customer,
        pushStatus: normalized,
      },
    });
    appState.pushServerSignature = signature;
    saveLocal(PUSH_SYNC_SIGNATURE_KEY, signature);
    if (result?.customerProfile) {
      syncCustomerProfileFromServer(result.customerProfile);
    }
  } catch (error) {
    reportClientError("customer.push.sync", error);
  }
}

function mergeCustomerProfile(baseProfile, serverProfile) {
  const base = normalizeCustomerProfile(baseProfile);
  const server = normalizeServerCustomerProfile(serverProfile);
  if (!server.name && !server.nameKana) return base;
  return normalizeCustomerProfile({
    name: server.name || base.name,
    memberNumber: server.memberNumber || base.memberNumber,
    nameKana: server.nameKana || base.nameKana,
    historyMatchMode: base.historyMatchMode,
    measurementTargets: server.measurementTargets || base.measurementTargets,
    lastTicketCardAcquiredAt: server.lastTicketCardAcquiredAt || base.lastTicketCardAcquiredAt,
  });
}

function syncCustomerProfileFromServer(serverProfile) {
  const merged = mergeCustomerProfile(appState.customer, serverProfile);
  if (
    merged.name === appState.customer.name &&
    merged.memberNumber === appState.customer.memberNumber &&
    merged.nameKana === appState.customer.nameKana &&
    merged.historyMatchMode === appState.customer.historyMatchMode &&
    JSON.stringify(merged.measurementTargets || null) === JSON.stringify(appState.customer.measurementTargets || null) &&
    merged.lastTicketCardAcquiredAt === appState.customer.lastTicketCardAcquiredAt
  ) {
    return false;
  }
  appState.customer = merged;
  saveLocal(CUSTOMER_KEY, appState.customer);
  syncCustomerForms();
  return true;
}

function syncActiveTicketCardOverrideFromServer(serverProfile) {
  const server = normalizeServerCustomerProfile(serverProfile);
  const activeTicketCard = server.activeTicketCard;
  if (!activeTicketCard) return false;

  const currentOverride = getActiveTicketCardOverride();
  if (activeTicketCard.round <= 0) {
    if (!currentOverride) {
      setActiveTicketCardOverride(activeTicketCard.plan, activeTicketCard.sheetNumber);
      return true;
    }
    return false;
  }

  if (
    currentOverride &&
    currentOverride.plan === activeTicketCard.plan &&
    currentOverride.sheetNumber <= activeTicketCard.sheetNumber
  ) {
    clearActiveTicketCardOverride();
    return true;
  }
  return false;
}

function normalizeMeasurementRecord(value) {
  const measuredAt = normalizeText(value?.measuredAt);
  const createdAt = normalizeText(value?.createdAt);
  const updatedAt = normalizeText(value?.updatedAt);
  const waist = normalizeMeasurementValue(value?.waist);
  const hip = normalizeMeasurementValue(value?.hip);
  const thighRight = normalizeMeasurementValue(value?.thighRight);
  const thighLeft = normalizeMeasurementValue(value?.thighLeft);
  return {
    id: normalizeText(value?.id),
    customerName: normalizeText(value?.customerName),
    memberNumber: normalizeText(value?.memberNumber).toUpperCase(),
    measuredAt,
    waist,
    hip,
    thighRight,
    thighLeft,
    whr: hip === "" || !(Number(hip) > 0) || waist === "" ? "" : Math.round((waist / hip) * 1000) / 1000,
    createdAt,
    updatedAt,
    target: normalizeMeasurementTargets(value?.target),
  };
}

function buildHistorySearchParams(profile, options = {}) {
  const params = new URLSearchParams();
  params.set("name", normalizeText(profile?.name));
  const nameKana = normalizeKana(profile?.nameKana);
  if (nameKana) {
    params.set("nameKana", nameKana);
  }
  if (options.recovery || profile?.historyMatchMode === "name") {
    params.set("recoverByName", "1");
  }
  return params;
}

// ふりがなはひらがなで登録していただく方針。
// 以前の登録はカタカナのまま残っているため、どちらでも通す。
function isKatakanaName(value) {
  return /^[ぁ-ゖァ-ヶー・ヴ　]+$/.test(String(value || ""));
}

// 入口（/start/）を通っていれば、そこで本人確認は済んでいる。
// フリガナは会員165名中34名しか登録が無いため、ここで必須にすると
// 大半の方が「ログインしていない」扱いになってしまう。お名前だけで判定する。
//
// ただし**入口の記録が今も有効なこと**も見る（2026-09-28）。入口でログアウトしても、
// ビジリスのお名前と合鍵は端末に残っていたため、このページを直接開くと前の方として
// 送信やカード取得ができてしまった（院の端末を何人かで使うときに起きる）。
function hasCustomerSession() {
  return Boolean(appState.customer.name) && 入口にお入りか_();
}

// 入口（/start/）の記録が有効か。ログアウト・90日の期限切れ・記録なしなら false。
// 入口の判定（start/index.html の最後）と同じく、期限の無い記録は無効とみなす。
// 鍵の名前は MAYUMI_LAUNCHER_SESSION_KEY と同じ（定数はこれより下で決まるので文字で書く）。
function 入口にお入りか_() {
  try {
    const s = JSON.parse(localStorage.getItem("mayumi_launcher_session") || "null");
    return Boolean(s && normalizeText(s.name) && s.expiresAt && Date.now() < s.expiresAt);
  } catch {
    return false;
  }
}

function getCustomerDisplayName() {
  if (!hasCustomerSession()) return "";
  const kana = appState.customer.nameKana;
  return kana ? `${appState.customer.name}（${kana}）` : appState.customer.name;
}

function getCustomerMemberNumber() {
  return normalizeText(appState.customer.memberNumber).toUpperCase();
}

function isStandaloneApp() {
  return (
    window.matchMedia?.("(display-mode: standalone)")?.matches ||
    window.navigator.standalone === true
  );
}

function canRegisterFromThisContext() {
  const host = window.location.hostname;
  return isStandaloneApp() || host === "localhost" || host === "127.0.0.1";
}

function getBijirisNotificationCount() {
  if (!hasCustomerSession()) return 0;
  return getUnreadBijirisPosts().length;
}

function updateBijirisNotificationUi() {
  const count = getBijirisNotificationCount();
  if (bijirisNavBadge) {
    bijirisNavBadge.hidden = count <= 0;
    bijirisNavBadge.textContent = count > 99 ? "99+" : String(count);
  }
  if ("setAppBadge" in navigator && "clearAppBadge" in navigator) {
    if (count > 0) {
      navigator.setAppBadge(count).catch(() => {});
    } else {
      navigator.clearAppBadge().catch(() => {});
    }
  }
}

function updatePushUi() {
  appState.pushSupported = isPushFeatureSupported() && Boolean(getConfiguredPushAppId());
  if (pushToggleButton) {
    pushToggleButton.disabled = !appState.pushSupported || !hasCustomerSession();
    if (!hasCustomerSession()) {
      pushToggleButton.textContent = "ログイン後に設定";
    } else if (!appState.pushSupported) {
      pushToggleButton.textContent = "この端末では利用できません";
    } else {
      pushToggleButton.textContent = appState.pushEnabled ? "通知オフにする" : "通知オンにする";
    }
  }
  if (pushStatusText) {
    if (!hasCustomerSession()) {
      pushStatusText.textContent = "会員登録後に通知設定を利用できます。";
    } else if (!appState.pushSupported) {
      pushStatusText.textContent = "この端末または現在の表示方法では通知設定を利用できません。";
    } else if (Notification.permission === "denied") {
      pushStatusText.textContent = "端末側で通知が拒否されています。ブラウザまたはホーム画面アプリの通知設定を確認してください。";
    } else {
      pushStatusText.textContent = appState.pushEnabled ? "現在の設定: 通知オン" : "現在の設定: 通知オフ";
    }
  }
  if (pushHelpText) {
    pushHelpText.textContent = appState.pushSupported
      ? "豆知識の追加や更新を通知で受け取れます。ホーム画面に追加したアプリでの利用をおすすめします。"
      : "通知は対応端末とホーム画面に追加したアプリでの利用が必要です。";
  }
}

function getOneSignalInstance() {
  return window.OneSignalRef || null;
}

let oneSignalInitPromise = null;

function getPushWorkerScopePath() {
  try {
    return new URL("./push/", window.location.href).pathname;
  } catch {
    return "/push/";
  }
}

async function clearScopedPushRegistrations() {
  if (!("serviceWorker" in navigator)) return false;
  const registrations = await navigator.serviceWorker.getRegistrations();
  const targetScopePath = getPushWorkerScopePath();
  let cleared = false;
  for (const registration of registrations) {
    let scopePath = "";
    try {
      scopePath = new URL(registration.scope).pathname;
    } catch {
      scopePath = "";
    }
    if (scopePath !== targetScopePath && !scopePath.endsWith(targetScopePath)) continue;
    try {
      const subscription = await registration.pushManager?.getSubscription?.();
      if (subscription) {
        await subscription.unsubscribe().catch(() => {});
        cleared = true;
      }
    } catch {
      // Ignore unsubscribe failures and continue unregister.
    }
    try {
      const unregistered = await registration.unregister();
      cleared = cleared || unregistered === true;
    } catch {
      // Ignore unregister failures.
    }
  }
  return cleared;
}

async function migratePushAppIfNeeded() {
  const currentAppId = getConfiguredPushAppId();
  if (!currentAppId || !isPushFeatureSupported()) return { changed: false, desiredEnabled: getStoredPushPreference() };
  const storedAppId = getStoredPushAppId();
  if (storedAppId === currentAppId) return { changed: false, desiredEnabled: getStoredPushPreference() };
  const desiredEnabled = getStoredPushPreference();
  await clearScopedPushRegistrations();
  window.OneSignalRef = null;
  window.OneSignalDeferred = [];
  oneSignalInitPromise = null;
  appState.pushInitialized = false;
  appState.pushEnabled = false;
  appState.pushActualEnabled = false;
  appState.pushServerSignature = "";
  saveStoredPushAppId(currentAppId);
  return { changed: true, desiredEnabled };
}

async function loadOneSignalSdk() {
  if (window.OneSignalRef) return window.OneSignalRef;
  if (oneSignalInitPromise) return oneSignalInitPromise;
  const appId = getConfiguredPushAppId();
  if (!appId || !isPushFeatureSupported()) return null;

  oneSignalInitPromise = new Promise((resolve, reject) => {
    const existingScript = document.querySelector('script[data-onesignal-sdk="true"]');
    if (!existingScript) {
      const script = document.createElement("script");
      script.src = "https://cdn.onesignal.com/sdks/web/v16/OneSignalSDK.page.js";
      script.async = true;
      script.dataset.onesignalSdk = "true";
      script.addEventListener("error", () => reject(new Error("通知SDKを読み込めませんでした。")));
      document.head.appendChild(script);
    }

    window.OneSignalDeferred = window.OneSignalDeferred || [];
    window.OneSignalDeferred.push(async (OneSignal) => {
      try {
        window.OneSignalRef = OneSignal;
        const appBase = new URL("./", window.location.href).pathname;
        const workerBase = `${appBase}push/`;
        await OneSignal.init({
          appId,
          serviceWorkerPath: `${workerBase}OneSignalSDKWorker.js`,
          serviceWorkerParam: { scope: workerBase },
          allowLocalhostAsSecureOrigin: true,
        });
        await ensureOneSignalAppScope(OneSignal);
        appState.pushInitialized = true;
        OneSignal.Notifications?.addEventListener?.("permissionChange", () => {
          void syncPushStateFromOneSignal();
        });
        OneSignal.User?.PushSubscription?.addEventListener?.("change", () => {
          void syncPushStateFromOneSignal();
        });
        resolve(OneSignal);
      } catch (error) {
        reject(error);
      }
    });
  }).catch((error) => {
    oneSignalInitPromise = null;
    appState.pushInitialized = false;
    reportClientError("customer.push.sdk", error);
    return null;
  });

  return oneSignalInitPromise;
}

async function syncPushStateFromOneSignal(options = {}) {
  const updateDesired = options.updateDesired !== undefined ? options.updateDesired : !appState.pushBusy;
  const OneSignal = getOneSignalInstance() || await loadOneSignalSdk();
  await ensureOneSignalAppScope(OneSignal);
  const pushSubscription = OneSignal?.User?.PushSubscription;
  const permission = OneSignal?.Notifications?.permission;
  const permissionGranted = permission && typeof permission.then === "function" ? await permission : permission;
  const enabled = Boolean(permissionGranted) && Boolean(pushSubscription?.optedIn);
  appState.pushActualEnabled = enabled;
  if (updateDesired) {
    appState.pushEnabled = enabled;
    savePushPreference(enabled);
  }
  updatePushUi();
  await syncPushStatusToServer(
    getCurrentPushStatusPayload({
      enabled,
      supported: appState.pushSupported,
      permission:
        permissionGranted === true
          ? "granted"
          : permissionGranted === false
            ? Notification.permission || "default"
            : permissionGranted || Notification.permission || "default",
    }),
  );
  return enabled;
}

async function initializePushNotifications() {
  const migration = await migratePushAppIfNeeded();
  appState.pushSupported = isPushFeatureSupported() && Boolean(getConfiguredPushAppId());
  appState.pushEnabled = getStoredPushPreference();
  appState.pushActualEnabled = appState.pushEnabled;
  updatePushUi();
  if (!appState.pushSupported) {
    await syncPushStatusToServer(getCurrentPushStatusPayload({ enabled: false, supported: false, permission: "unsupported" }));
    return;
  }
  if (migration.changed && migration.desiredEnabled && Notification.permission === "granted") {
    const OneSignal = await loadOneSignalSdk();
    const pushSubscription = OneSignal?.User?.PushSubscription;
    if (pushSubscription && !pushSubscription.optedIn && typeof pushSubscription.optIn === "function") {
      await pushSubscription.optIn().catch(() => {});
    }
  }
  await syncPushStateFromOneSignal();
  if (migration.changed) {
    showToast("通知設定を更新しました。別アプリの通知は届かないよう再設定しています。");
  }
}

async function flushPushToggleQueue() {
  if (appState.pushBusy || !hasCustomerSession() || !appState.pushSupported) return;
  appState.pushBusy = true;
  const startEnabled = appState.pushActualEnabled;
  let lastError = null;

  try {
    const OneSignal = await loadOneSignalSdk();
    if (!OneSignal) throw new Error("通知設定を初期化できませんでした。");

    while (appState.pushActualEnabled !== appState.pushEnabled) {
      const targetEnabled = appState.pushEnabled;
      const pushSubscription = OneSignal.User?.PushSubscription;

      if (!targetEnabled) {
        if (pushSubscription?.optedIn && typeof pushSubscription.optOut === "function") {
          await pushSubscription.optOut();
        }
      } else {
        const permissionResult = await OneSignal.Notifications?.requestPermission?.();
        const granted = permissionResult === true || Notification.permission === "granted";
        if (!granted) {
          appState.pushEnabled = false;
          savePushPreference(false);
          await syncPushStateFromOneSignal({ updateDesired: false });
          throw new Error("通知の許可が必要です。");
        }
        if (pushSubscription && !pushSubscription.optedIn && typeof pushSubscription.optIn === "function") {
          await pushSubscription.optIn();
        }
      }

      await syncPushStateFromOneSignal({ updateDesired: false });
    }
  } catch (error) {
    lastError = error;
    appState.pushEnabled = appState.pushActualEnabled;
    savePushPreference(appState.pushEnabled);
    reportClientError("customer.push.toggle", error);
    showToast(error.message || "通知設定を更新できませんでした。");
  } finally {
    appState.pushBusy = false;
    updatePushUi();
  }

  if (!lastError && startEnabled !== appState.pushActualEnabled) {
    showToast(appState.pushActualEnabled ? "通知をオンにしました。" : "通知をオフにしました。");
  }

  if (appState.pushActualEnabled !== appState.pushEnabled) {
    void flushPushToggleQueue();
  }
}

async function togglePushNotifications() {
  if (!hasCustomerSession()) return;
  if (!appState.pushSupported) {
    showToast("この端末では通知を利用できません。");
    return;
  }
  const nextEnabled = !appState.pushEnabled;
  appState.pushEnabled = nextEnabled;
  savePushPreference(nextEnabled);
  updatePushUi();
  void flushPushToggleQueue();
}

function clearLaunchRoute() {
  appState.launchRoute = { page: "", postId: "" };
  try {
    const url = new URL(window.location.href);
    url.searchParams.delete("page");
    url.searchParams.delete("postId");
    url.searchParams.delete("notice");
    window.history.replaceState({}, "", url.toString());
  } catch {
    // Ignore URL rewrite errors.
  }
}

function applyLaunchRouteIfPossible() {
  const targetPage = normalizeText(appState.launchRoute?.page);
  const postId = normalizeText(appState.launchRoute?.postId);
  if (targetPage !== "bijiris" || !hasCustomerSession()) return false;
  if (postId) {
    const post = appState.bijirisPosts.find((item) => item.id === postId);
    if (!post) return false;
    appState.selectedBijirisPostId = postId;
    recordBijirisView(postId);
  }
  setPage("bijiris");
  clearLaunchRoute();
  return true;
}

// このアプリでは会員登録をしなくなったので、案内文を書き換えない。
// 文面は index.html に置いたものをそのまま出す。
function renderRegistrationGuide() {}

function escapeHtml(value) {
  return String(value ?? "")
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;")
    .replaceAll("'", "&#039;");
}

function formatDate(value) {
  return new Intl.DateTimeFormat("ja-JP", {
    year: "numeric",
    month: "2-digit",
    day: "2-digit",
    hour: "2-digit",
    minute: "2-digit",
  }).format(new Date(value));
}

function formatDateOnly(value) {
  return new Intl.DateTimeFormat("ja-JP", {
    year: "numeric",
    month: "2-digit",
    day: "2-digit",
  }).format(new Date(value));
}

function formatStampDate(value) {
  if (!value) return "";
  const date = new Date(value);
  if (Number.isNaN(date.getTime())) return "";
  return new Intl.DateTimeFormat("ja-JP", {
    year: "2-digit",
    month: "2-digit",
    day: "2-digit",
  }).format(date);
}

function roundMeasurementDelta(value) {
  if (!Number.isFinite(Number(value))) return "";
  return Math.round(Number(value) * 10) / 10;
}

function formatMeasurementValue(value, unit = "cm") {
  const normalized = normalizeMeasurementValue(value);
  if (normalized === "") return "-";
  return `${normalized.toFixed(1)}${unit}`;
}

function formatMeasurementDelta(value, unit = "cm") {
  if (value === "" || value === null || value === undefined || !Number.isFinite(Number(value))) {
    return '<span class="delta-badge neutral">-</span>';
  }
  const normalized = roundMeasurementDelta(value);
  const className = normalized > 0 ? "increase" : normalized < 0 ? "decrease" : "neutral";
  const sign = normalized > 0 ? "+" : normalized < 0 ? "-" : "+/-";
  const text =
    normalized === 0
      ? `0.0${unit}`
      : `${sign}${Math.abs(normalized).toFixed(1)}${unit}`;
  return `<span class="delta-badge ${className}">${escapeHtml(text)}</span>`;
}

function formatWhr(value) {
  if (value === "" || value === null || value === undefined || !Number.isFinite(Number(value))) return "-";
  return Number(value).toFixed(3);
}

function formatPhotoCapturedAt(value) {
  if (!value) return "";
  const date = new Date(value);
  if (Number.isNaN(date.getTime())) return "";
  return formatDateOnly(date.toISOString());
}

function readFileAsDataUrl(file) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.addEventListener("load", () => resolve(String(reader.result || "")));
    reader.addEventListener("error", () => reject(new Error("写真を読み込めませんでした。")));
    reader.readAsDataURL(file);
  });
}

function loadImage(src) {
  return new Promise((resolve, reject) => {
    const image = new Image();
    image.addEventListener("load", () => resolve(image));
    image.addEventListener("error", () =>
      reject(new Error("JPEG、PNG、WEBP の写真を選択してください。")),
    );
    image.src = src;
  });
}

async function preparePhotoFile(file) {
  if (!file.type.startsWith("image/")) {
    throw new Error("写真ファイルを選択してください。");
  }

  const source = await readFileAsDataUrl(file);
  const image = await loadImage(source);
  const scale = Math.min(1, PHOTO_MAX_SIZE / Math.max(image.naturalWidth, image.naturalHeight));
  const width = Math.max(1, Math.round(image.naturalWidth * scale));
  const height = Math.max(1, Math.round(image.naturalHeight * scale));
  const canvas = document.createElement("canvas");
  canvas.width = width;
  canvas.height = height;
  const context = canvas.getContext("2d");
  context.drawImage(image, 0, 0, width, height);

  return {
    name: file.name || "photo.jpg",
    type: "image/jpeg",
    capturedAt: Number.isFinite(file.lastModified) && file.lastModified > 0
      ? new Date(file.lastModified).toISOString()
      : new Date().toISOString(),
    dataUrl: canvas.toDataURL("image/jpeg", PHOTO_JPEG_QUALITY),
  };
}

function showToast(message) {
  toast.textContent = message;
  toast.classList.add("show");
  setTimeout(() => toast.classList.remove("show"), 2600);
}

function reportClientError(source, error, detail = {}) {
  void api.logError?.(source, error, detail);
}

function getFallbackSurveys() {
  const makeSurveys = window.MayumiDefaultSurveys;
  return typeof makeSurveys === "function"
    ? makeSurveys(new Date().toISOString()).filter((survey) => survey.status === "published")
    : [];
}

function isTicketEndSurvey(survey) {
  return survey?.id === TICKET_END_SURVEY_ID;
}

function normalizeDraft(draft) {
  const updatedAt = String(draft?.updatedAt || "").trim();
  return {
    values: typeof draft?.values === "object" && draft.values ? draft.values : {},
    photos: typeof draft?.photos === "object" && draft.photos ? draft.photos : {},
    updatedAt,
  };
}

function getSurveyDraft(surveyId) {
  return normalizeDraft(appState.drafts[surveyId]);
}

function setSurveyDraft(surveyId, draft) {
  const normalized = normalizeDraft(draft);
  normalized.updatedAt = new Date().toISOString();
  appState.drafts[surveyId] = normalized;
  saveLocal(DRAFTS_KEY, appState.drafts);
}

function clearSurveyDraft(surveyId) {
  delete appState.drafts[surveyId];
  saveLocal(DRAFTS_KEY, appState.drafts);
}

function getDraftValue(surveyId, questionId) {
  const draft = getSurveyDraft(surveyId);
  return draft.values[questionId];
}

function getDraftPhotos(surveyId, questionId) {
  const draft = getSurveyDraft(surveyId);
  return Array.isArray(draft.photos[questionId]) ? draft.photos[questionId] : [];
}

function updateDraftValue(surveyId, questionId, value) {
  const draft = getSurveyDraft(surveyId);
  draft.values[questionId] = value;
  setSurveyDraft(surveyId, draft);
}

function updateDraftPhotos(surveyId, questionId, files) {
  const draft = getSurveyDraft(surveyId);
  draft.photos[questionId] = Array.isArray(files) ? files : [];
  setSurveyDraft(surveyId, draft);
}

function clearPendingSubmission() {
  appState.pendingSubmission = null;
  removeLocal(PENDING_KEY);
}

function storePendingSubmission(payload) {
  appState.pendingSubmission = payload;
  saveLocal(PENDING_KEY, payload);
}

function getAgreementDraftKey(surveyId) {
  return `__agreement_${surveyId}`;
}

function isAgreementAccepted(surveyId) {
  return Boolean(getDraftValue(surveyId, getAgreementDraftKey(surveyId)));
}

function setAgreementAccepted(surveyId, accepted) {
  updateDraftValue(surveyId, getAgreementDraftKey(surveyId), Boolean(accepted));
}

function makeValidationError(questionId, message) {
  const error = new Error(message);
  error.questionId = questionId;
  return error;
}

function scrollToQuestion(questionId) {
  if (!questionId) return;
  requestAnimationFrame(() => {
    const node = document.querySelector(`[data-question-wrap="${questionId}"]`);
    if (node) node.scrollIntoView({ behavior: "smooth", block: "center" });
  });
}

function hasDraftContent(draft) {
  const values = Object.values(draft?.values || {}).some((value) => {
    if (Array.isArray(value)) return value.some((item) => normalizeText(item));
    if (typeof value === "boolean") return value;
    return Boolean(normalizeText(value));
  });
  const photos = Object.values(draft?.photos || {}).some((files) => Array.isArray(files) && files.length);
  return values || photos;
}

function getDraftSavedAt(surveyId) {
  const updatedAt = getSurveyDraft(surveyId).updatedAt;
  if (!updatedAt) return "";
  const date = new Date(updatedAt);
  if (Number.isNaN(date.getTime())) return "";
  return date.toISOString();
}

function getSelectedSurvey() {
  return appState.surveys.find((survey) => survey.id === appState.selectedSurveyId) || null;
}

// アンケートの一覧に並べるもの（院長 2026-11-30）。
// 期間中のモニターの方はモニターアンケートだけ。ほかの方にはモニターアンケートを出さない。
// 履歴の絞り込み（getVisibleSurveyIdSet）には使わない。モニターの方も前の回答は履歴に残して見せる。
function getListedSurveys() {
  return appState.surveys.filter((survey) =>
    appState.monitorActive ? survey.id === MONITOR_SURVEY_ID : survey.id !== MONITOR_SURVEY_ID,
  );
}

function getVisibleSurveyIdSet() {
  return new Set(
    appState.surveys
      .map((survey) => normalizeText(survey?.id))
      .filter(Boolean),
  );
}

function getVisibleHistoryResponses() {
  const visibleSurveyIds = getVisibleSurveyIdSet();
  if (!visibleSurveyIds.size) return appState.history.slice();
  return appState.history.filter((response) => visibleSurveyIds.has(normalizeText(response?.surveyId)));
}

function isSessionSurvey(survey) {
  return survey?.id === SESSION_SURVEY_ID;
}

// 施術後アンケートは写真提出がないため、同意確認・取り扱い文は表示せず、同意も必須としない。
function surveyRequiresConsent(survey) {
  return Boolean(appState.publicInfo.requireConsent) && !isSessionSurvey(survey);
}

function getSessionTypeSelection(surveyId) {
  return normalizeText(getDraftValue(surveyId, SESSION_TYPE_QUESTION_ID));
}

function getSessionTicketPlanSelection(surveyId) {
  return normalizeText(getDraftValue(surveyId, SESSION_TICKET_PLAN_QUESTION_ID));
}

function getSessionTicketSheetSelection(surveyId) {
  return normalizeText(getDraftValue(surveyId, SESSION_TICKET_SHEET_QUESTION_ID));
}

function getSessionTicketRoundSelection(surveyId) {
  return normalizeText(getDraftValue(surveyId, SESSION_TICKET_ROUND_QUESTION_ID));
}

function getLatestTicketResponseByPlan(ticketPlan) {
  const normalizedPlan = normalizeText(ticketPlan);
  if (!normalizedPlan) return null;
  return (
    getVisibleHistoryResponses()
      .filter((response) => {
        const ticketInfo = getResponseTicketInfo(response);
        return ticketInfo.some((item) => item.label === "回数券" && item.value === normalizedPlan);
      })
      .sort((a, b) => new Date(b.submittedAt) - new Date(a.submittedAt))[0] || null
  );
}

function getNextTicketSheetLabelForPlan(ticketPlan) {
  const normalizedPlan = normalizeText(ticketPlan);
  if (!normalizedPlan) return "";
  const latestResponse = getLatestTicketResponseByPlan(normalizedPlan);
  if (!latestResponse) return "1枚目";

  const ticketMap = new Map(getResponseTicketInfo(latestResponse).map((item) => [item.label, item.value]));
  const currentSheet = normalizeText(ticketMap.get("何枚目") || "");
  const currentRound = parseTicketStep(ticketMap.get("何回目") || "");
  const ticketCount = parseTicketCount(normalizedPlan);

  if (!currentSheet) return "1枚目";
  if (ticketCount && currentRound >= ticketCount) {
    return getNextTicketSheetLabel(currentSheet) || currentSheet;
  }
  return currentSheet;
}

function resolveCurrentSessionTicketSheetLabel(ticketPlan) {
  const normalizedPlan = normalizeText(ticketPlan);
  if (!normalizedPlan) return "";
  const activeOverride = getActiveTicketCardOverride();
  if (activeOverride?.plan === normalizedPlan && activeOverride.sheetNumber > 0) {
    return `${activeOverride.sheetNumber}枚目`;
  }
  return getNextTicketSheetLabelForPlan(normalizedPlan);
}

function ensureSessionTicketSheetSelection(surveyId) {
  const currentSheet = getSessionTicketSheetSelection(surveyId);
  if (currentSheet) return currentSheet;

  const ticketPlan = getSessionTicketPlanSelection(surveyId);
  if (!ticketPlan) return "";
  if (hasCustomerSession() && appState.historyLoading) return "";

  const resolvedSheet = resolveCurrentSessionTicketSheetLabel(ticketPlan) || "1枚目";
  updateDraftValue(surveyId, SESSION_TICKET_SHEET_QUESTION_ID, resolvedSheet);
  return resolvedSheet;
}

// 計測時アンケートの「回数券終了時」の最新提出を取得（回数券カードの完成イベント）。
function getLatestTicketEndMeasureResponse() {
  return (
    getVisibleHistoryResponses()
      .filter((response) => {
        const answerMap = new Map((response.answers || []).map((answer) => [answer.questionId, answer]));
        return getAnswerValueFromQuestionIds(answerMap, ["q_measure_timing"]).includes("回数券終了");
      })
      .sort((a, b) => new Date(b.submittedAt) - new Date(a.submittedAt))[0] || null
  );
}

// 直近の施術後・回数券提出より後に「回数券終了時」提出があれば、そのカードは完成扱い。
function isTicketCardEndedByMeasureAfter(sessionResponse) {
  const endResponse = getLatestTicketEndMeasureResponse();
  if (!endResponse) return false;
  if (!sessionResponse) return true;
  return new Date(endResponse.submittedAt).getTime() >= new Date(sessionResponse.submittedAt).getTime();
}

// 回数券の「何枚目・何回目」を自動計算する。
// 直近の回数券提出を基準に、同じ種類なら+1（総数に達したら次の枚＝A案）、種類が変わったら新しいカードとして扱う。
// 「回数券終了時」提出でカードが締められている場合も、次の施術後は新しいカードから始める。
function computeSessionTicketPosition(ticketPlan) {
  const plan = normalizeText(ticketPlan);
  const total = parseTicketCount(plan) || 0;
  const latest =
    getVisibleHistoryResponses()
      .filter((response) => {
        const map = new Map(getResponseTicketInfo(response).map((item) => [item.label, item.value]));
        return Boolean(normalizeText(map.get("回数券")));
      })
      .sort((a, b) => new Date(b.submittedAt) - new Date(a.submittedAt))[0] || null;
  if (!latest) return { sheetLabel: "1枚目", round: 1 };
  const map = new Map(getResponseTicketInfo(latest).map((item) => [item.label, item.value]));
  const prevPlan = normalizeText(map.get("回数券"));
  const prevSheet = parseInt((normalizeText(map.get("何枚目")).match(/\d+/) || ["1"])[0], 10) || 1;
  const prevRound = parseTicketStep(map.get("何回目") || "") || 0;
  if (prevPlan !== plan) {
    // 種類が変わった → 新しいカード
    return { sheetLabel: `${prevSheet + 1}枚目`, round: 1 };
  }
  const nextRound = prevRound + 1;
  if (isTicketCardEndedByMeasureAfter(latest) || (total && nextRound > total)) {
    // 回数券終了時で締め済み、または総数に達した → 自動で次の枚へ
    return { sheetLabel: `${prevSheet + 1}枚目`, round: 1 };
  }
  return { sheetLabel: `${prevSheet}枚目`, round: nextRound };
}

// 現在の回数券カード（種類・何枚目・何回目）を施術後アンケートに自動反映する。
// 施術後アンケートで押せるのは total-1 個まで。最後の1つ（6回券=6個目/10回券=10個目）は
// 計測時アンケート（回数券終了時）で押す仕様。
// 戻り値: "ok" / "no-card"（カード無し）/ "complete"（満了）/ "final-measurement"（最後は計測時で）
function ensureSessionTicketPositionSelection(surveyId) {
  // 下書きに前の回数が残っていても、期限切れのカードでは進ませない
  const currentCard = getActiveTicketCardState();
  if (currentCard && isTicketCardExpired(currentCard)) return "expired";
  if (getSessionTicketRoundSelection(surveyId)) return "ok";
  const card = getActiveTicketCardState();
  if (!card || !card.ticketPlan || !card.ticketCount) return "no-card";
  if (card.currentRound >= card.ticketCount) return "complete";
  if (isTicketCardExpired(card)) return "expired";
  if (card.currentRound >= card.ticketCount - 1) return "final-measurement";
  updateDraftValue(surveyId, SESSION_TICKET_PLAN_QUESTION_ID, card.ticketPlan);
  updateDraftValue(surveyId, SESSION_TICKET_SHEET_QUESTION_ID, card.ticketSheetLabel);
  updateDraftValue(surveyId, SESSION_TICKET_ROUND_QUESTION_ID, `${card.currentRound + 1}回目`);
  return "ok";
}

function getTicketResponsesByPlanAndSheet(ticketPlan, ticketSheetLabel, options = {}) {
  const normalizedPlan = normalizeText(ticketPlan);
  const normalizedSheet = normalizeText(ticketSheetLabel);
  const excludeResponseId = normalizeText(options.excludeResponseId);
  if (!normalizedPlan || !normalizedSheet) return [];
  return getVisibleHistoryResponses()
    .filter((response) => {
      if (excludeResponseId && response.id === excludeResponseId) return false;
      const ticketMap = new Map(getResponseTicketInfo(response).map((item) => [item.label, item.value]));
      return (
        normalizeText(ticketMap.get("回数券") || "") === normalizedPlan &&
        normalizeText(ticketMap.get("何枚目") || "") === normalizedSheet
      );
    })
    .sort((a, b) => new Date(b.submittedAt) - new Date(a.submittedAt));
}

function getExpectedSessionTicketRoundLabel(ticketPlan, ticketSheetLabel, options = {}) {
  const normalizedPlan = normalizeText(ticketPlan);
  const normalizedSheet = normalizeText(ticketSheetLabel);
  const ticketCount = parseTicketCount(normalizedPlan);
  if (!normalizedPlan || !normalizedSheet || !ticketCount) return "";

  // いまのスタンプカードと同じ情報源から出す。
  //
  // 以前はここだけ「回答の履歴」しか見ていなかった。受付で管理アプリに
  // 「6回券・1枚目・1回目」と登録しても、その枚の回答がまだ無ければ 1回目 と
  // 判定され、自動で入る 2回目 と食い違って注意書きが出ていた。
  // 自動入力は getActiveTicketCardState() を使っているので、こちらも揃える。
  const card = getActiveTicketCardState();
  if (
    card &&
    normalizeText(card.ticketPlan) === normalizedPlan &&
    normalizeText(card.ticketSheetLabel) === normalizedSheet
  ) {
    const expectedRound = Math.min(ticketCount, Math.max(1, (Number(card.currentRound) || 0) + 1));
    return `${expectedRound}回目`;
  }

  // 別の枚を選ばれたときは、その枚の最後の回答から数える。
  const latestSameSheetResponse = getTicketResponsesByPlanAndSheet(normalizedPlan, normalizedSheet, options)[0] || null;
  if (latestSameSheetResponse) {
    const ticketMap = new Map(getResponseTicketInfo(latestSameSheetResponse).map((item) => [item.label, item.value]));
    const currentRound = parseTicketStep(ticketMap.get("何回目") || "");
    const expectedRound = Math.min(ticketCount, Math.max(1, currentRound + 1));
    return `${expectedRound}回目`;
  }

  // どちらも無い枚は、これから始まる枚なので1回目。
  return "1回目";
}

function getSessionTicketRoundMismatchMessage(ticketPlan, ticketSheetLabel, ticketRoundLabel, options = {}) {
  const selectedRound = normalizeText(ticketRoundLabel);
  if (!selectedRound) return "";
  const expectedRoundLabel = getExpectedSessionTicketRoundLabel(ticketPlan, ticketSheetLabel, options);
  if (!expectedRoundLabel || expectedRoundLabel === selectedRound) return "";
  return `スタンプカード情報と違います。正しくは ${expectedRoundLabel} だと思います。`;
}

function clearSessionSelections(surveyId) {
  const draft = getSurveyDraft(surveyId);
  delete draft.values[SESSION_TYPE_QUESTION_ID];
  delete draft.values[SESSION_TICKET_PLAN_QUESTION_ID];
  delete draft.values[SESSION_TICKET_SHEET_QUESTION_ID];
  delete draft.values[SESSION_TICKET_ROUND_QUESTION_ID];
  setSurveyDraft(surveyId, draft);
}

function getSessionTypeQuestion(survey) {
  return survey.questions.find((question) => question.id === SESSION_TYPE_QUESTION_ID);
}

function getSessionTicketPlanQuestion(survey) {
  return survey.questions.find((question) => question.id === SESSION_TICKET_PLAN_QUESTION_ID);
}

function getSessionTicketSheetQuestion(survey) {
  return survey.questions.find((question) => question.id === SESSION_TICKET_SHEET_QUESTION_ID);
}

function getSessionTicketRoundQuestion(survey) {
  return survey.questions.find((question) => question.id === SESSION_TICKET_ROUND_QUESTION_ID);
}

function clearSessionTicketProgressSelections(surveyId) {
  const draft = getSurveyDraft(surveyId);
  delete draft.values[SESSION_TICKET_SHEET_QUESTION_ID];
  delete draft.values[SESSION_TICKET_ROUND_QUESTION_ID];
  setSurveyDraft(surveyId, draft);
}

function getTicketEndCountSelection(surveyId) {
  return normalizeText(getDraftValue(surveyId, LEGACY_TICKET_INFO_QUESTION_IDS.size));
}

function getTicketEndSheetSelection(surveyId) {
  return normalizeText(getDraftValue(surveyId, LEGACY_TICKET_INFO_QUESTION_IDS.sheet));
}

function getTicketEndRoundSelection(surveyId) {
  return normalizeText(getDraftValue(surveyId, LEGACY_TICKET_INFO_QUESTION_IDS.round));
}

function clearTicketEndSelections(surveyId) {
  const draft = getSurveyDraft(surveyId);
  delete draft.values[LEGACY_TICKET_INFO_QUESTION_IDS.size];
  delete draft.values[LEGACY_TICKET_INFO_QUESTION_IDS.sheet];
  delete draft.values[LEGACY_TICKET_INFO_QUESTION_IDS.round];
  setSurveyDraft(surveyId, draft);
}

function getTicketEndCountQuestion(survey) {
  return survey.questions.find((question) => question.id === LEGACY_TICKET_INFO_QUESTION_IDS.size);
}

function getTicketEndSheetQuestion(survey) {
  return survey.questions.find((question) => question.id === LEGACY_TICKET_INFO_QUESTION_IDS.sheet);
}

function getTicketEndRoundQuestion(survey) {
  return survey.questions.find((question) => question.id === LEGACY_TICKET_INFO_QUESTION_IDS.round);
}

function getTicketRoundOptions(ticketCount) {
  const max = ticketCount === "10回券" ? 10 : ticketCount === "6回券" ? 6 : 0;
  return Array.from({ length: max }, (_, index) => `${index + 1}回目`);
}

function getSessionPhotoQuestionConfig(question) {
  if (!question) return null;
  if (question.id === "q_bijiris_session_ticket_photos") {
    return { maxFiles: 4, requiredCount: 4 };
  }
  if (
    SESSION_MONITOR_PHOTOS_QUESTION_IDS.includes(question.id) ||
    SESSION_TICKET_END_PHOTOS_QUESTION_IDS.includes(question.id)
  ) {
    return { maxFiles: 2, requiredCount: 2 };
  }
  return null;
}

function isLegacyBijirisSessionPhotoQuestion(question) {
  return Boolean(
    question &&
      [
        LEGACY_SESSION_MONITOR_PHOTOS_QUESTION_ID,
        LEGACY_SESSION_TICKET_END_PHOTOS_QUESTION_ID,
      ].includes(question.id),
  );
}

function isBijirisSessionFinalPhotoVisible(answerMap = {}) {
  const sessionType = normalizeText(answerMap[SESSION_TYPE_QUESTION_ID]?.[0]);
  const ticketPlan = normalizeText(answerMap[SESSION_TICKET_PLAN_QUESTION_ID]?.[0]);
  const ticketRound = normalizeText(answerMap[SESSION_TICKET_ROUND_QUESTION_ID]?.[0]);
  return (
    sessionType === "回数券" &&
    ((ticketPlan === "6回券" && ticketRound === "6回目") ||
      (ticketPlan === "10回券" && ticketRound === "10回目"))
  );
}

function isTicketEndLastPhotoQuestion(question) {
  return question?.id === "q_ticket_end_photo_last";
}

function getPhotoQuestionFileLimit(question) {
  const sessionPhotoQuestionConfig = getSessionPhotoQuestionConfig(question);
  if (sessionPhotoQuestionConfig) return sessionPhotoQuestionConfig.maxFiles;
  return PHOTO_FILE_LIMIT;
}

function getPhotoQuestionRequiredCount(question, surveyId = appState.selectedSurveyId) {
  const sessionPhotoQuestionConfig = getSessionPhotoQuestionConfig(question);
  if (sessionPhotoQuestionConfig) return sessionPhotoQuestionConfig.requiredCount;
  if (isTicketEndLastPhotoQuestion(question) && !getQuestionVisibilityConditions(question).length) {
    return isTicketEndLastPhotoRequired(surveyId) ? 1 : 0;
  }
  return question.required === false ? 0 : 1;
}

function isTicketEndLastPhotoRequired(surveyId) {
  const ticketCount = normalizeText(getDraftValue(surveyId, LEGACY_TICKET_INFO_QUESTION_IDS.size));
  const ticketRound = normalizeText(getDraftValue(surveyId, LEGACY_TICKET_INFO_QUESTION_IDS.round));
  return (
    (ticketCount === "6回券" && ticketRound === "6回目") ||
    (ticketCount === "10回券" && ticketRound === "10回目")
  );
}

function getQuestionVisibilityConditions(question) {
  const conditions = Array.isArray(question?.visibilityConditions)
    ? question.visibilityConditions
        .map((condition) => ({
          questionId: normalizeText(condition?.questionId),
          value: normalizeText(condition?.value),
        }))
        .filter((condition) => condition.questionId && condition.value)
    : [];
  if (conditions.length) return conditions;
  const fallbackQuestionId = normalizeText(question?.visibleWhen?.questionId);
  const fallbackValue = normalizeText(question?.visibleWhen?.value);
  return fallbackQuestionId && fallbackValue
    ? [{ questionId: fallbackQuestionId, value: fallbackValue }]
    : [];
}

function doesQuestionAffectVisibility(survey, questionId) {
  return survey.questions.some((question) =>
    getQuestionVisibilityConditions(question).some((condition) => condition.questionId === questionId),
  );
}

function isQuestionRequired(question, surveyId) {
  if (question?.type === "photo") {
    return getPhotoQuestionRequiredCount(question, surveyId) > 0;
  }
  return question.required !== false;
}

function getQuestionLabel(question, surveyId = appState.selectedSurveyId) {
  if (question.id === "q_ticket_end_photo_last") {
    const ticketRound = normalizeText(getDraftValue(surveyId, LEGACY_TICKET_INFO_QUESTION_IDS.round));
    if (ticketRound) return `計測写真(${ticketRound})`;
    const ticketCount = normalizeText(getDraftValue(surveyId, LEGACY_TICKET_INFO_QUESTION_IDS.size));
    if (ticketCount === "6回券") return "計測写真(6回目)";
    if (ticketCount === "10回券") return "計測写真(10回目)";
  }
  return question.label;
}

function getSubmissionQuestionVisibility(question, answerMap, surveyId = appState.selectedSurveyId) {
  if (question.id === SESSION_TYPE_QUESTION_ID) return true;
  if (question.id === SESSION_TICKET_PLAN_QUESTION_ID) {
    return getSessionTypeSelection(surveyId) === "回数券";
  }
  if (question.id === SESSION_TICKET_SHEET_QUESTION_ID) {
    return getSessionTypeSelection(surveyId) === "回数券" && Boolean(getSessionTicketPlanSelection(surveyId));
  }
  if (question.id === SESSION_TICKET_ROUND_QUESTION_ID) {
    return (
      getSessionTypeSelection(surveyId) === "回数券" &&
      Boolean(getSessionTicketPlanSelection(surveyId) && getSessionTicketSheetSelection(surveyId))
    );
  }
  return isQuestionVisible(question, answerMap, surveyId);
}

// 計測時アンケートの「お悩み」2問（前回選んだお悩み・次に良くしたいお悩み）は、選択肢の頭の【まとまり】で
// カテゴリに分け、押すと開く（院長の依頼 2026-11-15）。選んだ値は【】ごとの元の文字のまま送る。
const GROUPED_OPTION_QUESTION_IDS = ["q_concern_focus", "q_measure_improve", "q_measure_improve_campaign"];

function getOptionCategoryParts(option) {
  const match = String(option || "").match(/^【([^】]+)】(.*)$/);
  return match ? { group: match[1], text: match[2] } : null;
}

function getGroupedOptionCategories(question) {
  const categories = [];
  (question?.options || []).forEach((option) => {
    const parts = getOptionCategoryParts(option);
    if (!parts) return;
    let category = categories.find((item) => item.group === parts.group);
    if (!category) {
      category = { id: `g${categories.length}`, group: parts.group, label: `【${parts.group}】`, options: [] };
      categories.push(category);
    }
    category.options.push(option);
  });
  return categories;
}

function getConcernCategoriesFor(question) {
  if (question?.id === SESSION_CONCERN_QUESTION_ID) return SESSION_CONCERN_CATEGORIES;
  return getGroupedOptionCategories(question);
}

function isGroupedOptionQuestion(question) {
  return (
    question?.type === "checkbox" &&
    GROUPED_OPTION_QUESTION_IDS.includes(question.id) &&
    getGroupedOptionCategories(question).length > 0
  );
}

// 前回までの記録から「回数券の種類・何枚目・何回目」を数えて、はじめから選んでおく＋違う答えならお知らせする
// （院長の依頼 2026-11-15）。送信は止めない（新しい回数券を買った・受付で数え直した、など本当に変わっていることがあるため）。
// 数える元はホームのスタンプカードと同じ（受付が直したもの → 前回の回答）。画面ごとに数え方を変えない。
const MONITOR_SURVEY_ID = "survey_monitor";
const MONITOR_TIMING_QUESTION_ID = "q_monitor_timing";
const MONITOR_ROUND_QUESTION_ID = "q_monitor_session_round";

function isSubmittedToday(response) {
  if (!response?.submittedAt) return false;
  const at = new Date(response.submittedAt);
  const now = new Date();
  return at.getFullYear() === now.getFullYear() && at.getMonth() === now.getMonth() && at.getDate() === now.getDate();
}

function getDraftText(surveyId, questionId) {
  const value = getDraftValue(surveyId, questionId);
  return normalizeText(Array.isArray(value) ? value[0] : value);
}

// 今日の施術後アンケートをもう送っていれば、その回はもう数えてある（同じ日の計測時アンケートで+1しない）
function getCountedRoundToday(card) {
  if (!card) return 0;
  const latest = getTicketResponsesByPlanAndSheet(card.ticketPlan, card.ticketSheetLabel, {
    excludeResponseId: appState.editingResponseId,
  })[0];
  return latest && latest.surveyId === SESSION_SURVEY_ID && isSubmittedToday(latest) ? card.currentRound : 0;
}

function getExpectedAnswerFromHistory(question, surveyId) {
  const id = question?.id;
  if (id === SESSION_TREATMENT_COUNT_QUESTION_ID) {
    // 単発の施術回数: これまでの単発の回答の数＋1（院長の依頼 2026-11-16）
    const done = getVisibleHistoryResponses().filter((response) => {
      if (response.surveyId !== SESSION_SURVEY_ID || response.id === appState.editingResponseId) return false;
      const answerMap = new Map((response.answers || []).map((answer) => [answer.questionId, answer]));
      return getAnswerValueFromQuestionIds(answerMap, [SESSION_TYPE_QUESTION_ID]) === "単発";
    }).length;
    return `${done + 1}回目`;
  }
  if (id === MONITOR_ROUND_QUESTION_ID) {
    // 今のモニターのスタンプの数＋1（院長 2026-12-04）。スタンプカードと同じ数え方なので、
    // 1回目を「開始時」で答えた方は2回目から、前のモニターの回答は数えない
    if (appState.editingResponseId) return "";
    const card = computeMonitorCard();
    return `${(card && !card.finished ? card.visits.length : 0) + 1}回目`;
  }
  if (id === "q_monitor_final_concern1" || id === "q_monitor_final_concern2") {
    // 総合の「開始時に選んだお悩み①②」は、開始時の答えをはじめから選んでおく（院長 2026-12-04）
    const start = getVisibleHistoryResponses()
      .filter((response) => response.surveyId === MONITOR_SURVEY_ID)
      .map((response) => ({ response, map: new Map((response.answers || []).map((answer) => [answer.questionId, answer])) }))
      .filter(({ map }) => getAnswerValueFromQuestionIds(map, [MONITOR_TIMING_QUESTION_ID]).startsWith("開始時"))
      .sort((a, b) => new Date(b.response.submittedAt) - new Date(a.response.submittedAt))[0];
    if (!start) return "";
    return getAnswerValueFromQuestionIds(start.map, [id.replace("final", "start")]);
  }
  if (![MEASURE_TICKET_PLAN_QUESTION_ID, "q_measure_m_ticket_sheet", MEASURE_TREATMENT_COUNT_QUESTION_ID].includes(id)) return "";
  const timing = getDraftText(surveyId, "q_measure_timing");
  const type = getDraftText(surveyId, "q_measure_m_type");
  const card = getActiveTicketCardState();
  const isTicket = timing.includes("回数券終了") || (timing.includes("初回計測") && type === "回数券");
  if (id === MEASURE_TICKET_PLAN_QUESTION_ID) return isTicket && card ? card.ticketPlan : "";
  if (id === "q_measure_m_ticket_sheet") return isTicket && card ? card.ticketSheetLabel : "";
  // 施術回数
  if (timing.includes("回数券終了")) return card && card.ticketCount ? `${card.ticketCount}回目` : "";
  if (isTicket) {
    if (!card || normalizeText(card.ticketPlan) !== getDraftText(surveyId, MEASURE_TICKET_PLAN_QUESTION_ID)) return "";
    const counted = getCountedRoundToday(card);
    const round = counted || card.currentRound + 1;
    return card.ticketCount && round > card.ticketCount ? "" : `${Math.max(1, round)}回目`;
  }
  if (timing.includes("キャンペーン終了") || (timing.includes("初回計測") && type === "キャンペーン")) {
    const visits = computeCampaignCards().current;
    const countedToday = visits.some((at) => isSubmittedToday({ submittedAt: at }));
    return `${Math.max(1, visits.length + (countedToday ? 0 : 1))}回目`;
  }
  return "";
}

// 前回の計測で「次に良くしたい」と選んだお悩みを、今回の「前回選んだお悩み」に選んでおく
// （お客様が覚えていないことがあるため。院長の依頼 2026-11-15）
const CONCERN_FOCUS_QUESTION_ID = "q_concern_focus";
const CONCERN_OTHER_TEXT_QUESTION_ID = "q_concern_other_text";

function getPreviousImproveAnswer() {
  const latest = getVisibleHistoryResponses()
    .filter((response) => response.id !== appState.editingResponseId)
    .map((response) => {
      const answerMap = new Map((response.answers || []).map((answer) => [answer.questionId, answer]));
      const answer = answerMap.get("q_measure_improve") || answerMap.get("q_measure_improve_campaign");
      const values = (Array.isArray(answer?.value) ? answer.value : [answer?.value])
        .map((value) => normalizeText(value))
        .filter(Boolean)
        // 2026-11-15 に「トイレ・もれ」を「トイレトラブル」に改めた。前の答えも今の選択肢で選べるように読みかえる
        .map((value) => value.replace("【トイレ・もれ】", "【トイレトラブル】"));
      const other = getAnswerValueFromQuestionIds(answerMap, ["q_measure_improve_other", "q_measure_improve_campaign_other"]);
      return values.length ? { response, values, other } : null;
    })
    .filter(Boolean)
    .sort((a, b) => new Date(b.response.submittedAt) - new Date(a.response.submittedAt))[0];
  return latest || null;
}

function prefillPreviousConcernFocus(question, surveyId, draft) {
  if (question?.id !== CONCERN_FOCUS_QUESTION_ID) return null;
  const previous = getPreviousImproveAnswer();
  if (!previous) return null;
  appState.prefilledAnswerKeys = appState.prefilledAnswerKeys || {};
  const key = `${surveyId}:${question.id}`;
  const current = Array.isArray(draft.values[question.id]) ? draft.values[question.id] : [];
  const selectable = previous.values.filter((value) => (question.options || []).includes(value));
  if (!appState.editingResponseId && !current.length && !appState.prefilledAnswerKeys[key] && selectable.length) {
    draft.values[question.id] = selectable.slice();
    if (selectable.includes("その他（自由記述）") && previous.other && !normalizeText(draft.values[CONCERN_OTHER_TEXT_QUESTION_ID])) {
      draft.values[CONCERN_OTHER_TEXT_QUESTION_ID] = previous.other;
    }
    appState.prefilledAnswerKeys[key] = true;
  }
  return previous;
}

function renderPreviousConcernFocusNote(previous) {
  if (!previous) return "";
  const at = new Date(previous.response.submittedAt);
  const date = Number.isNaN(at.getTime()) ? "前回" : `${at.getMonth() + 1}月${at.getDate()}日`;
  const names = previous.values
    .map((value) => (value === "その他（自由記述）" && previous.other ? `その他（${previous.other}）` : value.replace(/^【[^】]+】/, "")))
    .join("、");
  return `
    <div class="question-caption expected-answer-note">
      ${escapeHtml(date)}の計測で選んだお悩み：<strong>${escapeHtml(names)}</strong><br />
      はじめから選んでいます。違っていたら選び直してください。
    </div>
  `;
}

// はじめて開いたときだけ選んでおく（お客様が選び直したら、それを残す）
function prefillExpectedAnswer(question, surveyId, draft, options) {
  if (appState.editingResponseId) return "";
  const expected = getExpectedAnswerFromHistory(question, surveyId);
  if (!expected || !options.includes(expected)) return "";
  appState.prefilledAnswerKeys = appState.prefilledAnswerKeys || {};
  const key = `${surveyId}:${question.id}`;
  if (!normalizeText(draft.values[question.id]) && !appState.prefilledAnswerKeys[key]) {
    draft.values[question.id] = expected;
    appState.prefilledAnswerKeys[key] = true;
  }
  return expected;
}

function renderExpectedAnswerNote(question, expected, chosen) {
  if (!expected) return "";
  const what = question.id === MEASURE_TICKET_PLAN_QUESTION_ID
    ? "回数券の種類"
    : question.id === "q_measure_m_ticket_sheet"
      ? "何枚目"
      : /^q_monitor_final_concern/.test(question.id)
        ? "開始時に選んだお悩み"
        : "回数";
  if (normalizeText(chosen) && normalizeText(chosen) !== expected) {
    return `<div class="question-caption expected-answer-warn">前回までの記録では、${escapeHtml(what)}は「${escapeHtml(expected)}」です。お間違いないかご確認ください（違っていれば、そのまま送っていただいてかまいません）。</div>`;
  }
  return `<div class="question-caption">前回までの記録から「${escapeHtml(expected)}」を選んでいます。違っていたら選び直してください。</div>`;
}

// 計測時アンケートの「施術回数」は、選んだ回数券の種類までにする（6回券なら6回目まで。院長 2026-11-15）
const MEASURE_TREATMENT_COUNT_QUESTION_ID = "q_measure_m_treatment_count";
const MEASURE_TICKET_PLAN_QUESTION_ID = "q_measure_m_ticket_plan";

function getChoiceOptionsForDraft(question, surveyId) {
  const options = Array.isArray(question?.options) ? question.options : [];
  if (question?.id !== MEASURE_TREATMENT_COUNT_QUESTION_ID) return options;
  const plan = String(getDraftValue(surveyId, MEASURE_TICKET_PLAN_QUESTION_ID) || "");
  const limit = Number((plan.match(/(\d+)回券/) || [])[1] || 0);
  if (!limit) return options;
  return options.filter((option) => {
    const n = Number((String(option).match(/^(\d+)回目/) || [])[1] || 0);
    return !n || n <= limit;
  });
}

function getConcernCategoryStateKey(surveyId, questionId) {
  return `${surveyId}:${questionId}`;
}

// 開いているカテゴリの一覧を返す。
// まだ一度も触っていないときは、すでに選ばれている項目のあるカテゴリを開いておく
// （下書きに戻ったときに、何を選んだのか見えないままにしないため）。
// 「全部閉じた」状態と区別したいので、触ったかどうかは値の有無で見る。
function getOpenConcernCategories(surveyId, questionId, selectedOptions = [], categories = SESSION_CONCERN_CATEGORIES) {
  const key = getConcernCategoryStateKey(surveyId, questionId);
  const stored = appState.concernOpenCategoriesByQuestion[key];
  if (Array.isArray(stored)) {
    return stored.filter((id) => categories.some((category) => category.id === id));
  }
  return categories.filter((category) =>
    category.options.some((option) => selectedOptions.includes(option)),
  ).map((category) => category.id);
}

// 同じカテゴリをもう一度押したら閉じる。
// 閉じても選んだ内容は下書きに残る（消えると押し直すたびに選び直しになる）。
function toggleConcernCategory(surveyId, questionId, categoryId, selectedOptions = [], categories = SESSION_CONCERN_CATEGORIES) {
  const key = getConcernCategoryStateKey(surveyId, questionId);
  const open = getOpenConcernCategories(surveyId, questionId, selectedOptions, categories);
  appState.concernOpenCategoriesByQuestion[key] = open.includes(categoryId)
    ? open.filter((id) => id !== categoryId)
    : open.concat(categoryId);
}

// そのカテゴリでいくつ選ばれているか。閉じていても数が見えるようにする。
function countSelectedInCategory(category, selectedOptions = []) {
  return category.options.filter((option) => selectedOptions.includes(option)).length;
}

function isInlineManagedTextareaQuestion(question) {
  return question?.id === SESSION_CONCERN_OTHER_QUESTION_ID || question?.id === SESSION_LIFE_CHANGES_OTHER_QUESTION_ID;
}

function renderQuestionLabel(question, index, surveyId) {
  const required = isQuestionRequired(question, surveyId);
  return `
    <span class="question-title-row">
      <span class="question-title-text">${index + 1}. ${escapeHtml(getQuestionLabel(question, surveyId))}</span>
      <span class="badge ${required ? "required" : "optional"}">${required ? "必須" : "任意"}</span>
    </span>
  `;
}

function renderInlineOtherTextarea(questionId, surveyId, label) {
  return `
    <div class="question-inline-textarea">
      <div class="question-inline-textarea-label">${escapeHtml(label)}</div>
      <textarea data-question-id="${questionId}">${escapeHtml(getDraftValue(surveyId, questionId) || "")}</textarea>
    </div>
  `;
}

function getSurveyAvailability(survey) {
  const nowTime = Date.now();
  const nearDeadlineMs = 3 * 24 * 60 * 60 * 1000;
  if (survey?.acceptingResponses === false) {
    return { open: false, label: "受付停止中", detail: "現在このアンケートは停止しています。", nearDeadline: false };
  }
  if (survey?.startAt && new Date(survey.startAt).getTime() > nowTime) {
    return {
      open: false,
      label: "受付開始前",
      detail: `開始予定: ${formatDate(survey.startAt)}`,
      nearDeadline: false,
    };
  }
  if (survey?.endAt && new Date(survey.endAt).getTime() < nowTime) {
    return {
      open: false,
      label: "受付終了",
      detail: `終了日時: ${formatDate(survey.endAt)}`,
      nearDeadline: false,
    };
  }
  const nearDeadline = survey?.endAt
    ? new Date(survey.endAt).getTime() - nowTime <= nearDeadlineMs
    : false;
  return {
    open: true,
    label: nearDeadline ? "まもなく終了" : "受付中",
    detail: survey?.endAt ? `受付終了: ${formatDate(survey.endAt)}` : "期限指定なし",
    nearDeadline,
  };
}

function getLatestResponseForSurvey(surveyId) {
  const normalizedSurveyId = normalizeText(surveyId);
  if (!normalizedSurveyId) return null;
  return (
    appState.history
      .filter((response) => normalizeText(response?.surveyId) === normalizedSurveyId)
      .sort((a, b) => new Date(b.submittedAt) - new Date(a.submittedAt))[0] || null
  );
}

function getSurveyResubmissionAvailableAt(surveyId) {
  const latestResponse = getLatestResponseForSurvey(surveyId);
  if (!latestResponse?.submittedAt) return "";
  const submittedAt = new Date(latestResponse.submittedAt);
  if (Number.isNaN(submittedAt.getTime())) return "";
  return new Date(submittedAt.getTime() + RESPONSE_EDIT_WINDOW_MS).toISOString();
}

function getSurveyResubmissionCooldownRemainingMs() {
  // 再送信クールダウンは廃止：いつでも再送信できる
  return 0;
}

function canSubmitNewResponseForSurvey(surveyId) {
  return getSurveyResubmissionCooldownRemainingMs(surveyId) <= 0;
}

function buildSurveyResubmissionCooldownMessage(surveyId) {
  const availableAt = getSurveyResubmissionAvailableAt(surveyId);
  if (!availableAt) {
    return "このアンケートは送信後24時間たたないと再送信できません。";
  }
  return `このアンケートは送信後24時間たたないと再送信できません。次は ${formatDate(availableAt)} 以降に送信できます。`;
}

function buildDraftAnswerMap(survey, draft) {
  const map = {};
  survey.questions.forEach((question) => {
    if (question.type === "photo") {
      map[question.id] = getDraftPhotos(survey.id, question.id);
      return;
    }
    const raw = draft.values[question.id];
    if (Array.isArray(raw)) {
      map[question.id] = raw.map(normalizeText).filter(Boolean);
      return;
    }
    const value = normalizeText(raw);
    map[question.id] = value ? [value] : [];
  });
  return map;
}

function isQuestionVisible(question, answerMap, surveyId = appState.selectedSurveyId) {
  if (question?.id === SESSION_TREATMENT_COUNT_QUESTION_ID) {
    // 施術回数は単発のときのみ（キャンペーンは自動カウントするため不要）
    const typeValues = Array.isArray(answerMap[SESSION_TYPE_QUESTION_ID])
      ? answerMap[SESSION_TYPE_QUESTION_ID]
      : [];
    return typeValues.includes("単発");
  }
  // 計測時アンケート：従来の計測時項目（変化を感じたこと・改善したい部分）は初回計測時は非表示
  // 回数券終了時は施術回数を聞かない（6回券なら6回目・10回券なら10回目に決まっている。院長 2026-11-15）
  if (question?.id === "q_measure_m_treatment_count") {
    const timingValues = Array.isArray(answerMap["q_measure_timing"]) ? answerMap["q_measure_timing"] : [];
    if (timingValues.some((v) => String(v).includes("回数券終了"))) return false;
  }
  // 前回選んだお悩み（q_concern_focus）も初回は出さない（まだ1回目。院長 2026-11-15）
  if (question?.id === "q_measure_life_changes" || question?.id === "q_measure_improve" || question?.id === "q_concern_focus") {
    const timingValues = Array.isArray(answerMap["q_measure_timing"]) ? answerMap["q_measure_timing"] : [];
    const isMonitor = timingValues.some((v) => String(v).includes("初回計測") || String(v).includes("モニター"));
    if (isMonitor) return false;
    // 初回でなければ、ふつうの表示条件も見る（次に良くしたいお悩みは回数券終了時とキャンペーン終了時で別の問い。2026-11-15）
  }
  if (surveyId === SESSION_SURVEY_ID && isLegacyBijirisSessionPhotoQuestion(question)) {
    return isBijirisSessionFinalPhotoVisible(answerMap);
  }
  const conditions = getQuestionVisibilityConditions(question);
  if (conditions.length) {
    return conditions.every((condition) => {
      const values = Array.isArray(answerMap[condition.questionId]) ? answerMap[condition.questionId] : [];
      return values.includes(condition.value);
    });
  }
  if (isTicketEndLastPhotoQuestion(question)) {
    return isTicketEndLastPhotoRequired(surveyId);
  }
  return true;
}

function getVisibleQuestions(survey, draft) {
  const answerMap = buildDraftAnswerMap(survey, draft);
  return survey.questions.filter((question) => {
    if (
      question.id === SESSION_TYPE_QUESTION_ID ||
      question.id === SESSION_TICKET_PLAN_QUESTION_ID ||
      question.id === SESSION_TICKET_SHEET_QUESTION_ID ||
      question.id === SESSION_TICKET_ROUND_QUESTION_ID
    ) {
      return false;
    }
    return isQuestionVisible(question, answerMap, survey.id);
  });
}

function isQuestionAnswered(question, surveyId, draft) {
  if (question.type === "photo") {
    return getDraftPhotos(surveyId, question.id).length >= getPhotoQuestionRequiredCount(question, surveyId);
  }
  const raw = draft.values[question.id];
  if (Array.isArray(raw)) return raw.some((item) => normalizeText(item));
  return Boolean(normalizeText(raw));
}

function getProgress(survey, draft) {
  const visibleQuestions = getVisibleQuestions(survey, draft);
  const requiredQuestions = visibleQuestions.filter((question) => isQuestionRequired(question, survey.id));
  const answeredRequired = requiredQuestions.filter((question) =>
    isQuestionAnswered(question, survey.id, draft),
  ).length;
  return {
    total: visibleQuestions.length,
    requiredTotal: requiredQuestions.length,
    answeredRequired,
    percent: requiredQuestions.length
      ? Math.round((answeredRequired / requiredQuestions.length) * 100)
      : 100,
  };
}

function renderPendingNotice() {
  if (!appState.pendingSubmission) return "";
  return `
    <article class="retry-card">
      <strong>未送信の回答があります</strong>
      <div class="meta">${escapeHtml(appState.pendingSubmission.surveyTitle || "アンケート回答")} / ${formatDate(appState.pendingSubmission.savedAt)}</div>
      <p>通信エラーで保存確認ができていません。再送信してください。</p>
      <button class="primary-button" type="button" data-retry-pending>再送信する</button>
    </article>
  `;
}

function setPage(page) {
  if (page !== "login" && !hasCustomerSession()) {
    page = "login";
  }
  const navPage = page === "survey" ? "home" : page;
  // 開いた直後の「読み込んでいます…」を隠す（index.html の bootLoading）
  const bootLoading = document.getElementById("bootLoading");
  if (bootLoading) bootLoading.hidden = true;
  document.querySelectorAll(".page").forEach((node) => {
    node.classList.toggle("active", node.id === `page-${page}`);
  });
  document.querySelectorAll(".nav-button").forEach((button) => {
    button.classList.toggle("active", button.dataset.page === navPage);
  });
  if (bottomNav) {
    bottomNav.hidden = !hasCustomerSession();
  }
  updatePushUi();
  updateBijirisNotificationUi();
  if (page === "home") {
    renderSurveys();
  }
  if (page === "bijiris") {
    renderBijirisPosts();
    if (!appState.bijirisLoading) {
      void loadBijirisPosts();
    }
  }
  if ((page === "history" || page === "home" || page === "measurements") && hasCustomerSession()) {
    void loadHistory();
  }
  if (page === "measurements" && hasCustomerSession()) {
    void loadAnalysisSheets();
  }
}

// 院長が「出す」にした分析シートの一覧（2026-11-15）。見る口の URL はサーバーが15分だけ使えるように作るので、
// 計測記録を開いたとき・更新を押したとき・開いたままなら10分ごとに取り直す。中身は端末に残さない。
const ANALYSIS_SHEETS_REFRESH_MS = 10 * 60 * 1000;
async function loadAnalysisSheets(force = false) {
  if (!hasCustomerSession() || !api.getCustomerToken()) return;
  if (!force && Date.now() - appState.analysisSheetsLoadedAt < 60 * 1000) return;
  try {
    const r = await api.request("/api/analysis-sheets");
    appState.analysisSheets = Array.isArray(r && r.sheets) ? r.sheets : [];
    appState.analysisSheetsError = "";
    appState.analysisSheetsLoadedAt = Date.now();
  } catch (error) {
    appState.analysisSheetsError = "分析シートを読み込めませんでした。少し時間をおいて「更新」を押してください。";
  }
  renderMeasurements();
}
setInterval(() => {
  const 計測を開いている = document.querySelector("#page-measurements.active");
  if (計測を開いている && document.visibilityState === "visible" &&
      Date.now() - appState.analysisSheetsLoadedAt > ANALYSIS_SHEETS_REFRESH_MS) {
    void loadAnalysisSheets(true);
  }
}, 60 * 1000);

function renderAnalysisSheets() {
  if (appState.analysisSheetsError && !appState.analysisSheets.length) {
    return `<article class="history-card"><strong>分析シート</strong><div class="empty">${escapeHtml(appState.analysisSheetsError)}</div></article>`;
  }
  if (!appState.analysisSheets.length) return "";
  return `
    <article class="history-card analysis-sheets">
      <strong>分析シート</strong>
      <div class="meta">まゆみ助産院がお作りした分析シートです。「見る」で開き、「保存する」で端末に保存できます。</div>
      <ul class="analysis-sheet-list">
        ${appState.analysisSheets.map((sheet) => `
          <li class="analysis-sheet-item">
            <div class="analysis-sheet-name">
              <span aria-hidden="true">${sheet.isPdf ? "📄" : "🖼"}</span>
              <span>${escapeHtml(sheet.title || "分析シート")}</span>
              ${sheet.madeOn ? `<span class="meta">${escapeHtml(formatDateOnly(sheet.madeOn))}</span>` : ""}
            </div>
            <div class="analysis-sheet-actions">
              <a class="secondary-button" href="${escapeHtml(sheet.url)}" target="_blank" rel="noopener">見る</a>
              <a class="secondary-button" href="${escapeHtml(sheet.url)}?dl=1" rel="noopener">保存する</a>
            </div>
          </li>
        `).join("")}
      </ul>
    </article>
  `;
}

async function loadSurveys() {
  // 前回の一覧が出ているなら、それを消してまで「読み込み中」に差し替えない。
  if (!appState.surveys.length) {
    surveyList.innerHTML = `<div class="empty">読み込み中です。</div>`;
  }
  try {
    const result = await api.request("/api/public/surveys");
    const surveys = Array.isArray(result.surveys) ? result.surveys : [];
    appState.surveys = surveys.length ? surveys : getFallbackSurveys();
    appState.publicInfo = {
      dataPolicyText: result.dataPolicyText || "",
      requireConsent: result.requireConsent === false ? false : true,
      consentText: result.consentText || "",
      milestoneRewardConfig: normalizeMilestoneRewardConfig(result.milestoneRewardConfig),
      campaignStampEnabled: result.campaignStampEnabled === false ? false : true,
      version: result.version || APP_VERSION,
      pushAppId: result.pushAppId || getConfiguredPushAppId(),
    };
    saveSnapshot({ surveys: appState.surveys, publicInfo: appState.publicInfo });
    renderSurveys();
    renderAnswerPanel();
    void initializePushNotifications();
  } catch (error) {
    reportClientError("customer.loadSurveys", error);
    const fallbackSurveys = getFallbackSurveys();
    if (fallbackSurveys.length) {
      appState.surveys = fallbackSurveys;
      renderSurveys();
      renderAnswerPanel();
      void initializePushNotifications();
      showToast("アンケート取得に失敗したため、保存済みの一覧を表示しています。");
      return;
    }
    surveyList.innerHTML = `<div class="empty">${escapeHtml(error.message || "アンケートを読み込めませんでした。")}</div>`;
  }
}

function normalizeBijirisContentFile(file, kind = "photo") {
  return {
    kind: normalizeText(file?.kind || kind) || kind,
    name: normalizeText(file?.name) || (kind === "pdf" ? "資料" : "写真"),
    title: normalizeText(file?.title),
    type: normalizeText(file?.type || file?.mimeType),
    fileId: normalizeText(file?.fileId),
    url: normalizeText(file?.url),
    previewUrl: normalizeText(file?.previewUrl),
    downloadUrl: normalizeText(file?.downloadUrl),
    thumbnailUrl: normalizeText(file?.thumbnailUrl),
    thumbnailFileId: normalizeText(file?.thumbnailFileId),
  };
}

function normalizeBijirisPost(post) {
  return {
    id: normalizeText(post?.id),
    title: normalizeText(post?.title),
    category: normalizeText(post?.category),
    summary: normalizeText(post?.summary),
    body: normalizeText(post?.body),
    status: normalizeText(post?.status) || "draft",
    pinned: post?.pinned === true,
    createdAt: normalizeText(post?.createdAt),
    updatedAt: normalizeText(post?.updatedAt),
    publishedAt: normalizeText(post?.publishedAt),
    photos: (Array.isArray(post?.photos) ? post.photos : [])
      .map((file) => normalizeBijirisContentFile(file, "photo"))
      .filter((file) => file.fileId || file.url || file.previewUrl || file.downloadUrl),
    documents: (Array.isArray(post?.documents) ? post.documents : [])
      .map((file) => normalizeBijirisContentFile(file, "pdf"))
      .filter((file) => file.fileId || file.url || file.previewUrl || file.downloadUrl),
  };
}

function getSelectedBijirisPost() {
  return appState.bijirisPosts.find((post) => post.id === appState.selectedBijirisPostId) || null;
}

function getBijirisFavoriteProfileKey(customer = appState.customer) {
  const name = normalizeText(customer?.name);
  const nameKana = normalizeText(customer?.nameKana);
  if (!name && !nameKana) return "";
  return [name, nameKana].filter(Boolean).join("::");
}

function getBijirisFavoriteIds() {
  const profileKey = getBijirisFavoriteProfileKey();
  if (!profileKey) return new Set();
  const ids = Array.isArray(appState.bijirisFavoritesByCustomer?.[profileKey])
    ? appState.bijirisFavoritesByCustomer[profileKey]
    : [];
  return new Set(ids.map((value) => normalizeText(value)).filter(Boolean));
}

function saveBijirisFavoriteIds(ids) {
  const profileKey = getBijirisFavoriteProfileKey();
  if (!profileKey) return;
  const nextFavorites = {
    ...(appState.bijirisFavoritesByCustomer && typeof appState.bijirisFavoritesByCustomer === "object"
      ? appState.bijirisFavoritesByCustomer
      : {}),
  };
  const normalizedIds = Array.from(new Set((Array.isArray(ids) ? ids : []).map((value) => normalizeText(value)).filter(Boolean)));
  if (normalizedIds.length) {
    nextFavorites[profileKey] = normalizedIds;
  } else {
    delete nextFavorites[profileKey];
  }
  appState.bijirisFavoritesByCustomer = nextFavorites;
  saveLocal(BIJIRIS_FAVORITES_KEY, nextFavorites);
}

function isBijirisFavorite(postId) {
  return getBijirisFavoriteIds().has(normalizeText(postId));
}

function toggleBijirisFavorite(postId) {
  const normalizedId = normalizeText(postId);
  if (!normalizedId || !hasCustomerSession()) return;
  const favoriteIds = getBijirisFavoriteIds();
  const alreadySaved = favoriteIds.has(normalizedId);
  if (alreadySaved) {
    favoriteIds.delete(normalizedId);
  } else {
    favoriteIds.add(normalizedId);
  }
  saveBijirisFavoriteIds(Array.from(favoriteIds));
  renderBijirisPosts();
  showToast(alreadySaved ? "お気に入りを解除しました。" : "お気に入りに保存しました。");
}

function createEmptyBijirisReaderState() {
  return {
    readIds: [],
    readLaterIds: [],
    historyIds: [],
  };
}

function getBijirisPostReadToken(postOrId) {
  const post = typeof postOrId === "object"
    ? postOrId
    : appState.bijirisPosts.find((item) => item.id === normalizeText(postOrId));
  const postId = normalizeText(post?.id || postOrId);
  const version = normalizeText(post?.updatedAt || post?.publishedAt || post?.createdAt);
  if (!postId) return "";
  return version ? `${postId}::${version}` : postId;
}

function getBijirisReaderStateProfileKey(customer = appState.customer) {
  return getBijirisFavoriteProfileKey(customer);
}

function getBijirisReaderState() {
  const profileKey = getBijirisReaderStateProfileKey();
  if (!profileKey) return createEmptyBijirisReaderState();
  const saved = appState.bijirisReaderStateByCustomer?.[profileKey];
  return {
    readIds: Array.isArray(saved?.readIds) ? saved.readIds.map((value) => normalizeText(value)).filter(Boolean) : [],
    readLaterIds: Array.isArray(saved?.readLaterIds) ? saved.readLaterIds.map((value) => normalizeText(value)).filter(Boolean) : [],
    historyIds: Array.isArray(saved?.historyIds) ? saved.historyIds.map((value) => normalizeText(value)).filter(Boolean) : [],
  };
}

function saveBijirisReaderState(nextState) {
  const profileKey = getBijirisReaderStateProfileKey();
  if (!profileKey) return;
  const normalized = {
    readIds: Array.from(new Set((Array.isArray(nextState?.readIds) ? nextState.readIds : []).map((value) => normalizeText(value)).filter(Boolean))),
    readLaterIds: Array.from(new Set((Array.isArray(nextState?.readLaterIds) ? nextState.readLaterIds : []).map((value) => normalizeText(value)).filter(Boolean))),
    historyIds: Array.from(new Set((Array.isArray(nextState?.historyIds) ? nextState.historyIds : []).map((value) => normalizeText(value)).filter(Boolean))).slice(0, BIJIRIS_HISTORY_LIMIT),
  };
  const nextMap = {
    ...(appState.bijirisReaderStateByCustomer && typeof appState.bijirisReaderStateByCustomer === "object"
      ? appState.bijirisReaderStateByCustomer
      : {}),
    [profileKey]: normalized,
  };
  appState.bijirisReaderStateByCustomer = nextMap;
  saveLocal(BIJIRIS_READER_STATE_KEY, nextMap);
}

function isBijirisRead(postId) {
  const token = getBijirisPostReadToken(postId);
  if (!token) return false;
  return getBijirisReaderState().readIds.includes(token);
}

function isBijirisReadLater(postId) {
  return getBijirisReaderState().readLaterIds.includes(normalizeText(postId));
}

function toggleBijirisReadLater(postId) {
  const normalizedId = normalizeText(postId);
  if (!normalizedId || !hasCustomerSession()) return;
  const nextState = getBijirisReaderState();
  const current = new Set(nextState.readLaterIds);
  const alreadySaved = current.has(normalizedId);
  if (alreadySaved) current.delete(normalizedId);
  else current.add(normalizedId);
  nextState.readLaterIds = Array.from(current);
  saveBijirisReaderState(nextState);
  renderBijirisPosts();
  showToast(alreadySaved ? "あとで読むを解除しました。" : "あとで読むに保存しました。");
}

function recordBijirisView(postId) {
  const normalizedId = normalizeText(postId);
  if (!normalizedId || !hasCustomerSession()) return;
  const nextState = getBijirisReaderState();
  const readIds = new Set(nextState.readIds);
  const readToken = getBijirisPostReadToken(normalizedId);
  if (readToken) readIds.add(readToken);
  nextState.readIds = Array.from(readIds);
  nextState.historyIds = [normalizedId]
    .concat(nextState.historyIds.filter((value) => value !== normalizedId))
    .slice(0, BIJIRIS_HISTORY_LIMIT);
  saveBijirisReaderState(nextState);
}

function migrateBijirisReaderStateTokens() {
  if (!hasCustomerSession() || !appState.bijirisPosts.length) return;
  const currentState = getBijirisReaderState();
  let changed = false;
  const migratedReadIds = currentState.readIds
    .map((value) => {
      const normalized = normalizeText(value);
      if (!normalized || normalized.includes("::")) return normalized;
      const token = getBijirisPostReadToken(normalized);
      if (token && token !== normalized) changed = true;
      return token || normalized;
    })
    .filter(Boolean);
  if (!changed) return;
  saveBijirisReaderState({
    ...currentState,
    readIds: migratedReadIds,
  });
}

function getBijirisRecentHistoryPosts() {
  const historyIds = getBijirisReaderState().historyIds;
  if (!historyIds.length) return [];
  const postMap = new Map(appState.bijirisPosts.map((post) => [post.id, post]));
  return historyIds.map((id) => postMap.get(id)).filter(Boolean);
}

function getUnreadBijirisPosts() {
  return sortBijirisPosts(appState.bijirisPosts).filter((post) => !isBijirisRead(post));
}

function getNewUnreadBijirisPosts() {
  return getUnreadBijirisPosts().filter((post) => isBijirisPostNew(post));
}

function getUnreadBijirisCountByCategory(category) {
  const normalized = normalizeText(category);
  if (!normalized) return 0;
  return getUnreadBijirisPosts().filter((post) => normalizeText(post.category) === normalized).length;
}

function getBijirisConcernAudience(audienceId = appState.selectedBijirisConcernAudience) {
  return BIJIRIS_CONCERN_GUIDES.find((audience) => audience.id === audienceId) || BIJIRIS_CONCERN_GUIDES[0];
}

function getSelectedBijirisConcern() {
  const audience = getBijirisConcernAudience();
  return audience.groups
    .flatMap((group) => group.concerns)
    .find((concern) => concern.id === appState.selectedBijirisConcernId) || null;
}

function doesBijirisPostMatchConcern(post, concern) {
  if (!concern) return true;
  const source = getBijirisSearchSource(post);
  return concern.terms.some((term) => source.includes(normalizeText(term).toLocaleLowerCase()));
}

function getBijirisListMode() {
  if (appState.showUnreadBijirisOnly) return "unread";
  if (appState.showFavoriteBijirisOnly) return "favorites";
  if (appState.showReadLaterBijirisOnly) return "read-later";
  return "all";
}

function setBijirisListMode(mode) {
  appState.showUnreadBijirisOnly = mode === "unread";
  appState.showFavoriteBijirisOnly = mode === "favorites";
  appState.showReadLaterBijirisOnly = mode === "read-later";
}

function setBijirisConcernAudience(audienceId) {
  const audience = getBijirisConcernAudience(audienceId);
  appState.selectedBijirisConcernAudience = audience.id;
  const concernExists = audience.groups.some((group) =>
    group.concerns.some((concern) => concern.id === appState.selectedBijirisConcernId),
  );
  if (!concernExists) {
    appState.selectedBijirisConcernId = "";
  }
}

function normalizeBijirisCategoryPath(path) {
  return (Array.isArray(path) ? path : [])
    .map((segment) => normalizeText(segment))
    .filter(Boolean);
}

function splitBijirisCategoryPath(category) {
  const normalized = normalizeText(category);
  if (!normalized) return ["豆知識"];
  const segments = normalized
    .split(/\s*>\s*/)
    .map((segment) => normalizeText(segment))
    .filter(Boolean);
  return segments.length ? segments : ["豆知識"];
}

function doesBijirisPostMatchCategoryPath(post, path = appState.selectedBijirisCategoryPath) {
  const targetPath = normalizeBijirisCategoryPath(path);
  if (!targetPath.length) return true;
  const postPath = splitBijirisCategoryPath(post?.category);
  return targetPath.every((segment, index) => postPath[index] === segment);
}

function getBijirisBaseFilteredPosts() {
  let posts = sortBijirisPosts(appState.bijirisPosts);
  const searchQuery = normalizeText(appState.bijirisSearchQuery).toLocaleLowerCase();
  if (searchQuery) {
    const searchTerms = searchQuery.split(/\s+/).filter(Boolean);
    posts = posts.filter((post) => {
      const source = getBijirisSearchSource(post);
      return searchTerms.every((term) => source.includes(term));
    });
  }
  if (appState.showUnreadBijirisOnly) {
    posts = posts.filter((post) => !isBijirisRead(post.id));
  }
  if (appState.showFavoriteBijirisOnly) {
    const favoriteIds = getBijirisFavoriteIds();
    posts = posts.filter((post) => favoriteIds.has(post.id));
  }
  if (appState.showReadLaterBijirisOnly) {
    const readLaterIds = new Set(getBijirisReaderState().readLaterIds);
    posts = posts.filter((post) => readLaterIds.has(post.id));
  }
  return posts;
}

function syncSelectedBijirisCategoryPath() {
  let nextPath = normalizeBijirisCategoryPath(appState.selectedBijirisCategoryPath);
  const posts = getBijirisBaseFilteredPosts();
  while (nextPath.length && !posts.some((post) => doesBijirisPostMatchCategoryPath(post, nextPath))) {
    nextPath = nextPath.slice(0, -1);
  }
  appState.selectedBijirisCategoryPath = nextPath;
}

function getCurrentBijirisCategoryPosts() {
  syncSelectedBijirisCategoryPath();
  return getBijirisBaseFilteredPosts().filter((post) => doesBijirisPostMatchCategoryPath(post));
}

function getBijirisCategoryChildren(path = appState.selectedBijirisCategoryPath) {
  const targetPath = normalizeBijirisCategoryPath(path);
  const children = new Map();
  getBijirisBaseFilteredPosts()
    .filter((post) => doesBijirisPostMatchCategoryPath(post, targetPath))
    .forEach((post) => {
      const segments = splitBijirisCategoryPath(post?.category);
      const nextSegment = segments[targetPath.length];
      if (!nextSegment) return;
      const current = children.get(nextSegment) || {
        label: nextSegment,
        path: targetPath.concat(nextSegment),
        totalCount: 0,
        unreadCount: 0,
      };
      current.totalCount += 1;
      if (!isBijirisRead(post.id)) current.unreadCount += 1;
      children.set(nextSegment, current);
    });
  return Array.from(children.values()).sort((a, b) => a.label.localeCompare(b.label, "ja"));
}

function getCurrentBijirisCategoryLabel() {
  const path = normalizeBijirisCategoryPath(appState.selectedBijirisCategoryPath);
  return path.length ? path.join(" / ") : "カテゴリ一覧";
}

function getBijirisEmptyMessage() {
  if (appState.showFavoriteBijirisOnly) {
    return "お気に入りはまだありません。";
  }
  if (appState.showReadLaterBijirisOnly) {
    return "あとで読むはまだありません。";
  }
  if (appState.showUnreadBijirisOnly) {
    return normalizeBijirisCategoryPath(appState.selectedBijirisCategoryPath).length
      ? `${getCurrentBijirisCategoryLabel()} に未読の豆知識はありません。`
      : "未読の豆知識はありません。";
  }
  if (normalizeText(appState.bijirisSearchQuery)) {
    return "検索条件に合う豆知識はありません。";
  }
  if (normalizeBijirisCategoryPath(appState.selectedBijirisCategoryPath).length) {
    return `${getCurrentBijirisCategoryLabel()} の豆知識はまだありません。`;
  }
  return "まだ豆知識の投稿はありません。";
}

function getBijirisSearchSource(post) {
  return [
    post?.title,
    post?.category,
    post?.summary,
    post?.body,
    ...(Array.isArray(post?.documents) ? post.documents.map((file) => file.name) : []),
    ...(Array.isArray(post?.photos) ? post.photos.map((file) => file.name) : []),
  ]
    .map((value) => normalizeText(value))
    .filter(Boolean)
    .join("\n")
    .toLocaleLowerCase();
}

function getAnswerValueTokens(value) {
  return normalizeText(value)
    .split(/\s*,\s*|\n+/)
    .map((item) => normalizeText(item))
    .filter(Boolean);
}

function collectCustomerInterestTopics() {
  const matchedTopics = new Set();
  getVisibleHistoryResponses().forEach((response) => {
    (Array.isArray(response?.answers) ? response.answers : []).forEach((answer) => {
      const value = normalizeText(answer?.value);
      if (!value) return;
      BIJIRIS_RECOMMENDATION_TOPICS.forEach((topic) => {
        if (topic.answerTerms.some((term) => value.includes(term))) {
          matchedTopics.add(topic.id);
        }
      });
    });
  });
  return Array.from(matchedTopics);
}

function getPostTopicIds(post) {
  const source = getBijirisSearchSource(post);
  return BIJIRIS_RECOMMENDATION_TOPICS
    .filter((topic) => topic.postTerms.some((term) => source.includes(term)))
    .map((topic) => topic.id);
}

function scoreBijirisPostForTopics(post, topicIds) {
  if (!topicIds.length) return 0;
  const source = getBijirisSearchSource(post);
  let score = 0;
  topicIds.forEach((topicId) => {
    const topic = BIJIRIS_RECOMMENDATION_TOPICS.find((item) => item.id === topicId);
    if (!topic) return;
    if (topic.postTerms.some((term) => source.includes(term))) {
      score += 3;
    }
  });
  return score;
}

function getRecommendedBijirisPosts(limit = 3, excludeIds = []) {
  const exclude = new Set((Array.isArray(excludeIds) ? excludeIds : []).map((value) => normalizeText(value)).filter(Boolean));
  const topics = collectCustomerInterestTopics();
  const scored = sortBijirisPosts(appState.bijirisPosts)
    .filter((post) => !exclude.has(post.id))
    .map((post) => ({
      post,
      score: scoreBijirisPostForTopics(post, topics),
    }))
    .filter((entry) => entry.score > 0)
    .sort((a, b) => {
      if (b.score !== a.score) return b.score - a.score;
      if (Boolean(b.post?.pinned) !== Boolean(a.post?.pinned)) return b.post?.pinned ? 1 : -1;
      return new Date(b.post?.publishedAt || b.post?.updatedAt || 0) - new Date(a.post?.publishedAt || a.post?.updatedAt || 0);
    })
    .map((entry) => entry.post);
  if (scored.length) return scored.slice(0, limit);
  return sortBijirisPosts(appState.bijirisPosts)
    .filter((post) => !exclude.has(post.id))
    .slice(0, limit);
}

function getRelatedBijirisPosts(post, limit = 3) {
  const baseTopics = new Set(getPostTopicIds(post));
  return sortBijirisPosts(appState.bijirisPosts)
    .filter((item) => item.id !== post.id)
    .map((item) => {
      let score = 0;
      if (normalizeText(item.category) && normalizeText(item.category) === normalizeText(post.category)) {
        score += 3;
      }
      const sharedTopics = getPostTopicIds(item).filter((topicId) => baseTopics.has(topicId)).length;
      score += sharedTopics * 2;
      return { post: item, score };
    })
    .filter((entry) => entry.score > 0)
    .sort((a, b) => {
      if (b.score !== a.score) return b.score - a.score;
      return new Date(b.post?.publishedAt || b.post?.updatedAt || 0) - new Date(a.post?.publishedAt || a.post?.updatedAt || 0);
    })
    .slice(0, limit)
    .map((entry) => entry.post);
}

function createPdfThumbnailDataUrl(fileName) {
  const label = normalizeText(fileName || "PDF").replace(/\.pdf$/i, "").slice(0, 24);
  const svg = `
    <svg xmlns="http://www.w3.org/2000/svg" width="360" height="240" viewBox="0 0 360 240">
      <rect width="360" height="240" rx="18" fill="#fbf7f2"/>
      <rect x="20" y="20" width="320" height="200" rx="14" fill="#ffffff" stroke="#eadfd2"/>
      <rect x="40" y="38" width="74" height="28" rx="8" fill="#c95f50"/>
      <text x="77" y="57" text-anchor="middle" font-family="Arial, sans-serif" font-size="16" font-weight="700" fill="#ffffff">PDF</text>
      <text x="40" y="102" font-family="Arial, sans-serif" font-size="20" font-weight="700" fill="#5b493d">${escapeHtml(label)}</text>
      <text x="40" y="138" font-family="Arial, sans-serif" font-size="14" fill="#866f60">資料を開いて確認できます</text>
    </svg>
  `;
  return `data:image/svg+xml;charset=UTF-8,${encodeURIComponent(svg)}`;
}

function extractDriveFileId(url) {
  const value = normalizeText(url);
  const match = value.match(/\/d\/([^/]+)/) || value.match(/[?&]id=([^&]+)/);
  return match ? match[1] : "";
}

function buildDriveThumbnailUrl(fileId) {
  return fileId ? `https://drive.google.com/thumbnail?id=${encodeURIComponent(fileId)}&sz=w1200` : "";
}

function getBijirisDocumentDisplayTitle(file, index = 0) {
  return normalizeText(file?.title || String(file?.name || "").replace(/\.pdf$/i, "") || `資料${index + 1}`);
}

function getBijirisDocumentThumbnailSrc(file) {
  const thumbnailFileId =
    normalizeText(file?.thumbnailFileId) ||
    extractDriveFileId(file?.thumbnailUrl || file?.previewUrl || file?.url || "");
  return buildDriveThumbnailUrl(thumbnailFileId) || normalizeText(file?.thumbnailUrl) || createPdfThumbnailDataUrl(getBijirisDocumentDisplayTitle(file));
}

function sortBijirisPosts(posts) {
  return posts.slice().sort((a, b) => {
    if (Boolean(b?.pinned) !== Boolean(a?.pinned)) {
      return b?.pinned ? 1 : -1;
    }
    const aTime = new Date(a?.publishedAt || a?.updatedAt || a?.createdAt || 0).getTime();
    const bTime = new Date(b?.publishedAt || b?.updatedAt || b?.createdAt || 0).getTime();
    return bTime - aTime;
  });
}

function isBijirisPostNew(post) {
  const publishedAt = normalizeText(post?.publishedAt) || normalizeText(post?.createdAt) || normalizeText(post?.updatedAt);
  if (!publishedAt) return false;
  const publishedTime = new Date(publishedAt).getTime();
  if (!Number.isFinite(publishedTime)) return false;
  return Date.now() - publishedTime <= BIJIRIS_NEW_BADGE_DAYS * 24 * 60 * 60 * 1000;
}

function getBijirisCategories(posts) {
  const categories = [];
  const seen = new Set();
  sortBijirisPosts(posts).forEach((post) => {
    const category = normalizeText(post?.category);
    if (!category || seen.has(category)) return;
    seen.add(category);
    categories.push(category);
  });
  return categories;
}

function getFilteredBijirisPosts() {
  return getCurrentBijirisCategoryPosts();
}

function renderBijirisBadges(post) {
  return `
    ${post.pinned ? `<span class="badge closed">重要</span>` : ""}
    ${isBijirisPostNew(post) ? `<span class="badge warn">新着</span>` : ""}
    ${post.photos.length ? `<span class="badge draft">写真${post.photos.length}</span>` : ""}
    ${post.documents.length ? `<span class="badge">PDF${post.documents.length}</span>` : ""}
  `;
}

function renderBijirisHomeNotice() {
  if (!hasCustomerSession() || !appState.bijirisPosts.length) return "";
  const unreadCount = getUnreadBijirisPosts().length;
  const newUnreadCount = getNewUnreadBijirisPosts().length;
  const readLaterCount = getBijirisReaderState().readLaterIds.length;
  if (!unreadCount && !newUnreadCount && !readLaterCount) return "";
  return `
    <article class="history-card bijiris-home-notice">
      <div class="section-head">
        <div>
          <strong>豆知識のお知らせ</strong>
          <div class="meta">
            ${
              newUnreadCount
                ? `新着 ${newUnreadCount}件 / 未読 ${unreadCount}件`
                : `未読 ${unreadCount}件`
            }
            ${readLaterCount ? ` / あとで読む ${readLaterCount}件` : ""}
          </div>
        </div>
        <button class="ghost-button" type="button" data-open-bijiris-home>豆知識を見る</button>
      </div>
    </article>
  `;
}

function renderBijirisListSwitcher() {
  const currentMode = getBijirisListMode();
  const favoriteCount = sortBijirisPosts(appState.bijirisPosts).filter((post) => isBijirisFavorite(post.id)).length;
  const unreadCount = getUnreadBijirisPosts().length;
  const readLaterCount = getBijirisReaderState().readLaterIds.length;
  return `
    <div class="history-card bijiris-list-switcher">
      <div class="section-head">
        <div>
          <strong>表示条件</strong>
          <div class="meta">未読 ${unreadCount}件 / お気に入り ${favoriteCount}件 / あとで読む ${readLaterCount}件</div>
        </div>
      </div>
      <div class="bijiris-filter-row">
        <button
          class="bijiris-filter-chip ${currentMode === "all" ? "active" : ""}"
          type="button"
          data-bijiris-list-mode="all"
        >
          すべて
        </button>
        <button
          class="bijiris-filter-chip ${currentMode === "unread" ? "active" : ""}"
          type="button"
          data-bijiris-list-mode="unread"
        >
          未読のみ
        </button>
        <button
          class="bijiris-filter-chip ${currentMode === "favorites" ? "active" : ""}"
          type="button"
          data-bijiris-list-mode="favorites"
        >
          お気に入り⭐️
        </button>
        <button
          class="bijiris-filter-chip ${currentMode === "read-later" ? "active" : ""}"
          type="button"
          data-bijiris-list-mode="read-later"
        >
          あとで読む
        </button>
      </div>
    </div>
  `;
}

function renderBijirisDiscoverPanel() {
  const currentPath = normalizeBijirisCategoryPath(appState.selectedBijirisCategoryPath);
  const scopedPosts = getCurrentBijirisCategoryPosts();
  const favoriteCount = sortBijirisPosts(appState.bijirisPosts).filter((post) => isBijirisFavorite(post.id)).length;
  const readerState = getBijirisReaderState();
  const unreadCount = getUnreadBijirisPosts().length;
  const newUnreadCount = getNewUnreadBijirisPosts().length;
  const currentMode = getBijirisListMode();
  const categorySelects = [];
  let selectPath = [];
  let level = 0;
  while (true) {
    const options = getBijirisCategoryChildren(selectPath);
    if (!options.length && level > 0) break;
    const selectedValue = currentPath[level] || "";
    categorySelects.push(`
      <label>
        ${level === 0 ? "カテゴリ" : `詳細カテゴリ ${level}`}
        <select data-bijiris-category-level="${level}">
          <option value="">${level === 0 ? "すべてのカテゴリ" : "ここで絞り込みを止める"}</option>
          ${options
            .map((option) => `
              <option value="${escapeHtml(option.label)}" ${option.label === selectedValue ? "selected" : ""}>
                ${escapeHtml(option.label)} (${option.totalCount})
              </option>
            `)
            .join("")}
        </select>
      </label>
    `);
    if (!selectedValue) break;
    selectPath = selectPath.concat(selectedValue);
    level += 1;
  }
  return `
    <div class="history-card bijiris-discover-card">
      <div class="section-head bijiris-toolbar-head">
        <div>
          <strong>探す</strong>
          <div class="meta">
            ${
              currentPath.length
                ? `新着 ${newUnreadCount}件 / 未読 ${unreadCount}件 / 絞り込み中`
                : `新着 ${newUnreadCount}件 / 未読 ${unreadCount}件 / カテゴリやキーワードで探せます。`
            }
          </div>
        </div>
      </div>
      <label>
        キーワード検索
        <input
          id="bijirisSearchInput"
          type="search"
          placeholder="例: 尿もれ / 骨盤底筋 / 産後 / 姿勢"
          value="${escapeHtml(appState.bijirisSearchQuery)}"
        />
      </label>
      <div class="bijiris-category-select-stack">
        ${categorySelects.join("")}
      </div>
      <div class="meta">
        ${
          currentPath.length
            ? `選択中: ${escapeHtml(currentPath.join(" > "))} / 投稿 ${scopedPosts.length}件`
            : `カテゴリ未選択 / 投稿 ${scopedPosts.length}件`
        }
      </div>
      <div class="bijiris-filter-row bijiris-filter-row-secondary">
        <button class="bijiris-filter-chip ${currentMode === "unread" ? "active" : ""}" type="button" data-bijiris-unread-filter>
          ${currentMode === "unread" ? "未読のみ表示中" : "未読のみ"}
        </button>
        <button class="bijiris-filter-chip ${currentMode === "favorites" ? "active" : ""}" type="button" data-bijiris-favorite-filter>
          ${currentMode === "favorites" ? "お気に入りのみ表示中" : "お気に入りのみ"}
        </button>
        <button class="bijiris-filter-chip ${currentMode === "read-later" ? "active" : ""}" type="button" data-bijiris-read-later-filter>
          ${currentMode === "read-later" ? "あとで読むのみ表示中" : "あとで読むのみ"}
        </button>
        <span class="meta">お気に入り ${favoriteCount}件 / あとで読む ${readerState.readLaterIds.length}件</span>
      </div>
    </div>
  `;
}

function renderMultilineText(text) {
  const value = normalizeText(text);
  if (!value) return "";
  return value
    .split(/\n{2,}/)
    .map((block) => `<p>${escapeHtml(block).replaceAll("\n", "<br />")}</p>`)
    .join("");
}

function renderBijirisDocumentPreview(file, index, compact = false) {
  const openHref = normalizeText(file?.previewUrl || file?.url || file?.downloadUrl || "#");
  const downloadHref = normalizeText(file?.downloadUrl || file?.url || file?.previewUrl || "#");
  const thumbnail = getBijirisDocumentThumbnailSrc(file);
  const title = getBijirisDocumentDisplayTitle(file, index);
  return `
    <article class="history-card bijiris-document-card ${compact ? "compact" : ""}">
      <img class="bijiris-document-thumb" src="${escapeHtml(thumbnail)}" alt="${escapeHtml(title)}" />
      <strong>${escapeHtml(title)}</strong>
      <div class="meta">${escapeHtml(file.name || `document_${index + 1}.pdf`)}</div>
      <div class="action-row">
        <a class="ghost-button bijiris-document-action" href="${escapeHtml(openHref)}" target="_blank" rel="noreferrer">PDFを開く</a>
        <a class="ghost-button bijiris-document-action" href="${escapeHtml(downloadHref)}" target="_blank" rel="noreferrer">ダウンロード</a>
      </div>
    </article>
  `;
}

function renderBijirisDocumentPreviewLink(file, index, compact = false) {
  const href = normalizeText(file?.previewUrl || file?.url || file?.downloadUrl || "#");
  const title = getBijirisDocumentDisplayTitle(file, index);
  const fileName = normalizeText(file?.name || `document_${index + 1}.pdf`);
  return `
    <a
      class="history-card bijiris-document-card bijiris-document-preview-link ${compact ? "compact" : ""}"
      href="${escapeHtml(href)}"
      target="_blank"
      rel="noreferrer"
      data-bijiris-action-stop
    >
      <img class="bijiris-document-thumb" src="${escapeHtml(getBijirisDocumentThumbnailSrc(file))}" alt="${escapeHtml(title)}" />
      <strong>${escapeHtml(title)}</strong>
      <div class="meta">${escapeHtml(fileName)}</div>
    </a>
  `;
}

function renderBijirisListDocumentPreview(file, index, compact = false) {
  const title = getBijirisDocumentDisplayTitle(file, index);
  const fileName = normalizeText(file?.name || `document_${index + 1}.pdf`);
  return `
    <article class="history-card bijiris-media-preview-card bijiris-document-card ${compact ? "compact" : ""}">
      <img class="bijiris-document-thumb" src="${escapeHtml(getBijirisDocumentThumbnailSrc(file))}" alt="${escapeHtml(title)}" />
      <div class="bijiris-media-preview-copy">
        <span class="badge">PDF</span>
        <strong>${escapeHtml(title)}</strong>
        <div class="meta">${escapeHtml(fileName)}</div>
      </div>
    </article>
  `;
}

function renderBijirisListPhotoPreview(file, index, compact = false) {
  const title = normalizeText(file?.name || `写真${index + 1}`);
  const preview = getBijirisPhotoPreviewSrc(file);
  return `
    <article class="history-card bijiris-media-preview-card ${compact ? "compact" : ""}">
      ${preview ? `<img class="bijiris-media-preview-thumb" src="${escapeHtml(preview)}" alt="${escapeHtml(title)}" />` : ""}
      <div class="bijiris-media-preview-copy">
        <span class="badge draft">写真</span>
      </div>
    </article>
  `;
}

function renderBijirisPostMediaStrip(post) {
  const items = [];
  if (post.photos.length) {
    items.push(renderBijirisListPhotoPreview(post.photos[0], 0, true));
  }
  if (post.documents.length) {
    items.push(renderBijirisListDocumentPreview(post.documents[0], 0, true));
  }
  if (items.length < 2 && post.photos.length > 1) {
    items.push(renderBijirisListPhotoPreview(post.photos[1], 1, true));
  }
  if (items.length < 2 && post.documents.length > 1) {
    items.push(renderBijirisListDocumentPreview(post.documents[1], 1, true));
  }
  if (!items.length) return "";
  return `<div class="bijiris-media-preview-strip">${items.join("")}</div>`;
}

function renderBijirisFavoriteToggle(postId, favoriteSaved) {
  return `
    <label class="bijiris-star-toggle ${favoriteSaved ? "active" : ""}" data-bijiris-action-stop>
      <input
        class="bijiris-star-input"
        type="checkbox"
        data-toggle-bijiris-favorite="${escapeHtml(postId)}"
        ${favoriteSaved ? "checked" : ""}
      />
      <span class="bijiris-star-icon" aria-hidden="true">⭐️</span>
      <span class="bijiris-star-label">お気に入り</span>
    </label>
  `;
}

function renderBijirisPostCard(post) {
  const preview = post.summary || post.body.slice(0, 90);
  const favoriteSaved = isBijirisFavorite(post.id);
  const readLaterSaved = isBijirisReadLater(post.id);
  const unread = !isBijirisRead(post.id);
  const mediaPreviewStrip = renderBijirisPostMediaStrip(post);
  return `
    <article class="history-card bijiris-post-card ${post.pinned ? "is-pinned" : ""}">
      <div class="section-head bijiris-post-head">
        <div>
          <div class="bijiris-post-title-row">
            <button class="bijiris-post-title-button" type="button" data-open-bijiris-post="${escapeHtml(post.id)}">
              <strong>${escapeHtml(post.title)}</strong>
            </button>
          </div>
        </div>
        <div class="action-row bijiris-post-status-row">
          ${renderBijirisBadges(post)}
          ${unread ? '<span class="bijiris-unread-label" aria-label="未読">未読</span>' : ""}
        </div>
      </div>
      <div class="action-row bijiris-post-actions">
          ${renderBijirisFavoriteToggle(post.id, favoriteSaved)}
          <button
            class="ghost-button bijiris-action-button ${readLaterSaved ? "active" : ""}"
            type="button"
            data-toggle-bijiris-read-later="${escapeHtml(post.id)}"
          >
            ${readLaterSaved ? "あとで読む済み" : "あとで読む"}
          </button>
        </div>
      ${mediaPreviewStrip}
      ${
        mediaPreviewStrip
          ? `<div class="meta bijiris-post-preview">タイトルをタップすると、本文・写真・PDFの詳細を表示できます。</div>`
          : preview
            ? `<div class="meta bijiris-post-preview">${escapeHtml(preview)}</div>`
            : `<div class="meta bijiris-post-preview">タイトルをタップすると詳細を表示できます。</div>`
      }
    </article>
  `;
}

function renderBijirisPostDetail(post) {
  const favoriteSaved = isBijirisFavorite(post.id);
  const readLaterSaved = isBijirisReadLater(post.id);
  const relatedPosts = getRelatedBijirisPosts(post, 3);
  return `
    <div class="section-head">
      <div>
        <strong>${escapeHtml(post.title)}</strong>
      </div>
      <div class="action-row bijiris-detail-actions">
        ${renderBijirisBadges(post)}
        ${renderBijirisFavoriteToggle(post.id, favoriteSaved)}
        <button
          class="ghost-button bijiris-action-button ${readLaterSaved ? "active" : ""}"
          type="button"
          data-toggle-bijiris-read-later="${escapeHtml(post.id)}"
        >
          ${readLaterSaved ? "あとで読む済み" : "あとで読む"}
        </button>
        <button class="ghost-button" type="button" data-back-bijiris-list>戻る</button>
      </div>
    </div>
    ${post.summary ? `<article class="history-card bijiris-summary-card"><strong>概要</strong><div class="bijiris-richtext">${renderMultilineText(post.summary)}</div></article>` : ""}
    <article class="history-card">
      <strong>内容</strong>
      <div class="bijiris-richtext">
        ${post.body ? renderMultilineText(post.body) : `<div class="meta">本文はありません。</div>`}
      </div>
    </article>
    <article class="history-card">
      <strong>写真</strong>
      ${
        post.photos.length
          ? `
            <div class="bijiris-photo-grid">
              ${post.photos
                .map((file, index) => {
                  const preview = getBijirisPhotoPreviewSrc(file);
                  const openHref = getPhotoOpenHref(file);
                  const downloadHref = getPhotoDownloadHref(file);
                  const downloadName = normalizeText(file?.name || `bijiris-photo-${index + 1}.jpg`);
                  return `
                    <article class="bijiris-photo-card">
                      <a class="bijiris-photo-link" href="${escapeHtml(openHref)}" target="_blank" rel="noreferrer">
                        ${preview ? `<img class="bijiris-photo-image" src="${escapeHtml(preview)}" alt="${escapeHtml(file.name || `写真${index + 1}`)}" />` : ""}
                      </a>
                      <div class="action-row bijiris-photo-actions">
                        <a class="ghost-button bijiris-document-action" href="${escapeHtml(openHref)}" target="_blank" rel="noreferrer">写真を開く</a>
                        <a class="ghost-button bijiris-document-action" href="${escapeHtml(downloadHref)}" download="${escapeHtml(downloadName)}" rel="noreferrer">保存</a>
                      </div>
                    </article>
                  `;
                })
                .join("")}
            </div>
          `
          : `<div class="empty">写真はありません。</div>`
      }
    </article>
    <article class="history-card">
      <strong>PDF資料</strong>
      ${
        post.documents.length
          ? `
            <div class="bijiris-document-list">
              ${post.documents.map((file, index) => renderBijirisDocumentPreview(file, index)).join("")}
            </div>
          `
          : `<div class="empty">PDF資料はありません。</div>`
      }
    </article>
    ${
      relatedPosts.length
        ? `
          <article class="history-card">
            <strong>関連する豆知識</strong>
            <div class="meta">近いテーマの記事を表示しています。</div>
            <div class="bijiris-panel">
              ${relatedPosts.map(renderBijirisPostCard).join("")}
            </div>
          </article>
        `
        : ""
    }
  `;
}

function attachBijirisPostActions() {
  bijirisPanel.querySelectorAll("[data-bijiris-action-stop]").forEach((node) => {
    node.addEventListener("click", (event) => {
      event.stopPropagation();
    });
  });
  bijirisPanel.querySelectorAll("[data-toggle-bijiris-favorite]").forEach((button) => {
    button.addEventListener("change", (event) => {
      event.preventDefault();
      event.stopPropagation();
      toggleBijirisFavorite(button.dataset.toggleBijirisFavorite || "");
    });
    button.addEventListener("click", (event) => {
      event.stopPropagation();
    });
  });
  bijirisPanel.querySelectorAll("[data-toggle-bijiris-read-later]").forEach((button) => {
    button.addEventListener("click", (event) => {
      event.preventDefault();
      event.stopPropagation();
      toggleBijirisReadLater(button.dataset.toggleBijirisReadLater || "");
    });
  });
  bijirisPanel.querySelectorAll("[data-open-bijiris-post]").forEach((button) => {
    button.addEventListener("click", () => {
      appState.selectedBijirisPostId = button.dataset.openBijirisPost || "";
      recordBijirisView(appState.selectedBijirisPostId);
      renderSurveys();
      renderBijirisPosts();
      window.scrollTo({ top: 0, behavior: "auto" });
    });
    button.addEventListener("keydown", (event) => {
      if (event.key !== "Enter" && event.key !== " ") return;
      event.preventDefault();
      button.click();
    });
  });
  bijirisPanel.querySelectorAll("[data-bijiris-category-level]").forEach((select) => {
    select.addEventListener("change", (event) => {
      const level = Number(event.currentTarget?.dataset?.bijirisCategoryLevel);
      if (!Number.isInteger(level) || level < 0) return;
      const prefix = normalizeBijirisCategoryPath(appState.selectedBijirisCategoryPath).slice(0, level);
      const value = normalizeText(event.currentTarget?.value);
      appState.selectedBijirisCategoryPath = value ? prefix.concat(value) : prefix;
      renderBijirisPosts();
    });
  });
  bijirisPanel.querySelectorAll("[data-bijiris-list-mode]").forEach((button) => {
    button.addEventListener("click", () => {
      const mode = button.dataset.bijirisListMode || "all";
      setBijirisListMode(mode);
      renderBijirisPosts();
    });
  });
  bijirisPanel.querySelector("#bijirisSearchInput")?.addEventListener("input", (event) => {
    const nextQuery = normalizeText(event.currentTarget.value);
    appState.bijirisSearchQuery = nextQuery;
    renderBijirisPosts();
    const input = bijirisPanel.querySelector("#bijirisSearchInput");
    input?.focus();
    if (typeof input?.setSelectionRange === "function") {
      input.setSelectionRange(nextQuery.length, nextQuery.length);
    }
  });
  bijirisPanel.querySelector("[data-bijiris-unread-filter]")?.addEventListener("click", () => {
    setBijirisListMode(getBijirisListMode() === "unread" ? "all" : "unread");
    renderBijirisPosts();
  });
  bijirisPanel.querySelector("[data-bijiris-favorite-filter]")?.addEventListener("click", () => {
    setBijirisListMode(getBijirisListMode() === "favorites" ? "all" : "favorites");
    renderBijirisPosts();
  });
  bijirisPanel.querySelector("[data-bijiris-read-later-filter]")?.addEventListener("click", () => {
    setBijirisListMode(getBijirisListMode() === "read-later" ? "all" : "read-later");
    renderBijirisPosts();
  });
}

function renderBijirisPosts() {
  if (!bijirisPanel) return;
  updateBijirisNotificationUi();
  if (!hasCustomerSession()) {
    bijirisPanel.innerHTML = 登録のご案内();
    return;
  }
  if (appState.bijirisLoading && !appState.bijirisPosts.length) {
    bijirisPanel.innerHTML = `<div class="empty">読み込み中です。</div>`;
    return;
  }
  if (appState.bijirisLoadError && !appState.bijirisPosts.length) {
    bijirisPanel.innerHTML = `<div class="empty">${escapeHtml(appState.bijirisLoadError)}</div>`;
    return;
  }
  const selectedPost = getSelectedBijirisPost();
  if (appState.selectedBijirisPostId && !selectedPost) {
    appState.selectedBijirisPostId = "";
  }
  if (selectedPost) {
    recordBijirisView(selectedPost.id);
    bijirisPanel.innerHTML = `
      ${appState.bijirisLoadError ? `<div class="meta">更新に失敗したため前回取得内容を表示しています。</div>` : ""}
      ${renderBijirisPostDetail(selectedPost)}
    `;
    bijirisPanel.querySelector("[data-back-bijiris-list]")?.addEventListener("click", () => {
      appState.selectedBijirisPostId = "";
      renderBijirisPosts();
    });
    attachBijirisPostActions();
    return;
  }
  const visiblePosts = getFilteredBijirisPosts();
  const childNodes = getBijirisCategoryChildren();
  const emptyMessage = getBijirisEmptyMessage();
  bijirisPanel.innerHTML = `
    ${appState.bijirisLoadError ? `<div class="meta">更新に失敗したため前回取得内容を表示しています。</div>` : ""}
    ${renderBijirisListSwitcher()}
    ${renderBijirisDiscoverPanel()}
    ${visiblePosts.length ? `<div class="bijiris-panel">${visiblePosts.map(renderBijirisPostCard).join("")}</div>` : childNodes.length ? "" : `<div class="empty">${emptyMessage}</div>`}
  `;
  attachBijirisPostActions();
}

async function loadBijirisPosts() {
  appState.bijirisLoading = true;
  appState.bijirisLoadError = "";
  renderBijirisPosts();
  try {
    const result = await api.request("/api/public/bijiris-posts");
    appState.bijirisPosts = Array.isArray(result.posts)
      ? sortBijirisPosts(result.posts.map(normalizeBijirisPost).filter((post) => post.id))
      : [];
    migrateBijirisReaderStateTokens();
    saveSnapshot({ posts: appState.bijirisPosts });
    appState.bijirisLoading = false;
    appState.bijirisLoadError = "";
    renderSurveys();
    renderBijirisPosts();
    applyLaunchRouteIfPossible();
  } catch (error) {
    appState.bijirisLoading = false;
    appState.bijirisLoadError = error.message || "豆知識を読み込めませんでした。";
    reportClientError("customer.loadBijirisPosts", error);
    renderSurveys();
    renderBijirisPosts();
  }
}

// まだ会員登録をされていない方への案内。
//
// アンケートの送信には会員登録が要らないため、「記録はあるが会員ではない方」が実在する。
// その方には履歴も計測記録もお見せできないので、「入れません」で終わらせず、
// 登録すると何が見られるようになるかを伝えて、入口へご案内する。
function 登録のご案内() {
  return `<div class="empty">` +
    `<strong>これまでの記録をご覧いただけます</strong><br />` +
    `<span style="font-size:13px;line-height:1.7;display:inline-block;margin:8px 0;">` +
    `まゆみ助産院アプリにご登録いただくと、これまでの計測記録とアンケートの回答を` +
    `いつでも見返していただけます。ご登録はお名前と生年月日、パスコードだけで1分ほどです。` +
    `</span><br />` +
    `<a href="../../start/" style="color:var(--sage-dark);font-weight:700;">登録・ログインへ進む</a>` +
    `</div>`;
}

// 入口の画面（まゆみ助産院アプリ）でログイン済みかを見て、
// 済んでいればビジリスの合鍵を自動で受け取る。
// お客様にパスコードを二度聞かないための橋渡し。
const MAYUMI_MEMBER_TOKEN_KEY = "mayumi_member_auth_token";
const MAYUMI_LAUNCHER_SESSION_KEY = "mayumi_launcher_session";
// この端末のビジリスの合鍵が「どの会員のものか」を覚えておく。
const BIJIRIS_SESSION_OWNER_KEY = "mayumi_bijiris_session_owner";
let mayumiLoginTried = false;

// 入口の合鍵から会員IDだけを取り出す。
// 正しいかどうかを確かめるのはサーバーの仕事なので、ここでは中身を読むだけ。
// 「前と同じ方か」を知るためだけに使う。
function 入口の会員ID_(札) {
  const s = normalizeText(札);
  if (!s) return "";
  try {
    const base64 = s.replace(/-/g, "+").replace(/_/g, "/");
    const padded = base64 + "=".repeat((4 - (base64.length % 4)) % 4);
    const payload = JSON.parse(atob(padded));
    return normalizeText(payload && payload.u);
  } catch {
    return "";
  }
}

let mayumiLoginReason = "";

// 入口でお入りになった方が、この端末で前に使われていた方と違うとき。
// 前の方の記録を残したままにすると、その方の回数券スタンプや書きかけの回答が
// 新しい方のものとして出てしまう。端末に持っている分は消す。
// （サーバー側の記録には触らない。消えるのはこの端末の控えだけ）
function 前の方の記録を端末から消す_() {
  appState.history = [];
  appState.measurements = [];
  appState.serverTicketCard = null;
  appState.serverTicketStampAdjustment = 0;
  appState.monitorActive = false;
  appState.measurementPhotoDays = null;
  appState.monitorDiscount = null;
  appState.monitorRecruit = null;
  appState.campaignButtons = [];
  appState.drafts = {};
  appState.ticketCardOverride = null;
  removeLocal(LAST_SNAPSHOT_KEY);
  removeLocal(DRAFTS_KEY);
  removeLocal(TICKET_CARD_OVERRIDE_KEY);
}

// 入口の記録からお名前をいただく。入口でお入りの方が本人。
function 入口のお名前を取り込む_() {
  let session = null;
  try {
    session = JSON.parse(localStorage.getItem(MAYUMI_LAUNCHER_SESSION_KEY) || "null");
  } catch {
    return;
  }
  if (!session || !session.name) return;

  const 本人 = normalizeText(session.name);
  const 前の方 = normalizeText(appState.customer?.name);
  if (前の方 && 前の方 !== 本人) 前の方の記録を端末から消す_();
  if (前の方 === 本人 && normalizeKana(appState.customer?.nameKana)) return;

  appState.customer = {
    ...appState.customer,
    name: session.name,
    nameKana: session.kana || appState.customer?.nameKana || "",
  };
  saveLocal(CUSTOMER_KEY, appState.customer);
}

// 入口から出ていたら（ログアウト・期限切れ）、前の方のお名前・合鍵・控えを端末から消す。
function 入口から出ていたら片付ける_() {
  if (入口にお入りか_()) return;
  if (!normalizeText(appState.customer?.name) && !api.getCustomerToken()) return;
  前の方の記録を端末から消す_();
  appState.customer = normalizeCustomerProfile({ name: "", nameKana: "", historyMatchMode: "device" });
  removeLocal(CUSTOMER_KEY);
  removeLocal(BIJIRIS_SESSION_OWNER_KEY);
  api.clearCustomerToken();
  window.BijirisPhotoLoader?.忘れる();
  mayumiLoginTried = false;
}

// 合鍵の持ち主と、入口でお入りの方が違えば捨てる。
// 持ち主が分からない合鍵も捨てる（持ち主を覚え始めたのが途中からのため）。
// 取り直しは端末につき1回だけで、そのあとは持ち主が分かるので毎回は起きない。
function 捨てるべき合鍵なら捨てる_() {
  const いまの会員 = いま入口にお入りの会員ID_();
  if (!いまの会員) return;
  const 持ち主 = normalizeText(loadLocal(BIJIRIS_SESSION_OWNER_KEY, ""));
  if (持ち主 === いまの会員) return;
  api.clearCustomerToken();
  // **覚えている写真も捨てる。**同じ端末を別の方が使うことがある。
  window.BijirisPhotoLoader?.忘れる();
  mayumiLoginTried = false;
}

async function tryLoginWithMayumi() {
  if (mayumiLoginTried) return false;
  mayumiLoginTried = true;
  let mayumiToken = "";
  try {
    mayumiToken = localStorage.getItem(MAYUMI_MEMBER_TOKEN_KEY) || "";
  } catch {
    mayumiLoginReason = "この端末では保存領域が使えません（プライベートモードなど）。";
    return false;
  }
  if (!mayumiToken) {
    mayumiLoginReason = "入口";
    return false;
  }
  try {
    const result = await api.customerLoginWithMayumi(mayumiToken);
    if (result && result.token) {
      // 入口でログインされた方が本人。端末に残っているお名前より優先する。
      //
      // 以前は「まだお名前が無いときだけ」入れていたので、この端末で前に使われた
      // お名前（テスト用の会員など）がそのまま残り、別の方の回数券スタンプや
      // 履歴が出てしまっていた。入口の判断を必ず上書きする。
      if (result.name) {
        const 前の方 = normalizeText(appState.customer.name);
        const 本人 = normalizeText(result.name);
        if (前の方 && 前の方 !== 本人) {
          前の方の記録を端末から消す_();
        }
        appState.customer = {
          ...appState.customer,
          name: result.name,
          nameKana: result.kana || (前の方 === 本人 ? appState.customer.nameKana : ""),
        };
        saveLocal(CUSTOMER_KEY, appState.customer);
        syncCustomerForms();
      }
      saveLocal(BIJIRIS_SESSION_OWNER_KEY, 入口の会員ID_(mayumiToken));
      return true;
    }
  } catch (error) {
    mayumiLoginReason = String((error && error.message) || error);
    reportClientError("customer.loginWithMayumi", error);
  }
  return false;
}

async function loadHistory() {
  if (!hasCustomerSession()) {
    appState.history = [];
    appState.measurements = [];
    appState.historyLoading = false;
    appState.historyLoadError = "";
    renderHomeTicketStatus();
    historyList.innerHTML = 登録のご案内();
    renderMeasurements();
    return;
  }

  捨てるべき合鍵なら捨てる_();

  // 履歴・計測値・写真はパスコードで保護されている。
  // 入口の画面でログイン済みなら、そちらの合鍵から自動で受け取る（二度聞かない）。
  if (!api.getCustomerToken()) {
    await tryLoginWithMayumi();
  }

  // それでも合鍵が無い場合だけ、パスコードの設定をご案内する。
  if (!api.getCustomerToken()) {
    appState.history = [];
    appState.measurements = [];
    appState.historyLoading = false;
    appState.historyLoadError = "";
    renderHomeTicketStatus();
    historyList.innerHTML = mayumiLoginReason === "入口"
      ? 登録のご案内()
      : `<div class="empty">履歴を読み込めませんでした。<br />` +
        `<span style="font-size:12px;">${escapeHtml(mayumiLoginReason || "入口の画面からお入りください。")}</span></div>`;
    renderMeasurements();
    return;
  }

  appState.historyLoading = true;
  appState.historyLoadError = "";
  renderHomeTicketStatus();
  // 前回の履歴が出ているなら、消してまで「読み込み中」にしない。
  if (!appState.history.length) {
    historyList.innerHTML = `<div class="empty">読み込み中です。</div>`;
  }
  try {
    const params = buildHistorySearchParams(appState.customer);
    const result = await api.request(
      `/api/public/responses?${params.toString()}`,
    );
    appState.history = Array.isArray(result.responses) ? result.responses : [];
    appState.measurements = Array.isArray(result.measurements)
      ? result.measurements.map(normalizeMeasurementRecord)
      : [];
    syncCustomerProfileFromServer(result.customerProfile);
    var 受け取った = normalizeServerCustomerProfile(result.customerProfile);
    appState.serverTicketCard = 受け取った.activeTicketCard || null;
    appState.serverTicketStampAdjustment = 受け取った.ticketStampAdjustment;
    // 受け取るのは履歴の読み込みからだけ（ほかの道の顧客の形は GAS が作り直していて、この項目が無い）
    appState.monitorActive = result.customerProfile?.monitorActive === true;
    appState.measurementPhotoDays = Array.isArray(result.customerProfile?.measurementPhotos)
      ? result.customerProfile.measurementPhotos
      : null;
    appState.monitorDiscount = result.customerProfile?.monitorDiscount || null;
    appState.monitorRecruit = result.customerProfile?.monitorRecruit || null;
    appState.campaignButtons = Array.isArray(result.customerProfile?.campaignButtons) ? result.customerProfile.campaignButtons : [];
    saveSnapshot({
      history: appState.history,
      measurements: appState.measurements,
      serverTicketCard: appState.serverTicketCard,
      serverTicketStampAdjustment: appState.serverTicketStampAdjustment,
      monitorActive: appState.monitorActive,
      measurementPhotoDays: appState.measurementPhotoDays,
      monitorDiscount: appState.monitorDiscount,
      monitorRecruit: appState.monitorRecruit,
      campaignButtons: appState.campaignButtons,
    });
    appState.historyLoading = false;
    appState.historyLoadError = "";
    renderHomeTicketStatus();
    renderSurveys();
    renderHistory();
    renderMeasurements();
    if (document.querySelector("#page-bijiris")?.classList.contains("active")) {
      renderBijirisPosts();
    }
    if (
      appState.selectedSurveyId === SESSION_SURVEY_ID &&
      getSessionTypeSelection(SESSION_SURVEY_ID) === "回数券" &&
      getSessionTicketPlanSelection(SESSION_SURVEY_ID) &&
      !getSessionTicketRoundSelection(SESSION_SURVEY_ID)
    ) {
      renderAnswerPanel();
    }
  } catch (error) {
    // トークンの期限切れ・無効化。捨てて、設定し直してもらう。
    if (String(error?.message || "").indexOf("お客様のログインが必要です") >= 0) {
      api.clearCustomerToken();
  // **覚えている写真も捨てる。**同じ端末を別の方が使うことがある。
  window.BijirisPhotoLoader?.忘れる();
    }
    appState.history = [];
    appState.measurements = [];
    appState.historyLoading = false;
    appState.historyLoadError = error.message || "履歴を読み込めませんでした。";
    renderHomeTicketStatus();
    reportClientError("customer.loadHistory", error, { name: appState.customer.name });
    historyList.innerHTML = `<div class="empty">${escapeHtml(error.message || "履歴を読み込めませんでした。")}</div>`;
    renderMeasurements();
    if (
      appState.selectedSurveyId === SESSION_SURVEY_ID &&
      getSessionTypeSelection(SESSION_SURVEY_ID) === "回数券" &&
      getSessionTicketPlanSelection(SESSION_SURVEY_ID) &&
      !getSessionTicketRoundSelection(SESSION_SURVEY_ID)
    ) {
      renderAnswerPanel();
    }
  }
}

function syncCustomerForms() {
  if (customerForm) {
    customerForm.elements.name.value = appState.customer.name || "";
    customerForm.elements.nameKana.value = appState.customer.nameKana || "";
  }
}

function readCustomerProfileFromForm(form) {
  const formData = new FormData(form);
  return normalizeCustomerProfile({
    name: formData.get("name"),
    memberNumber: appState.customer.memberNumber,
    nameKana: formData.get("nameKana"),
    historyMatchMode: appState.customer.historyMatchMode,
    measurementTargets: appState.customer.measurementTargets,
  });
}

function validateCustomerProfile(profile) {
  if (!profile.name) {
    throw new Error("お名前を入力してください。");
  }
  if (!profile.nameKana) {
    throw new Error("フリガナを入力してください。");
  }
  if (!isKatakanaName(profile.nameKana)) {
    throw new Error("ふりがなはひらがなで入力してください。");
  }
}

async function applyCustomerSession(profile, options = {}) {
  const { recovery = false } = options;
  validateCustomerProfile(profile);
  const nextCustomer = {
    ...profile,
    historyMatchMode: recovery ? "name" : "device",
  };

  if (recovery) {
    const result = await api.request(`/api/public/responses?${buildHistorySearchParams(nextCustomer, {
      recovery: true,
    }).toString()}`);
    const responses = Array.isArray(result.responses) ? result.responses : [];
    if (!responses.length) {
      throw new Error("一致する回答履歴が見つかりませんでした。");
    }
    Object.assign(nextCustomer, mergeCustomerProfile(nextCustomer, result.customerProfile));
    appState.history = responses;
    appState.historyLoading = false;
    appState.historyLoadError = "";
  }

  appState.customer = nextCustomer;
  appState.pushServerSignature = "";
  saveLocal(CUSTOMER_KEY, appState.customer);
  syncCustomerForms();
  await loadHistory();
  await initializePushNotifications();
  if (applyLaunchRouteIfPossible()) {
    renderHomeTicketStatus();
    renderHistory();
    showToast(recovery ? "名前一致でアカウントを復旧しました。" : "会員登録しました。");
    return;
  }
  setPage("home");
  renderHomeTicketStatus();
  renderHistory();
  showToast(recovery ? "名前一致でアカウントを復旧しました。" : "会員登録しました。");
}

function selectSurvey(surveyId) {
  if (!hasCustomerSession()) {
    setPage("login");
    showToast("入口の画面からお入りください。");
    return;
  }
  if (!canSubmitNewResponseForSurvey(surveyId)) {
    showToast(buildSurveyResubmissionCooldownMessage(surveyId));
    return;
  }
  appState.selectedSurveyId = surveyId;
  appState.panelMode = "form";
  appState.confirmPayload = null;
  appState.editingResponseId = "";
  appState.lastSubmittedResponse = null;
  appState.lastSubmissionWasEdit = false;
  setPage("survey");
  window.scrollTo({ top: 0, behavior: "auto" });
  renderSurveys();
  renderAnswerPanel();
}

function renderSurveys() {
  updatePushUi();
  updateBijirisNotificationUi();
  if (!appState.surveys.length) {
    surveyList.innerHTML = `${renderPendingNotice()}${renderBijirisHomeNotice()}<div class="empty">現在回答できるアンケートはありません。</div>`;
    document.querySelector("[data-open-bijiris-home]")?.addEventListener("click", () => {
      setPage("bijiris");
    });
    attachCommonButtons();
    return;
  }

  surveyList.innerHTML = `
    ${renderPendingNotice()}
    ${renderBijirisHomeNotice()}
    ${getListedSurveys()
      .map((survey) => {
        const availability = getSurveyAvailability(survey);
        const resubmissionBlocked = availability.open && getSurveyResubmissionCooldownRemainingMs(survey.id) > 0;
        const resubmissionMessage = resubmissionBlocked ? buildSurveyResubmissionCooldownMessage(survey.id) : "";
        const draft = getSurveyDraft(survey.id);
        const hasDraft = hasDraftContent(draft);
        const draftSavedAt = getDraftSavedAt(survey.id);
        return `
          <button
            class="survey-card ${survey.id === appState.selectedSurveyId ? "active" : ""} ${availability.open && !resubmissionBlocked ? "" : "disabled"} ${availability.nearDeadline ? "deadline-soon" : ""} ${hasDraft ? "has-draft" : ""}"
            type="button"
            data-survey-id="${survey.id}"
            ${availability.open && !resubmissionBlocked ? "" : "disabled"}
          >
            <strong>${escapeHtml(survey.title)}</strong>
            ${
              // モニターアンケートは一覧では説明文を出さない（院長 2026-12-08）。
              // 「いちばん上でタイミングを選んで」の案内は、開いた画面の方に残す
              survey.id === MONITOR_SURVEY_ID ? "" : `<span>${escapeHtml(survey.description)}</span>`
            }
            <div class="survey-card-meta">
              <span class="badge ${availability.open && !resubmissionBlocked ? "open" : "closed"}">${escapeHtml(resubmissionBlocked ? "再送信待ち" : availability.label)}</span>
              ${hasDraft ? `<span class="badge draft">下書きあり</span>` : ""}
              <span class="meta">${escapeHtml(resubmissionBlocked ? resubmissionMessage : availability.detail)}</span>
            </div>
            ${
              hasDraft && draftSavedAt
                ? `<div class="meta">最終保存: ${escapeHtml(formatDate(draftSavedAt))}</div>`
                : ""
            }
          </button>
        `;
      })
      .join("")}
  `;

  document.querySelectorAll("[data-survey-id]").forEach((button) => {
    button.addEventListener("click", () => {
      selectSurvey(button.dataset.surveyId);
    });
  });
  document.querySelector("[data-open-bijiris-home]")?.addEventListener("click", () => {
    setPage("bijiris");
  });

  attachCommonButtons();
}

function renderProgressBar(progress) {
  return `
    <div class="progress-card">
      <div class="progress-head">
        <strong>入力状況</strong>
        <span>${progress.answeredRequired}/${progress.requiredTotal} 必須回答</span>
      </div>
      <div class="progress-bar">
        <div class="progress-fill" style="width: ${progress.percent}%"></div>
      </div>
    </div>
  `;
}

function renderDraftStatusCard(surveyId) {
  const draft = getSurveyDraft(surveyId);
  const hasDraft = hasDraftContent(draft);
  const savedAt = getDraftSavedAt(surveyId);
  return `
    <article class="draft-status-card">
      <div class="draft-status-head">
        <strong>下書き保存</strong>
        <span class="badge draft">自動保存</span>
      </div>
      <div class="meta" data-draft-status-text>
        ${
          hasDraft && savedAt
            ? `この端末に保存中です。最終保存: ${escapeHtml(formatDate(savedAt))}`
            : "入力内容はこの端末に自動保存されます。"
        }
      </div>
      <div class="action-row">
        <button id="clearDraftButton" class="ghost-button" type="button" ${hasDraft ? "" : "hidden"}>
          下書きを破棄
        </button>
      </div>
    </article>
  `;
}

function refreshProgressDisplay(survey) {
  const progress = getProgress(survey, getSurveyDraft(survey.id));
  document.querySelector(".progress-fill")?.setAttribute("style", `width: ${progress.percent}%`);
  const progressHead = document.querySelector(".progress-head span");
  if (progressHead) {
    progressHead.textContent = `${progress.answeredRequired}/${progress.requiredTotal} 必須回答`;
  }
  refreshDraftStatusDisplay(survey.id);
}

function refreshDraftStatusDisplay(surveyId) {
  const textNode = document.querySelector("[data-draft-status-text]");
  const clearButton = document.querySelector("#clearDraftButton");
  if (!textNode) return;
  const draft = getSurveyDraft(surveyId);
  const hasDraft = hasDraftContent(draft);
  const savedAt = getDraftSavedAt(surveyId);
  textNode.textContent = hasDraft && savedAt
    ? `この端末に保存中です。最終保存: ${formatDate(savedAt)}`
    : "入力内容はこの端末に自動保存されます。";
  if (clearButton) {
    clearButton.hidden = !hasDraft;
  }
}

function renderTicketCardNeededStep(survey, surveyId, reason = "") {
  const expired = reason === "expired";
  answerPanel.innerHTML = `
    ${renderPendingNotice()}
    <div class="section-head survey-toolbar">
      <div>
        <h2>${escapeHtml(survey.title)}</h2>
        <p>${expired ? "回数券の有効期限が切れています。" : "回数券のスタンプカードがありません。"}</p>
      </div>
      <button id="backToSessionTypeFromCardNeeded" class="ghost-button" type="button">施術内容を変更</button>
    </div>
    <div class="question-list">
      <div class="question-block">
        <strong>${expired ? "新しい回数券をお選びください" : "先に回数券カードを追加してください"}</strong>
        <p class="meta">${
          expired
            ? "いまの回数券は有効期限が切れたため、ご利用いただけません。ホーム画面で 6回券／10回券 を選んで新しい回数券を追加してください（お支払いは受付でお願いします）。追加したあとにこの施術後アンケートを回答すると、スタンプが1つ押されます。"
            : "ホーム画面の「新規カードを追加」から 6回券／10回券 を選んでカードを作成してください。作成後にこの施術後アンケートを回答すると、スタンプが1つ押されます。"
        }</p>
        <button id="goHomeForTicketCard" class="primary-button" type="button">ホームでカードを追加する</button>
      </div>
    </div>
  `;
  document.querySelector("#backToSessionTypeFromCardNeeded").addEventListener("click", () => {
    clearSessionSelections(surveyId);
    renderAnswerPanel();
  });
  document.querySelector("#goHomeForTicketCard").addEventListener("click", () => setPage("home"));
  attachCommonButtons();
}

function renderTicketFinalMeasurementStep(survey, surveyId) {
  answerPanel.innerHTML = `
    ${renderPendingNotice()}
    <div class="section-head survey-toolbar">
      <div>
        <h2>${escapeHtml(survey.title)}</h2>
        <p>回数券の最後の1回です。</p>
      </div>
      <button id="backToSessionTypeFromFinal" class="ghost-button" type="button">施術内容を変更</button>
    </div>
    <div class="question-list">
      <div class="question-block">
        <strong>最後のスタンプは計測時アンケートで押されます</strong>
        <p class="meta">回数券の最終回（6回券は6回目／10回券は10回目）は、<strong>計測時アンケートの「回数券終了時」</strong>にご回答いただくと最後のスタンプが押されて満了になります。ホームに戻って計測時アンケートを選んでください。</p>
      </div>
    </div>
  `;
  document.querySelector("#backToSessionTypeFromFinal").addEventListener("click", () => {
    clearSessionSelections(surveyId);
    renderAnswerPanel();
  });
  attachCommonButtons();
}

function renderSessionTypeStep(survey, surveyId) {
  const sessionTypeQuestion = getSessionTypeQuestion(survey);
  const selectedType = getSessionTypeSelection(surveyId);
  answerPanel.innerHTML = `
    ${renderPendingNotice()}
    <div class="section-head survey-toolbar">
      <div>
        <h2>${escapeHtml(survey.title)}</h2>
        <p>施術内容を選択してください。</p>
      </div>
      <button id="backToHomeButton" class="ghost-button" type="button">一覧へ戻る</button>
    </div>
    <div class="question-list">
      <div class="question-block">
        <strong>${escapeHtml(sessionTypeQuestion.label)}</strong>
        <div class="selection-grid">
          ${sessionTypeQuestion.options
            .map(
              (option) => `
                <button
                  class="selection-button ${selectedType === option ? "active" : ""}"
                  type="button"
                  data-session-type-option="${escapeHtml(option)}"
                >
                  ${escapeHtml(option)}
                </button>
              `,
            )
            .join("")}
        </div>
      </div>
    </div>
  `;

  document.querySelector("#backToHomeButton").addEventListener("click", () => setPage("home"));
  document.querySelectorAll("[data-session-type-option]").forEach((button) => {
    button.addEventListener("click", () => {
      const nextType = normalizeText(button.dataset.sessionTypeOption);
      if (!nextType) return;
      updateDraftValue(surveyId, SESSION_TYPE_QUESTION_ID, nextType);
      if (nextType !== "回数券") {
        clearSessionTicketProgressSelections(surveyId);
        updateDraftValue(surveyId, SESSION_TICKET_PLAN_QUESTION_ID, "");
      }
      renderAnswerPanel();
    });
  });
  attachCommonButtons();
}

function renderSessionTicketPlanStep(survey, surveyId) {
  const ticketPlanQuestion = getSessionTicketPlanQuestion(survey);
  const selectedPlan = getSessionTicketPlanSelection(surveyId);
  answerPanel.innerHTML = `
    ${renderPendingNotice()}
    <div class="section-head survey-toolbar">
      <div>
        <h2>${escapeHtml(survey.title)}</h2>
        <p>回数券の種類を選択してください。</p>
      </div>
      <button id="backToSessionTypeButton" class="ghost-button" type="button">戻る</button>
    </div>
    <div class="question-list">
      <div class="question-block prefilled-answer">
        <strong>施術内容</strong>
        <div>${escapeHtml(getSessionTypeSelection(surveyId))}</div>
      </div>
      <div class="question-block">
        <strong>${escapeHtml(ticketPlanQuestion.label)}</strong>
        <div class="selection-grid">
          ${ticketPlanQuestion.options
            .map(
              (option) => `
                <button
                  class="selection-button ${selectedPlan === option ? "active" : ""}"
                  type="button"
                  data-session-ticket-plan-option="${escapeHtml(option)}"
                >
                  ${escapeHtml(option)}
                </button>
              `,
            )
            .join("")}
        </div>
      </div>
    </div>
  `;

  document.querySelector("#backToSessionTypeButton").addEventListener("click", () => {
    clearSessionSelections(surveyId);
    renderAnswerPanel();
  });
  document.querySelectorAll("[data-session-ticket-plan-option]").forEach((button) => {
    button.addEventListener("click", () => {
      const nextPlan = normalizeText(button.dataset.sessionTicketPlanOption);
      if (!nextPlan) return;
      updateDraftValue(surveyId, SESSION_TICKET_PLAN_QUESTION_ID, nextPlan);
      clearSessionTicketProgressSelections(surveyId);
      renderAnswerPanel();
    });
  });
  attachCommonButtons();
}

function renderSessionTicketSheetStep(survey, surveyId) {
  const ticketSheetQuestion = getSessionTicketSheetQuestion(survey);
  const selectedPlan = getSessionTicketPlanSelection(surveyId);
  const selectedValue = getSessionTicketSheetSelection(surveyId);
  answerPanel.innerHTML = `
    ${renderPendingNotice()}
    <div class="section-head survey-toolbar">
      <div>
        <h2>${escapeHtml(survey.title)}</h2>
        <p>${escapeHtml(selectedPlan)} の何枚目かを選択してください。</p>
      </div>
      <button id="backToSessionPlanButton" class="ghost-button" type="button">戻る</button>
    </div>
    <form id="sessionTicketSheetForm" class="question-list">
      <div class="question-block prefilled-answer">
        <strong>施術内容</strong>
        <div>${escapeHtml(getSessionTypeSelection(surveyId))}</div>
        <strong>回数券の種類</strong>
        <div>${escapeHtml(selectedPlan)}</div>
      </div>
      <fieldset class="question-block">
        <legend><span>${escapeHtml(ticketSheetQuestion.label)}</span></legend>
        <div class="choice-row">
          ${ticketSheetQuestion.options
            .map(
              (option) => `
                <label>
                  <input type="radio" name="sessionTicketSheet" value="${escapeHtml(option)}" ${selectedValue === option ? "checked" : ""} />
                  ${escapeHtml(option)}
                </label>
              `,
            )
            .join("")}
        </div>
      </fieldset>
      <button class="primary-button" type="submit">次へ</button>
    </form>
  `;

  document.querySelector("#backToSessionPlanButton").addEventListener("click", () => {
    updateDraftValue(surveyId, SESSION_TICKET_PLAN_QUESTION_ID, "");
    clearSessionTicketProgressSelections(surveyId);
    renderAnswerPanel();
  });
  document.querySelector("#sessionTicketSheetForm").addEventListener("submit", (event) => {
    event.preventDefault();
    const formData = new FormData(event.currentTarget);
    const ticketSheet = normalizeText(formData.get("sessionTicketSheet"));
    if (!ticketSheet) {
      showToast("回数券の何枚目かを選択してください。");
      return;
    }
    updateDraftValue(surveyId, SESSION_TICKET_SHEET_QUESTION_ID, ticketSheet);
    updateDraftValue(surveyId, SESSION_TICKET_ROUND_QUESTION_ID, "");
    renderAnswerPanel();
  });
  attachCommonButtons();
}

function renderSessionTicketRoundStep(survey, surveyId) {
  const ticketRoundQuestion = getSessionTicketRoundQuestion(survey);
  const selectedPlan = getSessionTicketPlanSelection(surveyId);
  const selectedSheet = getSessionTicketSheetSelection(surveyId);
  const selectedValue = getSessionTicketRoundSelection(surveyId);
  const roundOptions = getTicketRoundOptions(selectedPlan);
  const expectedRoundLabel = getExpectedSessionTicketRoundLabel(selectedPlan, selectedSheet, {
    excludeResponseId: appState.editingResponseId,
  });

  answerPanel.innerHTML = `
    ${renderPendingNotice()}
    <div class="section-head survey-toolbar">
      <div>
        <h2>${escapeHtml(survey.title)}</h2>
        <p>${escapeHtml(selectedPlan)} の何回目かを選択してください。</p>
      </div>
      <button id="backToSessionPlanButton" class="ghost-button" type="button">戻る</button>
    </div>
    <form id="sessionTicketRoundForm" class="question-list">
      <div class="question-block prefilled-answer">
        <strong>施術内容</strong>
        <div>${escapeHtml(getSessionTypeSelection(surveyId))}</div>
        <strong>回数券の種類</strong>
        <div>${escapeHtml(selectedPlan)}</div>
        <strong>ホーム画面の枚数記録</strong>
        <div>${escapeHtml(selectedSheet)}</div>
        ${
          expectedRoundLabel
            ? `
              <strong>スタンプカード上の想定回数</strong>
              <div>${escapeHtml(expectedRoundLabel)}</div>
            `
            : ""
        }
      </div>
      <fieldset class="question-block">
        <legend><span>${escapeHtml(ticketRoundQuestion.label)}</span></legend>
        <div class="choice-row">
          ${roundOptions
            .map(
              (option) => `
                <label>
                  <input type="radio" name="sessionTicketRound" value="${escapeHtml(option)}" ${selectedValue === option ? "checked" : ""} />
                  ${escapeHtml(option)}
                </label>
              `,
            )
            .join("")}
        </div>
      </fieldset>
      <button class="primary-button" type="submit">質問へ進む</button>
    </form>
  `;

  document.querySelector("#backToSessionPlanButton").addEventListener("click", () => {
    updateDraftValue(surveyId, SESSION_TICKET_PLAN_QUESTION_ID, "");
    updateDraftValue(surveyId, SESSION_TICKET_SHEET_QUESTION_ID, "");
    updateDraftValue(surveyId, SESSION_TICKET_ROUND_QUESTION_ID, "");
    renderAnswerPanel();
  });
  document.querySelectorAll('input[name="sessionTicketRound"]').forEach((input) => {
    input.addEventListener("change", () => {
      const message = getSessionTicketRoundMismatchMessage(
        selectedPlan,
        selectedSheet,
        normalizeText(input.value),
        { excludeResponseId: appState.editingResponseId },
      );
      if (message) {
        showToast(message);
      }
    });
  });
  document.querySelector("#sessionTicketRoundForm").addEventListener("submit", (event) => {
    event.preventDefault();
    const formData = new FormData(event.currentTarget);
    const ticketRound = normalizeText(formData.get("sessionTicketRound"));
    if (!ticketRound) {
      showToast("回数券の何回目ですか？を選択してください。");
      return;
    }
    const mismatchMessage = getSessionTicketRoundMismatchMessage(selectedPlan, selectedSheet, ticketRound, {
      excludeResponseId: appState.editingResponseId,
    });
    if (mismatchMessage) {
      showToast(mismatchMessage);
      return;
    }
    updateDraftValue(surveyId, SESSION_TICKET_ROUND_QUESTION_ID, ticketRound);
    renderAnswerPanel();
  });
  attachCommonButtons();
}

function renderTicketStepCount(survey, surveyId) {
  const ticketQuestion = getTicketEndCountQuestion(survey);
  const selectedValue = getTicketEndCountSelection(surveyId);
  answerPanel.innerHTML = `
    ${renderPendingNotice()}
    <div class="section-head survey-toolbar">
      <div>
        <h2>${escapeHtml(survey.title)}</h2>
        <p>最初に回数券の種類を選択してください。</p>
      </div>
      <button id="backToHomeButton" class="ghost-button" type="button">一覧へ戻る</button>
    </div>
    <form id="ticketCountForm" class="question-list">
      <fieldset class="question-block">
        <legend><span>${escapeHtml(ticketQuestion.label)}</span></legend>
        <div class="choice-row">
          ${ticketQuestion.options
            .map(
              (option) => `
                <label>
                  <input type="radio" name="ticketCount" value="${escapeHtml(option)}" ${selectedValue === option ? "checked" : ""} />
                  ${escapeHtml(option)}
                </label>
              `,
            )
            .join("")}
        </div>
      </fieldset>
      <button class="primary-button" type="submit">次へ</button>
    </form>
  `;

  document.querySelector("#backToHomeButton").addEventListener("click", () => setPage("home"));
  document.querySelector("#ticketCountForm").addEventListener("submit", (event) => {
    event.preventDefault();
    const formData = new FormData(event.currentTarget);
    const ticketCount = normalizeText(formData.get("ticketCount"));
    if (!ticketCount) {
      showToast("回数券の種類を選択してください。");
      return;
    }
    updateDraftValue(surveyId, TICKET_END_COUNT_QUESTION_ID, ticketCount);
    updateDraftValue(surveyId, TICKET_END_SHEET_QUESTION_ID, "");
    updateDraftValue(surveyId, TICKET_END_ROUND_QUESTION_ID, "");
    renderAnswerPanel();
  });
  attachCommonButtons();
}

function renderTicketStepSheet(survey, surveyId) {
  const ticketSheetQuestion = getTicketEndSheetQuestion(survey);
  const selectedTicketCount = getTicketEndCountSelection(surveyId);
  const selectedValue = getTicketEndSheetSelection(surveyId);
  answerPanel.innerHTML = `
    ${renderPendingNotice()}
    <div class="section-head survey-toolbar">
      <div>
        <h2>${escapeHtml(survey.title)}</h2>
        <p>${escapeHtml(selectedTicketCount)} の何枚目かを選択してください。</p>
      </div>
      <button id="backToTicketCountButton" class="ghost-button" type="button">戻る</button>
    </div>
    <form id="ticketSheetForm" class="question-list">
      <div class="question-block prefilled-answer">
        <strong>回数券の種類</strong>
        <div>${escapeHtml(selectedTicketCount)}</div>
      </div>
      <fieldset class="question-block">
        <legend><span>${escapeHtml(ticketSheetQuestion.label)}</span></legend>
        <div class="choice-row">
          ${ticketSheetQuestion.options
            .map(
              (option) => `
                <label>
                  <input type="radio" name="ticketSheet" value="${escapeHtml(option)}" ${selectedValue === option ? "checked" : ""} />
                  ${escapeHtml(option)}
                </label>
              `,
            )
            .join("")}
        </div>
      </fieldset>
      <button class="primary-button" type="submit">次へ</button>
    </form>
  `;

  document.querySelector("#backToTicketCountButton").addEventListener("click", () => {
    clearTicketEndSelections(surveyId);
    renderAnswerPanel();
  });
  document.querySelector("#ticketSheetForm").addEventListener("submit", (event) => {
    event.preventDefault();
    const formData = new FormData(event.currentTarget);
    const ticketSheet = normalizeText(formData.get("ticketSheet"));
    if (!ticketSheet) {
      showToast("回数券の何枚目かを選択してください。");
      return;
    }
    updateDraftValue(surveyId, TICKET_END_SHEET_QUESTION_ID, ticketSheet);
    updateDraftValue(surveyId, TICKET_END_ROUND_QUESTION_ID, "");
    renderAnswerPanel();
  });
  attachCommonButtons();
}

function renderTicketStepRound(survey, surveyId) {
  const ticketRoundQuestion = getTicketEndRoundQuestion(survey);
  const selectedTicketCount = getTicketEndCountSelection(surveyId);
  const selectedTicketSheet = getTicketEndSheetSelection(surveyId);
  const selectedValue = getTicketEndRoundSelection(surveyId);
  const roundOptions = getTicketRoundOptions(selectedTicketCount);

  answerPanel.innerHTML = `
    ${renderPendingNotice()}
    <div class="section-head survey-toolbar">
      <div>
        <h2>${escapeHtml(survey.title)}</h2>
        <p>${escapeHtml(selectedTicketCount)} の ${escapeHtml(selectedTicketSheet)} の何回目かを選択してください。</p>
      </div>
      <button id="backToTicketSheetButton" class="ghost-button" type="button">戻る</button>
    </div>
    <form id="ticketRoundForm" class="question-list">
      <div class="question-block prefilled-answer">
        <strong>回数券の種類</strong>
        <div>${escapeHtml(selectedTicketCount)}</div>
        <strong>回数券の何枚目</strong>
        <div>${escapeHtml(selectedTicketSheet)}</div>
      </div>
      <fieldset class="question-block">
        <legend><span>${escapeHtml(ticketRoundQuestion.label)}</span></legend>
        <div class="choice-row">
          ${roundOptions
            .map(
              (option) => `
                <label>
                  <input type="radio" name="ticketRound" value="${escapeHtml(option)}" ${selectedValue === option ? "checked" : ""} />
                  ${escapeHtml(option)}
                </label>
              `,
            )
            .join("")}
        </div>
      </fieldset>
      <button class="primary-button" type="submit">質問へ進む</button>
    </form>
  `;

  document.querySelector("#backToTicketSheetButton").addEventListener("click", () => {
    updateDraftValue(surveyId, TICKET_END_SHEET_QUESTION_ID, "");
    updateDraftValue(surveyId, TICKET_END_ROUND_QUESTION_ID, "");
    renderAnswerPanel();
  });
  document.querySelector("#ticketRoundForm").addEventListener("submit", (event) => {
    event.preventDefault();
    const formData = new FormData(event.currentTarget);
    const ticketRound = normalizeText(formData.get("ticketRound"));
    if (!ticketRound) {
      showToast("回数券の何回目ですか？を選択してください。");
      return;
    }
    updateDraftValue(surveyId, TICKET_END_ROUND_QUESTION_ID, ticketRound);
    renderAnswerPanel();
  });
  attachCommonButtons();
}

function renderQuestion(question, index, surveyId) {
  const draft = getSurveyDraft(surveyId);
  const name = `question-${question.id}`;
  // 前回選んだお悩みは、数える前に選んでおく（カテゴリの「○件選択中」と開き方に入るように）
  const previousFocus = prefillPreviousConcernFocus(question, surveyId, draft);
  const selectedCheckboxValues = Array.isArray(draft.values[question.id]) ? draft.values[question.id] : [];
  const label = renderQuestionLabel(question, index, surveyId);

  if (question.type === "textarea") {
    return `
      <label class="question-block" data-question-wrap="${question.id}">
        ${label}
        <textarea name="${name}" data-question-id="${question.id}">${escapeHtml(draft.values[question.id] || "")}</textarea>
      </label>
    `;
  }

  if (question.type === "rating") {
    return `
      <div class="question-block" data-question-wrap="${question.id}" role="group">
        <div class="question-legend">${label}</div>
        <div class="rating-row">
          ${[1, 2, 3, 4, 5]
            .map(
              (value) => `
                <label>
                  <input type="radio" name="${name}" value="${value}" data-question-id="${question.id}" ${String(draft.values[question.id] || "") === String(value) ? "checked" : ""} />
                  <span class="option-text">${value}</span>
                </label>
              `,
            )
            .join("")}
        </div>
      </div>
    `;
  }

  if (question.type === "choice") {
    const choiceOptions = getChoiceOptionsForDraft(question, surveyId);
    // 回数券を6回券に選び直したときなど、今の選択肢に無い答えは残さない（10回目のまま送られないように）
    const chosen = String(draft.values[question.id] || "");
    if (chosen && !choiceOptions.includes(chosen) && question.options.includes(chosen)) {
      draft.values[question.id] = "";
    }
    const expected = prefillExpectedAnswer(question, surveyId, draft, choiceOptions);
    return `
      <div class="question-block" data-question-wrap="${question.id}" role="group">
        <div class="question-legend">${label}</div>
        ${renderExpectedAnswerNote(question, expected, draft.values[question.id])}
        <div class="choice-row">
          ${choiceOptions
            .map(
              (option) => `
                <label>
                  <input type="radio" name="${name}" value="${escapeHtml(option)}" data-question-id="${question.id}" ${String(draft.values[question.id] || "") === option ? "checked" : ""} />
                  <span class="option-text">${escapeHtml(option)}</span>
                </label>
              `,
            )
            .join("")}
        </div>
      </div>
    `;
  }

  if (question.type === "checkbox") {
    const selected = new Set(selectedCheckboxValues);
    if (isGroupedOptionQuestion(question)) {
      const categories = getGroupedOptionCategories(question);
      const openCategoryIds = getOpenConcernCategories(surveyId, question.id, selectedCheckboxValues, categories);
      const looseOptions = question.options.filter((option) => !getOptionCategoryParts(option));
      return `
        <div class="question-block" data-question-wrap="${question.id}" role="group">
          <div class="question-legend">${label}</div>
          ${renderPreviousConcernFocusNote(previousFocus)}
          <div class="question-caption">気になるカテゴリを押すと、お悩みが下に開きます。もう一度押すと閉じますが、選んだ内容は残ります。</div>
          <div class="concern-category-list">
            ${categories.map((category) => {
              const isActive = openCategoryIds.includes(category.id);
              const selectedCount = countSelectedInCategory(category, selectedCheckboxValues);
              return `
                <div class="concern-category-card ${isActive ? "active" : ""}">
                  <button
                    class="selection-button ${isActive ? "active" : ""}"
                    type="button"
                    aria-expanded="${isActive ? "true" : "false"}"
                    data-concern-category="${escapeHtml(category.id)}"
                    data-question-id="${question.id}"
                  >
                    <span class="concern-category-name">${escapeHtml(category.label)}</span>
                    ${selectedCount ? `<span class="concern-category-count">${selectedCount}件選択中</span>` : ""}
                  </button>
                  ${
                    isActive
                      ? `
                        <div class="checkbox-row concern-option-list">
                          ${category.options
                            .map(
                              (option) => `
                                <label>
                                  <input type="checkbox" name="${name}" value="${escapeHtml(option)}" data-question-id="${question.id}" ${selected.has(option) ? "checked" : ""} />
                                  <span class="option-text">${escapeHtml(getOptionCategoryParts(option).text)}</span>
                                </label>
                              `,
                            )
                            .join("")}
                        </div>
                      `
                      : ""
                  }
                </div>
              `;
            }).join("")}
          </div>
          ${
            looseOptions.length
              ? `<div class="checkbox-row concern-option-list">
                  ${looseOptions
                    .map(
                      (option) => `
                        <label>
                          <input type="checkbox" name="${name}" value="${escapeHtml(option)}" data-question-id="${question.id}" ${selected.has(option) ? "checked" : ""} />
                          <span class="option-text">${escapeHtml(option)}</span>
                        </label>
                      `,
                    )
                    .join("")}
                </div>`
              : ""
          }
          ${openCategoryIds.length ? "" : `<div class="empty">カテゴリを押すと項目が開きます。</div>`}
        </div>
      `;
    }
    if (question.id === SESSION_CONCERN_QUESTION_ID) {
      const openCategoryIds = getOpenConcernCategories(surveyId, question.id, selectedCheckboxValues);
      return `
        <div class="question-block" data-question-wrap="${question.id}" role="group">
          <div class="question-legend">${label}</div>
          <div class="question-caption">気になるカテゴリを開いて、該当する項目にチェックしてください。カテゴリはいくつでも開けます。もう一度押すと閉じますが、選んだ内容は残ります。</div>
          <div class="concern-category-list">
            ${SESSION_CONCERN_CATEGORIES.map((category) => {
              const isActive = openCategoryIds.includes(category.id);
              const selectedCount = countSelectedInCategory(category, selectedCheckboxValues);
              return `
                <div class="concern-category-card ${isActive ? "active" : ""}">
                  <button
                    class="selection-button ${isActive ? "active" : ""}"
                    type="button"
                    aria-expanded="${isActive ? "true" : "false"}"
                    data-concern-category="${escapeHtml(category.id)}"
                    data-question-id="${question.id}"
                  >
                    <span class="concern-category-name">${escapeHtml(category.label)}</span>
                    ${selectedCount ? `<span class="concern-category-count">${selectedCount}件選択中</span>` : ""}
                  </button>
                  ${
                    isActive
                      ? `
                        <div class="checkbox-row concern-option-list">
                          ${category.options
                            .map(
                              (option) => `
                                <label>
                                  <input type="checkbox" name="${name}" value="${escapeHtml(option)}" data-question-id="${question.id}" ${selected.has(option) ? "checked" : ""} />
                                  <span class="option-text">${escapeHtml(option)}</span>
                                </label>
                              `,
                            )
                            .join("")}
                        </div>
                      `
                      : ""
                  }
                </div>
              `;
            }).join("")}
          </div>
          <div class="checkbox-row concern-option-list">
            <div class="checkbox-option-card">
              <label>
                <input
                  type="checkbox"
                  name="${name}"
                  value="${escapeHtml(SESSION_CONCERN_OTHER_OPTION)}"
                  data-question-id="${question.id}"
                  ${selected.has(SESSION_CONCERN_OTHER_OPTION) ? "checked" : ""}
                />
                <span class="option-text">${escapeHtml(SESSION_CONCERN_OTHER_OPTION)}</span>
              </label>
              ${selected.has(SESSION_CONCERN_OTHER_OPTION)
                ? renderInlineOtherTextarea(
                    SESSION_CONCERN_OTHER_QUESTION_ID,
                    surveyId,
                    "その他（長文）の内容を入力してください",
                  )
                : ""}
            </div>
          </div>
          ${openCategoryIds.length ? "" : `<div class="empty">カテゴリを押すと項目が開きます。</div>`}
        </div>
      `;
    }
    return `
      <div class="question-block" data-question-wrap="${question.id}" role="group">
        <div class="question-legend">${label}</div>
        <div class="checkbox-row">
          ${question.options
            .map(
              (option) => option === "その他（自由記述）"
                ? `
                    <div class="checkbox-option-card">
                      <label>
                        <input type="checkbox" name="${name}" value="${escapeHtml(option)}" data-question-id="${question.id}" ${selected.has(option) ? "checked" : ""} />
                        <span class="option-text">${escapeHtml(option)}</span>
                      </label>
                      ${selected.has(option)
                        ? renderInlineOtherTextarea(
                            SESSION_LIFE_CHANGES_OTHER_QUESTION_ID,
                            surveyId,
                            "その他（自由記述）の内容を入力してください",
                          )
                        : ""}
                    </div>
                  `
                : `
                    <label>
                      <input type="checkbox" name="${name}" value="${escapeHtml(option)}" data-question-id="${question.id}" ${selected.has(option) ? "checked" : ""} />
                      <span class="option-text">${escapeHtml(option)}</span>
                    </label>
                  `,
            )
            .join("")}
        </div>
      </div>
    `;
  }

  if (question.type === "photo") {
    const files = getDraftPhotos(surveyId, question.id);
    const maxFiles = getPhotoQuestionFileLimit(question);
    const requiredPhotoCount = getPhotoQuestionRequiredCount(question, surveyId);
    return `
      <div class="question-block" data-question-wrap="${question.id}">
        <div class="question-label">${label}</div>
        <input type="file" name="${name}" accept="image/*" multiple hidden data-photo-input="${question.id}" />
        <div class="photo-actions">
          <button class="secondary-button" type="button" data-photo-pick="${question.id}" data-photo-mode="append">
            ${files.length ? "写真を追加" : "写真を選ぶ"}
          </button>
          ${files.length ? `<button class="ghost-button" type="button" data-photo-pick="${question.id}" data-photo-mode="replace">撮り直す</button>` : ""}
        </div>
        <span class="field-help">スマホ内の写真を選択してください。${requiredPhotoCount > 1 ? `${requiredPhotoCount}枚必須、` : ""}最大 ${maxFiles} 枚まで添付できます。</span>
        ${
          files.length
            ? `
              <div class="photo-list editable">
                ${files
                  .map((file, fileIndex) => {
                    const preview = getPhotoPreviewSrc(file);
                    return `
                      <div class="photo-thumb editable-thumb">
                        ${preview ? `<img src="${escapeHtml(preview)}" alt="${escapeHtml(file.name || "photo")}" />` : ""}
                        <span>${escapeHtml(file.name || `写真${fileIndex + 1}`)}</span>
                        ${formatPhotoCapturedAt(file.capturedAt) ? `<span class="meta">撮影日: ${escapeHtml(formatPhotoCapturedAt(file.capturedAt))}</span>` : ""}
                        <button class="ghost-button small-button" type="button" data-photo-remove="${question.id}" data-photo-index="${fileIndex}">
                          削除
                        </button>
                      </div>
                    `;
                  })
                  .join("")}
              </div>
            `
            : `<div class="empty">まだ写真は追加されていません。</div>`
        }
      </div>
    `;
  }

  return `
    <label class="question-block" data-question-wrap="${question.id}">
      ${label}
      <input type="text" name="${name}" data-question-id="${question.id}" value="${escapeHtml(draft.values[question.id] || "")}"${question.placeholder ? ` placeholder="${escapeHtml(question.placeholder)}"` : ""} />
    </label>
  `;
}

function renderSummaryValue(answer) {
  if (Array.isArray(answer.files) && answer.files.length) {
    return `
      <div class="photo-list">
        ${answer.files
          .map((file) => {
            const preview = getPhotoPreviewSrc(file);
            return `
              <div class="photo-thumb">
                ${preview ? `<img src="${escapeHtml(preview)}" alt="${escapeHtml(file.name || "photo")}" />` : ""}
                <span>${escapeHtml(file.name || "写真")}</span>
                ${formatPhotoCapturedAt(file.capturedAt) ? `<span class="meta">撮影日: ${escapeHtml(formatPhotoCapturedAt(file.capturedAt))}</span>` : ""}
              </div>
            `;
          })
          .join("")}
      </div>
    `;
  }
  return escapeHtml(
    Array.isArray(answer.value) ? answer.value.join(", ") : answer.value || "未回答",
  );
}

function renderConfirmPanel(survey) {
  const prepared = appState.confirmPayload;
  if (!prepared) {
    appState.panelMode = "form";
    renderAnswerPanel();
    return;
  }

  answerPanel.innerHTML = `
    <div class="section-head survey-toolbar">
      <div>
        <h2>${escapeHtml(survey.title)}</h2>
        <p>内容を確認して送信してください。</p>
      </div>
      <span class="badge">${appState.editingResponseId ? "回答修正" : "送信前確認"}</span>
    </div>
    <div class="confirm-list">
      ${prepared.summary
        .map(
          (answer) => `
            <article class="question-block">
              <strong>${escapeHtml(answer.label)}</strong>
              <div>${renderSummaryValue(answer)}</div>
            </article>
          `,
        )
        .join("")}
    </div>
    <div class="action-row">
      <button id="backToFormButton" class="secondary-button" type="button">修正する</button>
      <button id="confirmSubmitButton" class="primary-button" type="button">${appState.editingResponseId ? "更新する" : "送信する"}</button>
    </div>
  `;

  document.querySelector("#backToFormButton").addEventListener("click", () => {
    appState.panelMode = "form";
    renderAnswerPanel();
  });
  document.querySelector("#confirmSubmitButton").addEventListener("click", () => {
    void submitPreparedAnswer();
  });
  attachCommonButtons();
}

function renderCompletionPanel(survey) {
  const submittedAt = appState.lastSubmittedResponse?.submittedAt;
  answerPanel.innerHTML = `
    <section class="completion-card">
      <div class="eyebrow">${appState.lastSubmissionWasEdit ? "Updated" : "Completed"}</div>
      <h2>${escapeHtml(survey.title)}</h2>
      <p>${escapeHtml(
        appState.lastSubmissionWasEdit
          ? "回答を更新しました。"
          : survey.completionMessage || "ご回答ありがとうございました。"
      )}</p>
      ${
        submittedAt
          ? `<div class="meta">送信日時: ${formatDate(submittedAt)}</div>`
          : ""
      }
      ${appState.lastSubmissionWasEdit ? "" : renderMonitorFinalNotice(survey, appState.lastSubmittedResponse)}
      <div class="action-row">
        <button id="completionHistoryButton" class="secondary-button" type="button">履歴を見る</button>
        <button id="completionHomeButton" class="primary-button" type="button">ホームへ戻る</button>
      </div>
    </section>
  `;

  document.querySelector("#completionHistoryButton").addEventListener("click", () => {
    setPage("history");
  });
  document.querySelector("#completionHomeButton").addEventListener("click", () => {
    appState.panelMode = "form";
    appState.lastSubmittedResponse = null;
    appState.editingResponseId = "";
    appState.lastSubmissionWasEdit = false;
    setPage("home");
    renderSurveys();
    renderAnswerPanel();
  });
  attachCommonButtons();
}

// 集計中に、回数券の枚数・回数が入らないまま回答いただくときのご案内。
//
// 何も言わずに空のまま送らせると、お客様は「入れ忘れた」と思われる。
// こちらで入れることをお伝えしておく。
function 集計中の回数券のご案内_(surveyId) {
  if (!集計中のお知らせを出すか_) return "";
  if (surveyId !== SESSION_SURVEY_ID) return "";
  // 回数券の位置が埋まっているなら、断りは要らない。
  if (getSessionTicketRoundSelection(surveyId)) return "";
  return `
    <div class="ticket-notice" role="status">
      <strong>回数券の枚数・回数は、あとでこちらが入力します</strong>
      <p>
        ただいま回数券スタンプを集計しております。そのため、この回答には
        何枚目・何回目が入りません。ご記入いただく必要はございません。<br>
        こちらで確認して入力いたしますので、そのままご回答ください。
      </p>
    </div>
  `;
}

function renderFormPanel(survey) {
  const surveyId = survey.id;
  const draft = getSurveyDraft(surveyId);
  const availability = getSurveyAvailability(survey);
  // 前回選んだお悩みを先に選んでおく。続く「お悩みごとの質問」の出し分けがこの答えで決まるため
  const focusQuestion = survey.questions.find((question) => question.id === CONCERN_FOCUS_QUESTION_ID);
  if (focusQuestion && isQuestionVisible(focusQuestion, buildDraftAnswerMap(survey, draft), surveyId)) {
    prefillPreviousConcernFocus(focusQuestion, surveyId, draft);
  }
  const visibleQuestions = getVisibleQuestions(survey, draft);
  // 施術後アンケートでお客様に選んでいただくのは施術内容だけ（院長 2026-11-16。回数券の途中でキャンペーンに
  // 入ることがあり、こちらで施術内容を決めると外れるため）。単発の施術回数は、これまでの単発の回答から数えて入れ、聞かない
  const hiddenAutoQuestionIds = new Set();
  if (isSessionSurvey(survey) && getSessionTypeSelection(surveyId) === "単発") {
    const countQuestion = visibleQuestions.find((question) => question.id === SESSION_TREATMENT_COUNT_QUESTION_ID);
    const expected = countQuestion ? getExpectedAnswerFromHistory(countQuestion, surveyId) : "";
    if (countQuestion && expected && (countQuestion.options || []).includes(expected)) {
      if (!normalizeText(draft.values[countQuestion.id]) && !appState.editingResponseId) draft.values[countQuestion.id] = expected;
      if (normalizeText(draft.values[countQuestion.id])) hiddenAutoQuestionIds.add(countQuestion.id);
    }
  }
  // モニターアンケート・施術後の「何回目のビジリスですか」も、スタンプの数＋1を入れて聞かない（院長 2026-12-07）。
  // 数えられない・選択肢を超える・送った回答を直しているときは、今までどおり出す。
  // 数がずれていたら、院長が管理画面の回答管理で直す（スタンプカードも直した回数で数え直される）
  // 記録を読み込み中・読めなかったときは数えない（0件として「2回目」にしてしまわないように）
  if (
    surveyId === MONITOR_SURVEY_ID &&
    !appState.editingResponseId &&
    !appState.historyLoading &&
    !appState.historyLoadError &&
    computeMonitorCard()
  ) {
    const roundQuestion = visibleQuestions.find((question) => question.id === MONITOR_ROUND_QUESTION_ID);
    const expected = roundQuestion ? getExpectedAnswerFromHistory(roundQuestion, surveyId) : "";
    if (roundQuestion && expected && (roundQuestion.options || []).includes(expected)) {
      draft.values[roundQuestion.id] = expected;
      hiddenAutoQuestionIds.add(roundQuestion.id);
    }
  }
  const renderableQuestions = visibleQuestions.filter(
    (question) => !isInlineManagedTextareaQuestion(question) && !hiddenAutoQuestionIds.has(question.id),
  );
  const progress = getProgress(survey, draft);

  answerPanel.innerHTML = `
    ${renderPendingNotice()}
    ${集計中の回数券のご案内_(surveyId)}
    <div class="section-head survey-toolbar">
      <div>
        <h2>${escapeHtml(survey.title)}</h2>
        <p>${escapeHtml(survey.description)}</p>
      </div>
      <button id="backToHomeButton" class="ghost-button" type="button">一覧へ戻る</button>
    </div>
    <div class="notice-row">
      <span class="badge ${availability.open ? "open" : "closed"} ${availability.nearDeadline ? "warn" : ""}">${escapeHtml(availability.label)}</span>
      <span class="meta">${escapeHtml(availability.detail)}</span>
    </div>
    ${
      survey.introMessage
        ? `
          <article class="policy-card intro-card">
            <strong>ご案内</strong>
            <p>${escapeHtml(survey.introMessage)}</p>
          </article>
        `
        : ""
    }
    ${
      availability.nearDeadline
        ? `
          <article class="policy-card deadline-card">
            <strong>回答期限が近づいています</strong>
            <p>${escapeHtml(availability.detail)}</p>
          </article>
        `
        : ""
    }
    ${renderProgressBar(progress)}
    ${renderDraftStatusCard(surveyId)}
    ${
      isSessionSurvey(survey)
        ? `
          <div class="question-block prefilled-answer">
            <strong>施術内容</strong>
            <div>${escapeHtml(getSessionTypeSelection(surveyId))}</div>
            ${
              getSessionTypeSelection(surveyId) === "回数券"
                ? `
                  <strong>回数券の種類</strong>
                  <div>${escapeHtml(getSessionTicketPlanSelection(surveyId))}</div>
                  <strong>ホーム画面の枚数記録</strong>
                  <div>${escapeHtml(getSessionTicketSheetSelection(surveyId))}</div>
                  <strong>回数券の何回目</strong>
                  <div>${escapeHtml(getSessionTicketRoundSelection(surveyId))}</div>
                `
                : ""
            }
            <button id="changeSessionTypeButton" class="ghost-button" type="button">変更する</button>
          </div>
        `
        : ""
    }
    ${
      !availability.open
        ? `<div class="empty">このアンケートは現在回答を受け付けていません。</div>`
        : ""
    }
    <form id="answerForm" class="question-list">
      ${renderableQuestions.map((question, index) => renderQuestion(question, index, surveyId)).join("")}
      ${
        surveyRequiresConsent(survey)
          ? `
            <div class="question-block consent-block" data-question-wrap="${getAgreementDraftKey(surveyId)}">
              <span>同意確認</span>
              <label class="inline-check">
                <input
                  type="checkbox"
                  name="agreement"
                  data-agreement-input="true"
                  ${isAgreementAccepted(surveyId) ? "checked" : ""}
                />
                <span>${escapeHtml(appState.publicInfo.consentText || "回答内容と添付写真の利用に同意します。")}</span>
              </label>
            </div>
          `
          : ""
      }
      ${
        renderableQuestions.length
          ? `<button class="primary-button" type="submit">${appState.editingResponseId ? "確認へ進む" : "内容を確認する"}</button>`
          : `<div class="empty">表示できる質問がありません。</div>`
      }
    </form>
    ${
      isSessionSurvey(survey)
        ? ""
        : `
          <article class="policy-card">
            <strong>取り扱いについて</strong>
            <p>${escapeHtml(appState.publicInfo.dataPolicyText || "ご回答内容は院内管理のために利用します。")}</p>
            <div class="meta">Version ${escapeHtml(appState.publicInfo.version || APP_VERSION)}</div>
          </article>
        `
    }
  `;

  document.querySelector("#backToHomeButton").addEventListener("click", () => setPage("home"));
  document.querySelector("#clearDraftButton")?.addEventListener("click", () => {
    clearSurveyDraft(surveyId);
    appState.confirmPayload = null;
    if (appState.editingResponseId) {
      appState.editingResponseId = "";
    }
    showToast("下書きを削除しました。");
    renderSurveys();
    renderAnswerPanel();
  });
  document.querySelector("#changeSessionTypeButton")?.addEventListener("click", () => {
    clearSessionSelections(surveyId);
    renderAnswerPanel();
  });

  if (availability.open) {
    attachAnswerFormHandlers(document.querySelector("#answerForm"), survey);
  }
  attachCommonButtons();
}

function renderAnswerPanel() {
  const survey = getSelectedSurvey();
  if (!survey) {
    answerPanel.innerHTML = `
      ${renderPendingNotice()}
      <div class="empty">ホームに戻って、回答したいアンケートを選択してください。</div>
    `;
    attachCommonButtons();
    return;
  }

  const surveyId = survey.id;
  const draft = getSurveyDraft(surveyId);

  if (appState.panelMode === "confirm") {
    renderConfirmPanel(survey);
    return;
  }
  if (appState.panelMode === "complete" && appState.lastSubmittedResponse?.surveyId === surveyId) {
    renderCompletionPanel(survey);
    return;
  }

  if (isSessionSurvey(survey) && !getSessionTypeSelection(surveyId)) {
    renderSessionTypeStep(survey, surveyId);
    return;
  }
  if (
    isSessionSurvey(survey) &&
    getSessionTypeSelection(surveyId) === "回数券" &&
    (!getSessionTicketRoundSelection(surveyId) || isTicketCardExpired(getActiveTicketCardState()))
  ) {
    if (hasCustomerSession() && appState.historyLoading) {
      answerPanel.innerHTML = `
        ${renderPendingNotice()}
        <div class="section-head survey-toolbar">
          <div>
            <h2>${escapeHtml(survey.title)}</h2>
            <p>ホーム画面のスタンプカードを確認しています。</p>
          </div>
        </div>
        <div class="empty">回数券カードを読み込み中です。</div>
      `;
      attachCommonButtons();
      return;
    }
    // 種類・何枚目・何回目は現在のカードから自動反映（お客様の入力は不要）
    const ticketFillStatus = ensureSessionTicketPositionSelection(surveyId);
    // 有効期限が切れた回数券は、集計中でも通さない（院長 2026-11-16）
    if (ticketFillStatus === "expired") {
      renderTicketCardNeededStep(survey, surveyId, "expired");
      return;
    }

    // **集計中はここで止めない。**
    //
    // ふだんは、回数券カードが無い・使い切っている場合に案内を出して
    // 先へ進ませない。スタンプの位置が決まらないまま回答されると、
    // 何回目の施術かが記録に残らないため。
    //
    // ただしいまは受付で回数券の使用実績を数え直している最中で、
    // カードが正しく入っていない方がいる。そのままだと
    // **アンケートそのものが出せなくなる。**
    // ご感想をいただくことのほうが大切なので、集計中は通す。
    // 何枚目・何回目は空のまま送られ、あとから受付で入れる。
    if (!集計中のお知らせを出すか_) {
      if (ticketFillStatus === "final-measurement") {
        renderTicketFinalMeasurementStep(survey, surveyId);
        return;
      }
      if (ticketFillStatus !== "ok") {
        renderTicketCardNeededStep(survey, surveyId);
        return;
      }
    }
    // フォームへ進む
  }

  renderFormPanel(survey, draft);
}

function attachAnswerFormHandlers(form, survey) {
  if (!form) return;

  form.addEventListener("input", (event) => {
    const input = event.target;
    if (input.dataset.agreementInput) {
      setAgreementAccepted(survey.id, input.checked);
      refreshDraftStatusDisplay(survey.id);
      return;
    }
    const questionId = input.dataset.questionId;
    if (!questionId) return;

    if (input.type === "checkbox") {
      // 画面に出ている分だけを集めると、閉じているカテゴリの選択が消える。
      // いま出ていない選択肢は下書きの値をそのまま引き継ぐ。
      const nodes = Array.from(
        form.querySelectorAll(`input[type="checkbox"][data-question-id="${questionId}"]`),
      );
      const shown = new Set(nodes.map((node) => node.value));
      const checked = nodes.filter((node) => node.checked).map((node) => node.value);
      const previous = getDraftValue(survey.id, questionId);
      const hidden = Array.isArray(previous) ? previous.filter((value) => !shown.has(value)) : [];

      // 並びは設問の選択肢の順に揃える。記録に出る順が押した順で入れ替わらないように。
      const question = survey.questions.find((item) => item.id === questionId);
      const picked = new Set(hidden.concat(checked));
      const values = Array.isArray(question?.options)
        ? question.options.filter((option) => picked.has(option))
        : Array.from(picked);

      updateDraftValue(survey.id, questionId, values);
      if (doesQuestionAffectVisibility(survey, questionId)) {
        renderAnswerPanel();
        return;
      }
      refreshProgressDisplay(survey);
      return;
    }

    if (input.type === "radio") {
      updateDraftValue(survey.id, questionId, input.value);
      renderAnswerPanel();
      return;
    }

    updateDraftValue(survey.id, questionId, input.value);
    refreshProgressDisplay(survey);
  });

  form.querySelectorAll("[data-photo-pick]").forEach((button) => {
    button.addEventListener("click", () => {
      const questionId = button.dataset.photoPick;
      const input = form.querySelector(`[data-photo-input="${questionId}"]`);
      if (!input) return;
      input.dataset.photoMode = button.dataset.photoMode || "append";
      input.click();
    });
  });

  form.querySelectorAll("[data-concern-category]").forEach((button) => {
    button.addEventListener("click", () => {
      const questionId = button.dataset.questionId;
      const categoryId = button.dataset.concernCategory;
      if (!questionId || !categoryId) return;
      const stored = getDraftValue(survey.id, questionId);
      const selected = Array.isArray(stored) ? stored : [];
      const question = survey.questions.find((item) => item.id === questionId);
      toggleConcernCategory(survey.id, questionId, categoryId, selected, getConcernCategoriesFor(question));
      renderAnswerPanel();
    });
  });

  form.querySelectorAll("[data-photo-input]").forEach((input) => {
    input.addEventListener("change", async () => {
      const questionId = input.dataset.photoInput;
      const files = Array.from(input.files || []);
      if (!files.length) return;

      const question = survey.questions.find((item) => item.id === questionId);
      const maxFiles = getPhotoQuestionFileLimit(question);
      const existing = getDraftPhotos(survey.id, questionId);
      const nextFiles = input.dataset.photoMode === "replace" ? [] : existing.slice();

      try {
        for (const file of files.slice(0, maxFiles)) {
          nextFiles.push(await preparePhotoFile(file));
        }
        updateDraftPhotos(survey.id, questionId, nextFiles.slice(0, maxFiles));
        renderAnswerPanel();
      } catch (error) {
        reportClientError("customer.photo.prepare", error, { questionId });
        showToast(error.message || "写真を追加できませんでした。");
      } finally {
        input.value = "";
      }
    });
  });

  form.querySelectorAll("[data-photo-remove]").forEach((button) => {
    button.addEventListener("click", () => {
      const questionId = button.dataset.photoRemove;
      const index = Number(button.dataset.photoIndex);
      const files = getDraftPhotos(survey.id, questionId).slice();
      files.splice(index, 1);
      updateDraftPhotos(survey.id, questionId, files);
      renderAnswerPanel();
    });
  });

  form.addEventListener("submit", (event) => {
    event.preventDefault();
    try {
      const prepared = prepareSubmissionFromDraft(survey, getSurveyDraft(survey.id));
      appState.confirmPayload = prepared;
      appState.panelMode = "confirm";
      renderAnswerPanel();
    } catch (error) {
      reportClientError("customer.prepareSubmission", error, { surveyId: survey.id });
      scrollToQuestion(error.questionId);
      showToast(error.message || "回答内容を確認できませんでした。");
    }
  });
}

function prepareSubmissionFromDraft(survey, draft) {
  const answerMap = buildDraftAnswerMap(survey, draft);
  const answers = [];
  const summary = [];

  if (isSessionSurvey(survey) && getSessionTypeSelection(survey.id) === "回数券") {
    const mismatchMessage = getSessionTicketRoundMismatchMessage(
      getSessionTicketPlanSelection(survey.id),
      getSessionTicketSheetSelection(survey.id),
      getSessionTicketRoundSelection(survey.id),
      { excludeResponseId: appState.editingResponseId },
    );
    if (mismatchMessage) {
      throw makeValidationError(SESSION_TICKET_ROUND_QUESTION_ID, mismatchMessage);
    }
  }

  for (const question of survey.questions) {
    const visible = getSubmissionQuestionVisibility(question, answerMap, survey.id);
    const required = isQuestionRequired(question, survey.id);

    if (question.type === "photo") {
      const files = visible ? getDraftPhotos(survey.id, question.id) : [];
      const requiredPhotoCount = getPhotoQuestionRequiredCount(question, survey.id);
      const maxFiles = getPhotoQuestionFileLimit(question);
      if (visible && files.length > maxFiles) {
        throw makeValidationError(question.id, `写真は${maxFiles}枚まで添付できます。`);
      }
      if (visible && required && files.length < requiredPhotoCount) {
        throw makeValidationError(
          question.id,
          requiredPhotoCount === 1 ? "未回答の質問があります。" : `写真を${requiredPhotoCount}枚添付してください。`,
        );
      }
      answers.push({ questionId: question.id, files: cloneData(files) });
      if (visible) {
        summary.push({
          questionId: question.id,
          label: getQuestionLabel(question, survey.id),
          files,
        });
      }
      continue;
    }

    let value = draft.values[question.id];
    if (question.type === "checkbox") {
      value = Array.isArray(value) ? value.map(normalizeText).filter(Boolean) : [];
      if (visible && required && !value.length) {
        throw makeValidationError(question.id, "未回答の質問があります。");
      }
      if (visible && value.some((item) => !question.options.includes(item))) {
        throw makeValidationError(question.id, "選択肢から回答してください。");
      }
      answers.push({ questionId: question.id, value: visible ? value : [] });
      if (visible) {
        summary.push({
          questionId: question.id,
          label: getQuestionLabel(question, survey.id),
          value,
        });
      }
      continue;
    }

    value = normalizeText(value);
    if (visible && required && !value) {
      throw makeValidationError(question.id, "未回答の質問があります。");
    }
    if (visible && question.type === "rating" && value && !["1", "2", "3", "4", "5"].includes(value)) {
      throw makeValidationError(question.id, "5段階評価の選択が正しくありません。");
    }
    if (visible && question.type === "choice" && value && !question.options.includes(value)) {
      throw makeValidationError(question.id, "選択肢から回答してください。");
    }
    answers.push({ questionId: question.id, value: visible ? value : "" });
    if (visible) {
      summary.push({
        questionId: question.id,
        label: getQuestionLabel(question, survey.id),
        value,
      });
    }
  }

  if (surveyRequiresConsent(survey) && !isAgreementAccepted(survey.id)) {
    throw makeValidationError(
      getAgreementDraftKey(survey.id),
      "同意確認にチェックを入れてください。",
    );
  }

  return { answers, summary };
}

async function submitPreparedAnswer() {
  const survey = getSelectedSurvey();
  if (!survey || !appState.confirmPayload) return;
  if (!hasCustomerSession()) {
    showToast("入口の画面からお入りください。");
    setPage("login");
    return;
  }
  if (!appState.editingResponseId && !canSubmitNewResponseForSurvey(survey.id)) {
    showToast(buildSurveyResubmissionCooldownMessage(survey.id));
    renderSurveys();
    return;
  }

  const button = document.querySelector("#confirmSubmitButton");
  if (button) {
    button.disabled = true;
    button.textContent = appState.editingResponseId ? "更新中です" : "送信中です";
  }

  const body = {
    surveyId: survey.id,
    customer: appState.customer,
    answers: appState.confirmPayload.answers,
  };
  const path = appState.editingResponseId
    ? `/api/public/responses/${encodeURIComponent(appState.editingResponseId)}`
    : "/api/public/responses";
  const method = appState.editingResponseId ? "PUT" : "POST";

  try {
    const result = await api.request(path, {
      method,
      body,
    });
    clearPendingSubmission();
    clearSurveyDraft(survey.id);
    appState.confirmPayload = null;
    appState.panelMode = "complete";
    // 総合アンケートのあとの特典の案内は、送った答えで出す（返ってきた形に答えが無いときは送ったものを使う）
    appState.lastSubmittedResponse = result.response
      ? { ...result.response, answers: result.response.answers || body.answers }
      : null;
    appState.lastSubmissionWasEdit = method === "PUT";
    appState.editingResponseId = "";
    await loadHistory();
    renderSurveys();
    renderAnswerPanel();
    showToast(method === "PUT" ? "回答を更新しました。" : "回答を送信しました。");
  } catch (error) {
    reportClientError("customer.submit", error, { surveyId: survey.id, method });
    storePendingSubmission({
      savedAt: new Date().toISOString(),
      surveyId: survey.id,
      surveyTitle: survey.title,
      method,
      path,
      body,
    });
    showToast(error.message || "回答を送信できませんでした。");
    renderSurveys();
    renderAnswerPanel();
  } finally {
    if (button) {
      button.disabled = false;
      button.textContent = appState.editingResponseId ? "更新する" : "送信する";
    }
  }
}

function canEditResponse(response) {
  return Date.now() - new Date(response.submittedAt).getTime() <= RESPONSE_EDIT_WINDOW_MS;
}

function responseToDraft(response) {
  const draft = { values: {}, photos: {} };
  (Array.isArray(response.answers) ? response.answers : []).forEach((answer) => {
    if (Array.isArray(answer.files) && answer.files.length) {
      draft.photos[answer.questionId] = cloneData(answer.files);
      return;
    }
    const survey = appState.surveys.find((item) => item.id === response.surveyId);
    const question = survey?.questions.find((item) => item.id === answer.questionId);
    if (question?.type === "checkbox") {
      draft.values[answer.questionId] = String(answer.value || "")
        .split(",")
        .map((item) => item.trim())
        .filter(Boolean);
      return;
    }
    draft.values[answer.questionId] = answer.value || "";
  });
  return draft;
}

function startResponseEdit(responseId) {
  const response = appState.history.find((item) => item.id === responseId);
  if (!response) return;
  const survey = appState.surveys.find((item) => item.id === response.surveyId);
  if (!survey) {
    showToast("アンケート定義を読み込んでから再度お試しください。");
    return;
  }
  setSurveyDraft(survey.id, responseToDraft(response));
  appState.selectedSurveyId = survey.id;
  appState.panelMode = "form";
  appState.confirmPayload = null;
  appState.editingResponseId = response.id;
  appState.lastSubmittedResponse = null;
  appState.lastSubmissionWasEdit = false;
  renderSurveys();
  renderAnswerPanel();
  setPage("survey");
}

function renderAnswerValue(answer) {
  if (Array.isArray(answer.files) && answer.files.length) {
    return `
      <div class="photo-list">
        ${answer.files
          .map((file) => {
            const href = getPhotoOpenHref(file);
            const preview = getPhotoPreviewSrc(file);
            return `
              <a class="photo-thumb" href="${escapeHtml(href)}" target="_blank" rel="noopener">
                ${preview ? `<img src="${escapeHtml(preview)}" alt="${escapeHtml(file.name || "photo")}" />` : ""}
                <span>${escapeHtml(file.name || "写真")}</span>
                ${formatPhotoCapturedAt(file.capturedAt) ? `<span class="meta">撮影日: ${escapeHtml(formatPhotoCapturedAt(file.capturedAt))}</span>` : ""}
              </a>
            `;
          })
          .join("")}
      </div>
    `;
  }
  return escapeHtml(answer.value || "未回答");
}

// 計測写真は1枚ずつ大きく見せるスライド形式。左右の矢印・ドット・枚数表示で送り、
// スワイプ（横スクロール）でも同じように動く。写真をタップすると元画像を開く。
function renderMeasurementPhotoSwipe(files) {
  if (!Array.isArray(files) || !files.length) return "";
  const multiple = files.length > 1;
  return `
    <div class="measurement-photo-carousel" data-photo-carousel aria-roledescription="カルーセル" aria-label="計測写真">
      <div class="measurement-photo-carousel-stage">
        ${
          multiple
            ? `
              <button class="measurement-photo-carousel-nav is-prev" type="button" data-carousel-prev aria-label="前の写真">‹</button>
              <button class="measurement-photo-carousel-nav is-next" type="button" data-carousel-next aria-label="次の写真">›</button>
            `
            : ""
        }
        <div class="measurement-photo-carousel-viewport" data-carousel-viewport>
          <div class="measurement-photo-carousel-track">
            ${files
              .map((file, index) => {
                const href = getPhotoOpenHref(file);
                const preview = getPhotoPreviewSrc(file);
                const capturedAt = formatPhotoCapturedAt(file.capturedAt);
                return `
                  <figure class="measurement-photo-carousel-slide" data-carousel-slide="${index}" aria-label="${index + 1} / ${files.length}">
                    <a class="measurement-photo-carousel-frame" href="${escapeHtml(href)}" target="_blank" rel="noopener">
                      ${
                        preview
                          ? `<img src="${escapeHtml(preview)}" alt="${escapeHtml(file.name || `計測写真${index + 1}`)}" loading="lazy" />`
                          : `<span class="measurement-photo-carousel-noimage">画像を表示できません</span>`
                      }
                    </a>
                    <figcaption>
                      <span>${escapeHtml(file.name || `写真${index + 1}`)}</span>
                      ${capturedAt ? `<span class="meta">撮影日: ${escapeHtml(capturedAt)}</span>` : ""}
                    </figcaption>
                  </figure>
                `;
              })
              .join("")}
          </div>
        </div>
        ${multiple ? `<div class="measurement-photo-carousel-counter" data-carousel-counter>1 / ${files.length}</div>` : ""}
      </div>
      ${
        multiple
          ? `
            <div class="measurement-photo-carousel-dots" role="tablist" aria-label="計測写真の切り替え">
              ${files
                .map(
                  (_file, index) => `
                    <button
                      class="measurement-photo-carousel-dot ${index === 0 ? "is-active" : ""}"
                      type="button"
                      role="tab"
                      data-carousel-dot="${index}"
                      aria-label="${index + 1}枚目を表示"
                    ></button>
                  `,
                )
                .join("")}
            </div>
            <div class="meta measurement-photo-carousel-hint">左右にスワイプ、または矢印で写真を切り替えられます。</div>
          `
          : ""
      }
    </div>
  `;
}

// カルーセルの矢印・ドット・枚数表示を、実際のスクロール位置に同期させる。
function setupMeasurementPhotoCarousels(root) {
  if (!root) return;
  root.querySelectorAll("[data-photo-carousel]").forEach((carousel) => {
    const viewport = carousel.querySelector("[data-carousel-viewport]");
    if (!viewport) return;
    const slides = Array.from(carousel.querySelectorAll("[data-carousel-slide]"));
    if (slides.length < 2) return;
    const prevButton = carousel.querySelector("[data-carousel-prev]");
    const nextButton = carousel.querySelector("[data-carousel-next]");
    const counter = carousel.querySelector("[data-carousel-counter]");
    const dots = Array.from(carousel.querySelectorAll("[data-carousel-dot]"));

    const getCurrentIndex = () => {
      const width = viewport.clientWidth || 1;
      const index = Math.round(viewport.scrollLeft / width);
      return Math.min(Math.max(index, 0), slides.length - 1);
    };

    const syncControls = () => {
      const index = getCurrentIndex();
      if (counter) counter.textContent = `${index + 1} / ${slides.length}`;
      dots.forEach((dot, dotIndex) => {
        dot.classList.toggle("is-active", dotIndex === index);
        dot.setAttribute("aria-selected", dotIndex === index ? "true" : "false");
      });
      if (prevButton) prevButton.disabled = index <= 0;
      if (nextButton) nextButton.disabled = index >= slides.length - 1;
    };

    const scrollToIndex = (index) => {
      const target = Math.min(Math.max(index, 0), slides.length - 1);
      const left = target * viewport.clientWidth;
      try {
        viewport.scrollTo({ left: left, behavior: "smooth" });
      } catch (error) {
        viewport.scrollLeft = left;
      }
      // なめらかスクロールが効かない端末・設定では矢印が無反応に見えるので、
      // 少し待っても動いていなければ確実に移動させる。
      window.setTimeout(() => {
        if (Math.abs(viewport.scrollLeft - left) > 4) viewport.scrollLeft = left;
        syncControls();
      }, 260);
    };

    prevButton?.addEventListener("click", () => scrollToIndex(getCurrentIndex() - 1));
    nextButton?.addEventListener("click", () => scrollToIndex(getCurrentIndex() + 1));
    dots.forEach((dot, index) => {
      dot.addEventListener("click", () => scrollToIndex(index));
    });

    let scrollTimer = 0;
    viewport.addEventListener("scroll", () => {
      window.clearTimeout(scrollTimer);
      scrollTimer = window.setTimeout(syncControls, 80);
    });
    window.addEventListener("resize", syncControls);
    syncControls();
  });
}

function renderTicketStampList(ticketInfo) {
  if (!ticketInfo.length) return "";
  return `
    <div class="ticket-stamp-list">
      ${ticketInfo
        .map(
          (item) => `
            <span class="ticket-stamp">
              <span class="ticket-stamp-label">${escapeHtml(item.label)}</span>
              <span>${escapeHtml(item.value)}</span>
            </span>
          `,
        )
        .join("")}
    </div>
  `;
}

function buildTicketInfoFromValues(ticketPlan, ticketSheetLabel, ticketRoundLabel) {
  return [
    {
      label: "回数券",
      value: normalizeText(ticketPlan),
    },
    {
      label: "何枚目",
      value: normalizeText(ticketSheetLabel),
    },
    {
      label: "何回目",
      value: normalizeText(ticketRoundLabel),
    },
  ].filter((item) => item.value);
}

function getAnswerValueFromQuestionIds(answerMap, questionIds) {
  for (const questionId of questionIds) {
    const value = normalizeText(answerMap.get(questionId)?.value);
    if (value) return value;
  }
  return "";
}

function getResponseTicketInfo(response) {
  const answerMap = new Map((response.answers || []).map((answer) => [answer.questionId, answer]));
  return [
    {
      label: "回数券",
      value: getAnswerValueFromQuestionIds(answerMap, [
        SESSION_TICKET_PLAN_QUESTION_ID,
        LEGACY_TICKET_INFO_QUESTION_IDS.size,
      ]),
    },
    {
      label: "何枚目",
      value: getAnswerValueFromQuestionIds(answerMap, [
        SESSION_TICKET_SHEET_QUESTION_ID,
        LEGACY_TICKET_INFO_QUESTION_IDS.sheet,
      ]),
    },
    {
      label: "何回目",
      value: getAnswerValueFromQuestionIds(answerMap, [
        SESSION_TICKET_ROUND_QUESTION_ID,
        LEGACY_TICKET_INFO_QUESTION_IDS.round,
      ]),
    },
  ].filter((item) => item.value);
}

function parseTicketCount(ticketValue) {
  if (ticketValue.includes("10")) return 10;
  if (ticketValue.includes("6")) return 6;
  const matched = ticketValue.match(/\d+/);
  return matched ? Number(matched[0]) : 0;
}

function parseTicketStep(stepValue) {
  const matched = normalizeText(stepValue).match(/\d+/);
  return matched ? Number(matched[0]) : 0;
}

function parseTicketSheet(sheetValue) {
  const matched = normalizeText(sheetValue).match(/\d+/);
  return matched ? Number(matched[0]) : 0;
}

function getNextTicketSheetLabel(sheetValue) {
  const currentSheet = parseTicketSheet(sheetValue);
  return currentSheet ? `${currentSheet + 1}枚目` : "";
}

function getTicketCardAcquireAvailableAt(profile = appState.customer) {
  const acquiredAtRaw = normalizeText(profile?.lastTicketCardAcquiredAt);
  if (!acquiredAtRaw) return "";
  const acquiredAt = new Date(acquiredAtRaw);
  if (Number.isNaN(acquiredAt.getTime())) return "";
  return new Date(acquiredAt.getTime() + TICKET_CARD_ACQUIRE_COOLDOWN_MS).toISOString();
}

function getTicketCardAcquireCooldownRemainingMs(profile = appState.customer) {
  const availableAt = getTicketCardAcquireAvailableAt(profile);
  if (!availableAt) return 0;
  return Math.max(0, new Date(availableAt).getTime() - Date.now());
}

function buildTicketCardAcquireCooldownMessage(profile = appState.customer) {
  const availableAt = getTicketCardAcquireAvailableAt(profile);
  if (!availableAt) {
    return "スタンプカードの取得は24時間に1回までです。時間をおいてからもう一度お試しください。";
  }
  return `スタンプカードの取得は24時間に1回までです。次は ${formatDate(availableAt)} 以降に取得できます。`;
}

async function acquireNextTicketSheet(ticketPlan) {
  if (appState.ticketAcquirePending) return;
  const nextSheetLabel = getNextTicketSheetLabelForPlan(ticketPlan);
  const nextSheetNumber = parseTicketSheet(nextSheetLabel);
  if (!normalizeText(ticketPlan) || !nextSheetNumber) {
    showToast("新しいスタンプカードを取得できませんでした。");
    return;
  }
  const cooldownRemainingMs = getTicketCardAcquireCooldownRemainingMs();
  if (cooldownRemainingMs > 0) {
    showToast(buildTicketCardAcquireCooldownMessage());
    renderHomeTicketStatus();
    return;
  }
  appState.ticketAcquirePending = true;
  renderHomeTicketStatus();
  try {
    const result = await api.request("/api/public/customer-profile/ticket-card", {
      method: "POST",
      body: {
        customer: appState.customer,
        ticketCard: {
          plan: ticketPlan,
          sheetNumber: nextSheetNumber,
          round: 0,
        },
      },
    });
    setActiveTicketCardOverride(ticketPlan, nextSheetNumber);
    syncCustomerProfileFromServer(result.customerProfile);
    syncActiveTicketCardOverrideFromServer(result.customerProfile);
    showToast(`${ticketPlan} ${nextSheetLabel} を取得しました。`);
  } catch (error) {
    reportClientError("customer.acquireTicketSheet", error, {
      ticketPlan,
      sheetNumber: nextSheetNumber,
    });
    showToast(error.message || "スタンプカードを取得できませんでした。");
  } finally {
    appState.ticketAcquirePending = false;
    renderHomeTicketStatus();
  }
}

function getLatestTicketResponse() {
  return getVisibleHistoryResponses()
    .filter((response) => getResponseTicketInfo(response).length)
    .sort((a, b) => new Date(b.submittedAt) - new Date(a.submittedAt))[0] || null;
}

// 現在の回数券カード。サーバの活性カード（顧客プロフィール）を唯一の正とし、
// 無い場合のみ回答履歴から算出する。管理アプリと必ず一致させるため。
function getActiveTicketCardState() {
  const response = getLatestTicketResponse();
  const serverCard = appState.serverTicketCard;

  let ticketPlan = "";
  let sheetNumber = 0;
  let round = 0;
  if (serverCard && normalizeText(serverCard.plan)) {
    ticketPlan = normalizeText(serverCard.plan);
    sheetNumber = Math.max(1, Math.floor(Number(serverCard.sheetNumber) || 0));
    round = Math.max(0, Math.floor(Number(serverCard.round) || 0));
  } else if (response) {
    const ticketMap = new Map(getResponseTicketInfo(response).map((item) => [item.label, item.value]));
    ticketPlan = normalizeText(ticketMap.get("回数券") || "");
    if (!ticketPlan) return null;
    sheetNumber = parseTicketSheet(ticketMap.get("何枚目") || "") || 1;
    round = parseTicketStep(ticketMap.get("何回目") || "");
  } else {
    return null;
  }

  const ticketCount = parseTicketCount(ticketPlan);
  const responseSheet = response
    ? parseTicketSheet(new Map(getResponseTicketInfo(response).map((item) => [item.label, item.value])).get("何枚目") || "")
    : 0;
  // 計測時アンケートの「回数券終了時」が提出されていれば、最後のスタンプ（6回券=6/10回券=10）まで押す。
  // ただし新規追加した新しい枚のカード（回答より先の枚）には適用しない。
  if (ticketCount && sheetNumber === responseSheet && isTicketCardEndedByMeasureAfter(response)) {
    round = ticketCount;
  }

  const sheetLabel = `${sheetNumber}枚目`;
  return {
    response,
    ticketPlan,
    ticketSheetLabel: sheetLabel,
    currentRound: round,
    ticketCount,
    ticketInfo: buildTicketInfoFromValues(ticketPlan, sheetLabel, `${round}回目`),
    showAcquireButtons: false,
    acquirePlans: [],
    acquireStatusMessage: "",
  };
}

// 計測写真のファイルIDを取り出す。
//
// 記録には `fileId` が入っているが、古い記録は Drive のURLしか持たない。
// **どちらでも拾えるようにする。**拾えなければ空を返す。
function 写真のファイルID(file) {
  return (
    normalizeText(file?.fileId) ||
    extractDriveFileId(
      file?.thumbnailUrl || file?.previewUrl || file?.downloadUrl || file?.url || "",
    )
  );
}

// 写真は **アプリ経由でしか見せない。**
//
// 以前は `drive.google.com/thumbnail?id=…` を直接入れていたが、それには
// Drive 側を「リンクを知っている全員が閲覧可」にする必要があった。
// **URLが一度でも漏れれば、誰でもお客様のお体の写真を見られる。**
//
// いまは印だけを返し、`shared/photo-loader.js` が
// `?action=photoData`（お客様の札が要る）で取ってきて差し替える。
//
// その場で撮った写真（dataUrl）だけは、まだ送っていないので直接見せる。
function 写真の差し込み先(file) {
  const 撮ったばかり = normalizeText(file?.dataUrl);
  if (撮ったばかり) return 撮ったばかり;
  const id = 写真のファイルID(file);
  if (id && window.BijirisPhotoLoader) return window.BijirisPhotoLoader.印を付ける(id);
  // ファイルIDが取れない古い記録。**空にして、壊れた絵を出さない。**
  return "";
}

function getPhotoPreviewSrc(file) {
  return 写真の差し込み先(file);
}

function getBijirisPhotoPreviewSrc(file) {
  return 写真の差し込み先(file);
}

function getPhotoOpenHref(file) {
  const 撮ったばかり = normalizeText(file?.dataUrl);
  if (撮ったばかり) return 撮ったばかり;
  const id = 写真のファイルID(file);
  if (id && window.BijirisPhotoLoader) return window.BijirisPhotoLoader.印を付ける(id);
  return "#";
}

function getPhotoDownloadHref(file) {
  // 保存も同じ扱い。**Drive の直リンクは出さない。**
  return getPhotoOpenHref(file);
}

function getTicketProgressStampDates(ticketPlan, ticketSheetLabel, ticketCount) {
  const normalizedPlan = normalizeText(ticketPlan);
  const normalizedSheet = normalizeText(ticketSheetLabel);
  if (!normalizedPlan || !normalizedSheet || !ticketCount) return new Map();
  const datesByRound = new Map();
  getVisibleHistoryResponses()
    .slice()
    .sort((a, b) => new Date(b.submittedAt) - new Date(a.submittedAt))
    .forEach((response) => {
      const ticketMap = new Map(getResponseTicketInfo(response).map((item) => [item.label, item.value]));
      const responsePlan = normalizeText(ticketMap.get("回数券") || "");
      const responseSheet = normalizeText(ticketMap.get("何枚目") || "");
      const responseRound = parseTicketStep(ticketMap.get("何回目") || "");
      if (responsePlan !== normalizedPlan || responseSheet !== normalizedSheet) return;
      if (!responseRound || responseRound > ticketCount || datesByRound.has(responseRound)) return;
      datesByRound.set(responseRound, response.submittedAt);
    });
  return datesByRound;
}

function renderTicketStampProgress(ticketCount, currentRound, stampDates = new Map(), options = {}) {
  if (!ticketCount) return "";
  const normalizedCount = Math.max(0, Number(ticketCount) || 0);
  const normalizedRound = Math.max(0, Math.min(normalizedCount, Number(currentRound) || 0));
  return `
    <div class="ticket-progress ${options.columns === 3 ? "ticket-progress-3col" : ""}" data-ticket-count="${normalizedCount}">
      ${Array.from({ length: normalizedCount }, (_, index) => {
        const step = index + 1;
        const submittedAt = step <= normalizedRound ? stampDates.get(step) || "" : "";
        const stampDate = formatStampDate(submittedAt);
        const stampDateTitle = submittedAt ? formatDateOnly(submittedAt) : "";
        return `
          <span class="stamp-dot-cell">
            <span
              class="stamp-dot ${step <= normalizedRound ? "active" : ""}"
              aria-label="${escapeHtml(stampDateTitle ? `${step}回目 ${stampDateTitle}` : `${step}回目`)}"
              title="${escapeHtml(stampDateTitle ? `${step}回目 / ${stampDateTitle}` : `${step}回目`)}"
            >
              <span class="stamp-dot-step">${step}</span>
              <span class="stamp-dot-unit">回</span>
              <span class="stamp-dot-date">${stampDate ? escapeHtml(stampDate) : ""}</span>
            </span>
          </span>
        `;
      }).join("")}
    </div>
  `;
}

function normalizeMilestoneRewardConfig(value) {
  const enabled = !(value && value.enabled === false);
  const byThreshold = new Map();
  (Array.isArray(value?.milestones) ? value.milestones : []).forEach((entry) => {
    const threshold = Math.floor(Number(entry?.threshold));
    const reward = normalizeText(entry?.reward);
    const description = normalizeText(entry?.description);
    if (!Number.isFinite(threshold) || threshold <= 0 || !reward) return;
    byThreshold.set(threshold, { threshold, reward, description });
  });
  const milestones = Array.from(byThreshold.values())
    .sort((a, b) => a.threshold - b.threshold)
    .slice(0, 20);
  return { enabled, milestones };
}

// 見た目を確かめるためだけの見本。URL に ?stampPreview=1 を付けたときだけ使う。
// 本番の特典を設定してしまうと、中身が決まる前にお客様へ約束することになるため、
// こちらは端末の中だけで完結させる（サーバーには何も書かない）。
var スタンプ道のりの見本 = {
  enabled: true,
  milestones: [
    { threshold: 1, reward: "見本の特典", description: "これは見本です。実際の特典は管理アプリで設定します。" },
    { threshold: 3, reward: "見本の特典", description: "" },
    { threshold: 5, reward: "見本の特典", description: "" },
    { threshold: 10, reward: "見本の特典", description: "" },
  ],
};

function スタンプ道のりの見本を出すか_() {
  try {
    return new URLSearchParams(location.search).get("stampPreview") === "1";
  } catch {
    return false;
  }
}

function getMilestoneRewardConfig() {
  if (スタンプ道のりの見本を出すか_()) return normalizeMilestoneRewardConfig(スタンプ道のりの見本);
  return normalizeMilestoneRewardConfig(appState.publicInfo?.milestoneRewardConfig);
}

// 完了枚数: 種類(6回券/10回券)を問わず、最終回まで使い切ったカードのユニーク件数。
// 管理者の手動カード設定(activeTicketCard override)は含めず、履歴ベースで算出する。
// 受付で手当てしたぶん。施術後アンケートを出し忘れた回や、
// アプリを始める前に使い切った分はアンケートに現れないので、そこを埋める。
function getTicketStampAdjustment() {
  const n = Math.floor(Number(appState.serverTicketStampAdjustment));
  return isFinite(n) ? n : 0;
}

function getCompletedTicketCardCount() {
  return Math.max(0, countCompletedTicketCardsFromHistory() + getTicketStampAdjustment());
}

// 施術後アンケートの提出から数える（こちらが基本）。
function countCompletedTicketCardsFromHistory() {
  const maxRoundByCard = new Map();
  getVisibleHistoryResponses().forEach((response) => {
    const ticketMap = new Map(getResponseTicketInfo(response).map((item) => [item.label, item.value]));
    const plan = normalizeText(ticketMap.get("回数券") || "");
    const sheet = parseTicketSheet(ticketMap.get("何枚目") || "");
    const round = parseTicketStep(ticketMap.get("何回目") || "");
    if (!plan || sheet <= 0 || round <= 0) return;
    const cardKey = `${plan}|${sheet}`;
    const prev = maxRoundByCard.get(cardKey);
    if (!prev || round > prev.round) {
      maxRoundByCard.set(cardKey, { plan, round });
    }
  });
  let completed = 0;
  maxRoundByCard.forEach((card) => {
    const ticketCount = parseTicketCount(card.plan);
    if (ticketCount > 0 && card.round >= ticketCount) completed += 1;
  });
  return completed;
}

function renderHomeMilestoneReward() {
  if (!homeMilestoneReward) return;
  // 回数券の節目の特典なので、モニターの方のホームには出さない（期間が終われば戻る）
  if (!hasCustomerSession() || appState.historyLoading || appState.historyLoadError || isMonitorHome()) {
    homeMilestoneReward.innerHTML = "";
    return;
  }
  const config = getMilestoneRewardConfig();
  if (!config.enabled) {
    homeMilestoneReward.innerHTML = "";
    return;
  }

  // 見本のときは ?stampCount=3 のように個数も指定できる。進んだ見た目を確かめるため。
  const completedCount = スタンプ道のりの見本を出すか_()
    ? Math.max(0, Math.floor(Number(new URLSearchParams(location.search).get("stampCount")) || 0))
    : getCompletedTicketCardCount();
  const nextMilestone = config.milestones.find((milestone) => completedCount < milestone.threshold) || null;
  // 特典がまだ決まっていなくてもカードは出す。
  // 「たまっていること」自体をお伝えしたいので、特典の設定待ちで
  // カードごと消えてしまうのは困る。区切りは10個を既定にする。
  const goal = config.milestones.length
    ? config.milestones[config.milestones.length - 1].threshold
    : 10;

  // 道は1枚ごとに1区画。節目のところに特典を置く。
  // 数字の一覧より、どこまで来てあと何枚かが一目で分かる方が集めたくなる。
  const rewardByStep = new Map(config.milestones.map((m) => [m.threshold, m]));
  const steps = [];
  for (let step = 1; step <= goal; step += 1) {
    const reached = completedCount >= step;
    const milestone = rewardByStep.get(step) || null;
    const isCurrent = step === completedCount;
    const isNextStep = step === completedCount + 1;
    steps.push(`
      <li class="stamp-road-step ${reached ? "reached" : ""} ${isCurrent ? "current" : ""} ${isNextStep ? "next" : ""} ${milestone ? "has-reward" : ""}">
        <span class="stamp-road-mark" aria-hidden="true">${milestone ? "🎁" : reached ? "●" : ""}</span>
        <span class="stamp-road-num">${step}</span>
        ${/* 狭い画面では特典の名前が2行までに収まらず「…」で切れる。
              長押しや読み上げで全文が伝わるよう、title にも同じ文を入れておく。 */ ""}
        ${milestone ? `<span class="stamp-road-reward" title="${escapeHtml(milestone.reward)}">${escapeHtml(milestone.reward)}</span>` : ""}
      </li>
    `);
  }

  const 残り = nextMilestone ? Math.max(0, nextMilestone.threshold - completedCount) : 0;
  const 案内 = !config.milestones.length
    ? `回数券を1枚使い切るごとに1個たまります。特典はただいま準備中です。`
    : nextMilestone
      ? `あと <b>${残り}枚</b> で「${escapeHtml(nextMilestone.reward)}」`
      : `すべての特典を達成されました。ありがとうございます。`;

  homeMilestoneReward.innerHTML = `
    <article class="ticket-home-card stamp-road-card">
      <div class="ticket-home-head">
        <div>
          <strong>回数券スタンプ</strong>
          <div class="meta">回数券を1枚使い切るごとに1個たまります。</div>
        </div>
        <span class="badge open">${completedCount} / ${goal}</span>
      </div>
      <p class="stamp-road-lead">${案内}</p>
      <ol class="stamp-road" aria-label="スタンプの道のり">
        ${steps.join("")}
      </ol>
      ${
        nextMilestone && nextMilestone.description
          ? `<p class="stamp-road-note">${escapeHtml(nextMilestone.description)}</p>`
          : ""
      }
      ${
        config.milestones.length
          ? `<p class="stamp-road-note">たまった特典は受付でお渡しします。お気軽にお声がけください。</p>`
          : ""
      }
    </article>
  `;
}

function isCampaignStampEnabled() {
  return appState.publicInfo.campaignStampEnabled !== false;
}

// キャンペーンの来店（施術後アンケート＝キャンペーン）を1個ずつ数え、
// 計測時アンケートの「キャンペーン終了時」提出でカードを締めて次のカードへ切り替える。
function computeCampaignCards() {
  const events = getVisibleHistoryResponses()
    .map((response) => {
      const answerMap = new Map((response.answers || []).map((answer) => [answer.questionId, answer]));
      const sessionType = getAnswerValueFromQuestionIds(answerMap, [SESSION_TYPE_QUESTION_ID]);
      const timing = getAnswerValueFromQuestionIds(answerMap, ["q_measure_timing"]);
      if (sessionType === "キャンペーン") return { kind: "visit", at: response.submittedAt };
      if (timing.includes("キャンペーン終了")) return { kind: "close", at: response.submittedAt };
      return null;
    })
    .filter(Boolean)
    .sort((a, b) => new Date(a.at) - new Date(b.at));

  const completed = [];
  let current = [];
  events.forEach((event) => {
    if (event.kind === "visit") {
      current.push(event.at);
    } else if (event.kind === "close") {
      completed.push(current);
      current = [];
    }
  });
  return { completedCount: completed.length, current };
}

// モニターのスタンプカード（院長の依頼 2026-11-16）。モニターアンケートの「施術後」に答えるたびに1つ押す。
// 枠の数は「何回目のビジリスですか」の選択肢の数（院長が管理画面の 特典 で決める）。
// いちばん新しい「開始時」から数える（次のモニターでは新しいカードになる）。
// 枠の数 ＝「何回目のビジリスですか」の選択肢の数
function getMonitorStampTotal() {
  const survey = appState.surveys.find((item) => item.id === MONITOR_SURVEY_ID);
  const roundQuestion = survey?.questions?.find((question) => question.id === MONITOR_ROUND_QUESTION_ID);
  // 選択肢のいちばん大きい「N回目」の N（施術後は2回目からなので、数を数えると1つ少なくなる。院長 2026-12-04）
  const numbers = (roundQuestion?.options || [])
    .map((option) => /^(\d+)回目/.exec(String(option)))
    .filter(Boolean)
    .map((m) => Number(m[1]));
  return numbers.length ? Math.max(...numbers) : 0;
}

function computeMonitorCard() {
  const total = getMonitorStampTotal();
  const events = getVisibleHistoryResponses()
    .filter((response) => response.surveyId === MONITOR_SURVEY_ID)
    .map((response) => {
      const answerMap = new Map((response.answers || []).map((answer) => [answer.questionId, answer]));
      return {
        timing: getAnswerValueFromQuestionIds(answerMap, [MONITOR_TIMING_QUESTION_ID]),
        round: getAnswerValueFromQuestionIds(answerMap, ["q_monitor_session_round"]),
        startFeeling: getAnswerValueFromQuestionIds(answerMap, ["q_monitor_start_feeling"]),
        at: response.submittedAt,
      };
    })
    .sort((a, b) => new Date(a.at) - new Date(b.at));
  let started = false;
  let visits = [];
  let finished = false;
  // 1回目は「開始時」にまとめた（院長 2026-12-04）。体感の入った開始時は1回目のスタンプ。
  // 前の形で「施術後・1回目」も送っている方は、そちらで数えて二重にしない（サーバーの stamp_cards と同じ）
  let startVisit = null;
  let hasFirstSession = false;
  events.forEach((event) => {
    if (event.timing.startsWith("開始時")) {
      // 新しいカードにするのは、前のモニターの「総合」まで終わっているときだけ（院長 2026-12-02）。
      // 1回目のあとに「施術後」→「開始時」の順で答えた方（杠さん）の施術後のスタンプが消えていたため。
      if (finished) {
        visits = [];
        finished = false;
        startVisit = null;
        hasFirstSession = false;
      }
      started = true;
      if (event.startFeeling && startVisit === null) startVisit = event.at;
    } else if (event.timing.startsWith("施術後")) {
      started = true;
      visits.push(event.at);
      if (event.round === "1回目") hasFirstSession = true;
    } else if (event.timing.startsWith("総合")) {
      finished = true;
    }
  });
  if (!started) return null;
  if (startVisit !== null && !hasFirstSession) {
    visits = [...visits, startVisit].sort((a, b) => new Date(a) - new Date(b));
  }
  return { total: Math.max(total, visits.length), visits, finished };
}

// 期間中のモニターの方のホームか。読み込み中・読み込めないときは、ふだんの案内のまま。
function isMonitorHome() {
  return appState.monitorActive && hasCustomerSession() && !appState.historyLoading && !appState.historyLoadError;
}

function renderHomeMonitorCard() {
  // モニターの方は、まだ「開始時」に答えていなくても空のカードを出す（何をすればよいか分かるように）
  const card = computeMonitorCard() || (appState.monitorActive ? { total: getMonitorStampTotal(), visits: [], finished: false } : null);
  if (!card) return "";
  const stampDates = new Map();
  card.visits.forEach((at, index) => stampDates.set(index + 1, at));
  return `
    <article class="ticket-home-card">
      <div class="ticket-home-head">
        <div>
          <strong>モニター</strong>
          <div class="meta">ビジリスのあとにモニターアンケートへ答えると、スタンプが1つ押されます（1回目は「開始時」、2回目からは「施術後」）</div>
        </div>
        <span class="badge open">${escapeHtml(card.finished ? "完了" : `${card.visits.length}回目`)}</span>
      </div>
      <div class="ticket-progress-card">
        <div class="ticket-progress-head">
          <strong>モニターのスタンプカード</strong>
          <span>${card.visits.length}${card.total ? ` / ${card.total}` : "回"}</span>
        </div>
        ${
          card.total
            ? renderTicketStampProgress(card.total, card.visits.length, stampDates)
            : `<div class="meta">これからのモニターです。ビジリスのあとにアンケートに答えるとスタンプがたまります。</div>`
        }
      </div>
    </article>
  `;
}

// 「2026-12-15」→「12月15日」
function formatMonthDay(iso) {
  const m = /^(\d{4})-(\d{2})-(\d{2})/.exec(String(iso || ""));
  return m ? `${Number(m[2])}月${Number(m[3])}日` : "";
}

// モニターを終えた方の回数券の特別料金（院長 2026-12-03）。中身はサーバーが決めた monitorDiscount。
// SNS掲載OK（ご感想・写真の両方）の方は、総合アンケートか回数券の終わりから2週間以内で30%OFF、
// それ以外は10%OFF。お店で回数券をお求めのときに、この画面を見せていただく。
function renderHomeMonitorDiscountCard() {
  const d = appState.monitorDiscount;
  if (!d || !d.state) return "";
  let badge = "10%OFF";
  let lines = ["回数券を10%OFFでお求めいただけます。"];
  if (d.state === "special") {
    badge = "30%OFF";
    lines = [
      `<strong>${escapeHtml(formatMonthDay(d.until))}まで</strong>に回数券をお求めいただくと、30%OFFになります。`,
      "過ぎたあとは10%OFFです。",
    ];
  } else if (d.state === "using") {
    badge = "次回30%OFF";
    lines = ["いまの回数券が終わってから2週間以内にお求めいただくと、次の回数券が30%OFFになります。", "過ぎたあとは10%OFFです。"];
  } else if (d.snsOk) {
    lines.push("回数券が終わってから2週間以内にお求めいただくと、30%OFFになります。");
  }
  return `
    <article class="ticket-home-card">
      <div class="ticket-home-head">
        <div>
          <strong>モニター特典</strong>
          ${lines.map((line) => `<div class="meta">${line}</div>`).join("")}
          <div class="meta">お求めの際は、受付でこの画面をお見せください。</div>
        </div>
        <span class="badge open">${escapeHtml(badge)}</span>
      </div>
    </article>
  `;
}

// 総合アンケートを送った直後の案内。サーバーの判定を待たずに、いま送った答えから出す（同じ決まり）。
function renderMonitorFinalNotice(survey, response) {
  if (!survey || survey.id !== MONITOR_SURVEY_ID || !response) return "";
  const answerMap = new Map((response.answers || []).map((answer) => [answer.questionId, answer]));
  const timing = getAnswerValueFromQuestionIds(answerMap, [MONITOR_TIMING_QUESTION_ID]);
  if (!String(timing || "").startsWith("総合")) return "";
  const ok = (id) => {
    const v = String(getAnswerValueFromQuestionIds(answerMap, [id]) || "");
    return v.toUpperCase().includes("OK") && !v.includes("しないで");
  };
  const snsOk = ok("q_monitor_final_sns") && ok("q_monitor_final_photo_ok");
  const base = response.submittedAt ? new Date(response.submittedAt) : new Date();
  const until = new Date(base.getFullYear(), base.getMonth(), base.getDate() + 14);
  const untilText = `${until.getMonth() + 1}月${until.getDate()}日`;
  const body = snsOk
    ? `<p><strong>${escapeHtml(untilText)}まで</strong>に回数券をお求めいただくと、<strong>30%OFF</strong>の特別料金になります（過ぎたあとは10%OFF）。</p>
       <p class="meta">これからも、回数券が終わってから2週間以内にお求めいただくと30%OFFになります。</p>`
    : `<p>回数券を<strong>10%OFF</strong>の特別料金でお求めいただけます。</p>`;
  return `
    <div class="ticket-home-card" style="margin-top:16px;text-align:left">
      <strong>モニター特典のご案内</strong>
      ${body}
      <p class="meta">ホームにも表示されます。お求めの際は、受付でお見せください。</p>
    </div>
  `;
}

// ===== モニターの募集（院長の依頼 2026-12-03） =====
// 募集期間中はホームに「モニター募集中」のボタン → 説明 → 申し込む（戻るもできる）→ 確かめる → 受け付けました。
// 申し込んだ方は、キャンセルの期限まで「モニターをキャンセル」に変わる（承認のあとでも）。
// **押しただけではモニターにならない**（院が承認してから。割引の対象になるため）。
// 送るのは隠したアンケート「モニターのお申し込み」への回答（新しい通信の口を作らないため。サーバーの monitor_apply）。
const MONITOR_APPLY_SURVEY_ID = "survey_monitor_apply";
const MONITOR_APPLY_QUESTION_ID = "q_monitor_apply_confirm";
const MONITOR_APPLY_MESSAGE_ID = "q_monitor_apply_message";
const MONITOR_APPLY_VALUE = "モニターに申し込みます";
const MONITOR_CANCEL_VALUE = "モニターをキャンセルします";

function formatShortDay(iso) {
  const m = /^(\d{4})-(\d{2})-(\d{2})/.exec(String(iso || ""));
  return m ? `${Number(m[2])}/${Number(m[3])}` : "";
}

function todayIsoLocal() {
  const d = new Date();
  return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}-${String(d.getDate()).padStart(2, "0")}`;
}

function getMonitorRecruitView() {
  const r = appState.monitorRecruit;
  if (!r || !hasCustomerSession() || appState.historyLoading || appState.historyLoadError || appState.monitorActive) {
    return null;
  }
  const cancelNote = r.canCancel && r.cancelUntil ? `キャンセルは${formatMonthDay(r.cancelUntil)}まで、ここからできます。` : "";
  if (r.status === "applied") {
    return { kind: "applied", title: "モニター　お申し込み済み（院で確認中）", sub: cancelNote, action: r.canCancel ? "cancel" : "" };
  }
  if (r.status === "approved" && (!r.monitorStartOn || todayIsoLocal() < r.monitorStartOn)) {
    const start = r.monitorStartOn ? `${formatMonthDay(r.monitorStartOn)}から、アプリがモニターの画面になります。` : "";
    return { kind: "applied", title: "モニター　お申し込み済み（承認されました）", sub: start + cancelNote, action: r.canCancel ? "cancel" : "" };
  }
  if (r.open && (r.status === "" || r.status === "canceled")) {
    return {
      kind: "open",
      // ボタンの文字は院が特典管理で変えられる（院長 2026-12-04）。空なら今までの文字
      title: r.buttonLabel || "モニター募集中",
      sub: r.buttonSub || `募集期間 ${formatShortDay(r.startOn)}〜${formatShortDay(r.endOn)}　タップで内容をご覧いただけます`,
      action: "detail",
    };
  }
  return null;
}

function renderMonitorRecruit() {
  const el = document.querySelector("#homeMonitorRecruit");
  if (!el) return;
  const view = getMonitorRecruitView();
  if (!view) {
    el.innerHTML = "";
    return;
  }
  el.innerHTML = `
    <button id="monitorRecruitButton" class="monitor-recruit-button ${view.kind === "applied" ? "applied" : ""}" type="button" ${view.action ? "" : "disabled"}>
      <strong>${escapeHtml(view.title)}</strong>
      ${view.sub ? `<span>${escapeHtml(view.sub)}</span>` : ""}
      ${view.action === "cancel" ? `<span><u>モニターをキャンセルする</u></span>` : ""}
    </button>
  `;
  const button = document.querySelector("#monitorRecruitButton");
  if (button && view.action) button.addEventListener("click", () => openMonitorRecruitSheet(view.action));
}

// 説明文と画像（院長 2026-12-03）。説明文の中に「[画像1]」と1行で書いた所に画像を出す。
// 書かれなかった画像は、説明文のあとに順に並べる。画像の住所はサーバーが自分の /media/monitor/ に限っている。
function renderMonitorRecruitBody(r) {
  const images = Array.isArray(r.images) ? r.images.filter((u) => /^https:\/\//.test(String(u))) : [];
  const used = new Set();
  const parts = [];
  let text = [];
  const flush = () => {
    const t = text.join("\n").replace(/^\n+|\n+$/g, "");
    if (t) parts.push(`<p class="body">${escapeHtml(t)}</p>`);
    text = [];
  };
  const imageTag = (index) =>
    `<img class="recruit-image" src="${escapeHtml(images[index])}" alt="" loading="lazy" />`;
  String(r.body || "").split("\n").forEach((line) => {
    const m = /^\s*\[画像\s*(\d+)\]\s*$/.exec(line);
    const index = m ? Number(m[1]) - 1 : -1;
    if (m && images[index]) {
      flush();
      parts.push(imageTag(index));
      used.add(index);
    } else {
      text.push(line);
    }
  });
  flush();
  images.forEach((_, index) => {
    if (!used.has(index)) parts.push(imageTag(index));
  });
  return parts.join("");
}

function closeMonitorRecruitSheet() {
  document.querySelector("#monitorRecruitSheet")?.remove();
  document.body.style.overflow = "";
}

function openMonitorRecruitSheet(step, errorText = "") {
  const r = appState.monitorRecruit;
  if (!r) return;
  let sheet = document.querySelector("#monitorRecruitSheet");
  if (!sheet) {
    sheet = document.createElement("div");
    sheet.id = "monitorRecruitSheet";
    sheet.className = "monitor-recruit-sheet";
    sheet.setAttribute("role", "dialog");
    sheet.setAttribute("aria-modal", "true");
    document.body.appendChild(sheet);
    document.body.style.overflow = "hidden";
  }
  const periods = [
    r.startOn && r.endOn ? `募集期間：${formatMonthDay(r.startOn)}〜${formatMonthDay(r.endOn)}` : "",
    r.monitorStartOn && r.monitorEndOn ? `モニター期間：${formatMonthDay(r.monitorStartOn)}〜${formatMonthDay(r.monitorEndOn)}` : "",
    r.cancelUntil ? `キャンセルの期限：${formatMonthDay(r.cancelUntil)}` : "",
  ].filter(Boolean);
  const error = errorText ? `<p class="error">${escapeHtml(errorText)}</p>` : "";
  let html = "";
  if (step === "detail") {
    html = `
      <p class="eyebrow">Monitor</p>
      <h2>${escapeHtml(r.title || "ビジリスのモニター")}</h2>
      <p class="period">${periods.map(escapeHtml).join("<br>")}</p>
      ${renderMonitorRecruitBody(r)}
      <div class="sheet-actions">
        ${r.open ? `<button id="recruitNext" class="primary-button" type="button">モニターに申し込む</button>` : ""}
        <button id="recruitBack" class="secondary-button" type="button">戻る</button>
      </div>`;
  } else if (step === "confirm") {
    html = `
      <h2>お申し込みの確認</h2>
      <p class="body">「${escapeHtml(r.title || "ビジリスのモニター")}」に申し込みます。よろしいですか？</p>
      <label for="recruitMessage" class="period">ご質問・ご連絡など（あれば）</label>
      <textarea id="recruitMessage"></textarea>
      ${error}
      <div class="sheet-actions">
        <button id="recruitSend" class="primary-button" type="button">申し込む</button>
        <button id="recruitBack" class="secondary-button" type="button">戻る</button>
      </div>`;
  } else if (step === "done") {
    html = `
      <h2>お申し込みを受け付けました</h2>
      <p class="body">院で確認したあと、モニター期間になりましたらアプリがモニター専用画面に切り替わります。切り替わったかは、ホームの「更新」でご確認ください。</p>
      <div class="sheet-actions"><button id="recruitClose" class="primary-button" type="button">ホームへ戻る</button></div>`;
  } else if (step === "cancel") {
    html = `
      <h2>モニターのキャンセル</h2>
      <p class="body">「${escapeHtml(r.title || "ビジリスのモニター")}」のお申し込みをキャンセルしますか？${
        r.status === "approved" ? "\n承認済みのお申し込みもキャンセルされ、モニターの画面にはなりません。" : ""
      }</p>
      ${r.cancelUntil ? `<p class="period">キャンセルの期限：${escapeHtml(formatMonthDay(r.cancelUntil))}</p>` : ""}
      ${error}
      <div class="sheet-actions">
        <button id="recruitCancelSend" class="danger-button" type="button">キャンセルする</button>
        <button id="recruitBack" class="secondary-button" type="button">戻る</button>
      </div>`;
  } else if (step === "canceled") {
    html = `
      <h2>キャンセルを受け付けました</h2>
      <p class="body">モニターのお申し込みをキャンセルしました。${r.open ? "募集期間中は、もう一度お申し込みいただけます。" : ""}</p>
      <div class="sheet-actions"><button id="recruitClose" class="primary-button" type="button">ホームへ戻る</button></div>`;
  }
  sheet.innerHTML = `<div class="sheet-inner">${html}</div>`;
  sheet.scrollTop = 0;
  sheet.querySelector("#recruitBack")?.addEventListener("click", () =>
    step === "confirm" ? openMonitorRecruitSheet("detail") : closeMonitorRecruitSheet(),
  );
  sheet.querySelector("#recruitNext")?.addEventListener("click", () => openMonitorRecruitSheet("confirm"));
  sheet.querySelector("#recruitClose")?.addEventListener("click", closeMonitorRecruitSheet);
  sheet.querySelector("#recruitSend")?.addEventListener("click", (event) =>
    void sendMonitorRecruit(event.currentTarget, MONITOR_APPLY_VALUE, sheet.querySelector("#recruitMessage")?.value || ""),
  );
  sheet.querySelector("#recruitCancelSend")?.addEventListener("click", (event) =>
    void sendMonitorRecruit(event.currentTarget, MONITOR_CANCEL_VALUE, ""),
  );
}

async function sendMonitorRecruit(button, value, message) {
  const applying = value === MONITOR_APPLY_VALUE;
  if (button) {
    button.disabled = true;
    button.textContent = "送っています…";
  }
  try {
    await api.request("/api/public/responses", {
      method: "POST",
      body: {
        surveyId: MONITOR_APPLY_SURVEY_ID,
        customer: appState.customer,
        answers: [
          { questionId: MONITOR_APPLY_QUESTION_ID, value },
          { questionId: MONITOR_APPLY_MESSAGE_ID, value: String(message || "").trim() },
        ],
      },
    });
    openMonitorRecruitSheet(applying ? "done" : "canceled");
    // ホームのボタンを新しい状態に（申し込み済み・キャンセル）
    await loadHistory();
  } catch (error) {
    openMonitorRecruitSheet(
      applying ? "confirm" : "cancel",
      error?.message || "送れませんでした。電波のよいところで、もう一度お試しください。",
    );
  }
}

// ═════ キャンペーンのボタン（院長の依頼 2026-12-04。サーバーの campaign_buttons） ═════
// 院が特典管理で文字・色・期間・説明・画像・リンクを決める。出す期間中のものがサーバーから届く。
// 「アプリで申し込みを受け付ける」にしたものは apply があり、モニターと同じく
// 申し込む → 院で承認 → キャンセルの期限まではアプリでキャンセルできる（院長 2026-12-05。サーバーの campaign_apply）。
// 送るのは隠したアンケート「キャンペーンのお申し込み」への回答（新しい通信の口を作らないため）。
const CAMPAIGN_APPLY_SURVEY_ID = "survey_campaign_apply";
const CAMPAIGN_APPLY_ID_QUESTION = "q_campaign_apply_id";
const CAMPAIGN_APPLY_TITLE_QUESTION = "q_campaign_apply_title";
const CAMPAIGN_APPLY_QUESTION_ID = "q_campaign_apply_confirm";
const CAMPAIGN_APPLY_MESSAGE_ID = "q_campaign_apply_message";
const CAMPAIGN_APPLY_VALUE = "キャンペーンに申し込みます";
const CAMPAIGN_CANCEL_VALUE = "キャンペーンをキャンセルします";

function getCampaignButtonView(c) {
  const a = c.apply || null;
  const period = c.showPeriod !== false && c.startOn && c.endOn ? `${formatShortDay(c.startOn)}〜${formatShortDay(c.endOn)}` : "";
  const cancelNote = a && a.canCancel && a.cancelUntil ? `キャンセルは${formatMonthDay(a.cancelUntil)}まで、ここからできます。` : "";
  if (a && a.status === "applied") {
    return { applied: true, title: `${c.label}　お申し込み済み（院で確認中）`, sub: cancelNote };
  }
  if (a && a.status === "approved") {
    return { applied: true, title: `${c.label}　お申し込み済み（承認されました）`, sub: cancelNote };
  }
  return { applied: false, title: c.label || "", sub: [c.sub, period].filter(Boolean).join("　"), more: "タップで内容をご覧いただけます" };
}

function renderCampaignButtons() {
  const el = document.querySelector("#homeCampaignButtons");
  if (!el) return;
  const list = Array.isArray(appState.campaignButtons) ? appState.campaignButtons : [];
  if (!list.length || !hasCustomerSession() || appState.historyLoading || appState.historyLoadError) {
    el.innerHTML = "";
    return;
  }
  const colors = new Set(["sage", "blush", "gold"]);
  el.innerHTML = list
    .map((c, index) => {
      const view = getCampaignButtonView(c);
      return `
        <button class="monitor-recruit-button campaign-button color-${colors.has(c.color) ? c.color : "sage"} ${view.applied ? "applied" : ""}" type="button" data-campaign-index="${index}">
          <strong>${escapeHtml(view.title)}</strong>
          ${view.sub ? `<span>${escapeHtml(view.sub)}</span>` : ""}
          ${view.more ? `<span class="campaign-more">${escapeHtml(view.more)}</span>` : ""}
        </button>`;
    })
    .join("");
  el.querySelectorAll("[data-campaign-index]").forEach((button) =>
    button.addEventListener("click", () => openCampaignSheet(list[Number(button.dataset.campaignIndex)], "detail")),
  );
}

function openCampaignSheet(c, step = "detail", errorText = "") {
  if (!c) return;
  let sheet = document.querySelector("#monitorRecruitSheet");
  if (!sheet) {
    sheet = document.createElement("div");
    sheet.id = "monitorRecruitSheet";
    sheet.className = "monitor-recruit-sheet";
    sheet.setAttribute("role", "dialog");
    sheet.setAttribute("aria-modal", "true");
    document.body.appendChild(sheet);
    document.body.style.overflow = "hidden";
  }
  const a = c.apply || null;
  const name = c.title || c.label || "";
  const error = errorText ? `<p class="error">${escapeHtml(errorText)}</p>` : "";
  let html = "";
  if (step === "detail") {
    const periods = [
      c.startOn && c.endOn ? `${a ? "お申し込みの期間" : "期間"}：${formatMonthDay(c.startOn)}〜${formatMonthDay(c.endOn)}` : "",
      a && a.cancelUntil ? `キャンセルの期限：${formatMonthDay(a.cancelUntil)}` : "",
    ].filter(Boolean);
    const statusText = !a
      ? ""
      : a.status === "applied"
        ? "お申し込み済みです（院で確認しています）。"
        : a.status === "approved"
          ? "お申し込み済みです（承認されました）。"
          : a.status === "declined"
            ? "今回のお申し込みは受付を終えています。くわしくは院へご連絡ください。"
            : "";
    const canApply = a && a.open && (a.status === "" || a.status === "canceled");
    const canCancel = a && a.canCancel && (a.status === "applied" || a.status === "approved");
    const link = /^https:\/\//.test(String(c.linkUrl || ""))
      ? `<a class="${canApply ? "secondary-button" : "primary-button"} campaign-link" href="${escapeHtml(c.linkUrl)}" target="_blank" rel="noopener noreferrer">${escapeHtml(c.linkLabel || "くわしく見る")}</a>`
      : "";
    html = `
      <p class="eyebrow">Campaign</p>
      <h2>${escapeHtml(name)}</h2>
      ${periods.length ? `<p class="period">${periods.map(escapeHtml).join("<br>")}</p>` : ""}
      ${statusText ? `<p class="campaign-status">${escapeHtml(statusText)}</p>` : ""}
      ${renderMonitorRecruitBody(c)}
      <div class="sheet-actions">
        ${canApply ? `<button id="campaignNext" class="primary-button" type="button">申し込む</button>` : ""}
        ${link}
        ${canCancel ? `<button id="campaignCancel" class="secondary-button" type="button">お申し込みをキャンセルする</button>` : ""}
        <button id="campaignBack" class="secondary-button" type="button">戻る</button>
      </div>`;
  } else if (step === "confirm") {
    html = `
      <h2>お申し込みの確認</h2>
      <p class="body">「${escapeHtml(name)}」に申し込みます。よろしいですか？</p>
      <label for="campaignMessage" class="period">ご質問・ご連絡など（あれば）</label>
      <textarea id="campaignMessage"></textarea>
      ${error}
      <div class="sheet-actions">
        <button id="campaignSend" class="primary-button" type="button">申し込む</button>
        <button id="campaignBackDetail" class="secondary-button" type="button">戻る</button>
      </div>`;
  } else if (step === "done") {
    html = `
      <h2>お申し込みを受け付けました</h2>
      <p class="body">院で確認いたします。確認の結果は、ホームのボタンに出ます（ホームの「更新」でご確認ください）。</p>
      <div class="sheet-actions"><button id="campaignClose" class="primary-button" type="button">ホームへ戻る</button></div>`;
  } else if (step === "cancel") {
    html = `
      <h2>お申し込みのキャンセル</h2>
      <p class="body">「${escapeHtml(name)}」のお申し込みをキャンセルしますか？${a && a.status === "approved" ? "\n承認済みのお申し込みもキャンセルされます。" : ""}</p>
      ${a && a.cancelUntil ? `<p class="period">キャンセルの期限：${escapeHtml(formatMonthDay(a.cancelUntil))}</p>` : ""}
      ${error}
      <div class="sheet-actions">
        <button id="campaignCancelSend" class="danger-button" type="button">キャンセルする</button>
        <button id="campaignBackDetail" class="secondary-button" type="button">戻る</button>
      </div>`;
  } else if (step === "canceled") {
    html = `
      <h2>キャンセルを受け付けました</h2>
      <p class="body">「${escapeHtml(name)}」のお申し込みをキャンセルしました。${a && a.open ? "お申し込みの期間中は、もう一度お申し込みいただけます。" : ""}</p>
      <div class="sheet-actions"><button id="campaignClose" class="primary-button" type="button">ホームへ戻る</button></div>`;
  }
  sheet.innerHTML = `<div class="sheet-inner">${html}</div>`;
  sheet.scrollTop = 0;
  sheet.querySelector("#campaignBack")?.addEventListener("click", closeMonitorRecruitSheet);
  sheet.querySelector("#campaignClose")?.addEventListener("click", closeMonitorRecruitSheet);
  sheet.querySelector("#campaignBackDetail")?.addEventListener("click", () => openCampaignSheet(c, "detail"));
  sheet.querySelector("#campaignNext")?.addEventListener("click", () => openCampaignSheet(c, "confirm"));
  sheet.querySelector("#campaignCancel")?.addEventListener("click", () => openCampaignSheet(c, "cancel"));
  sheet.querySelector("#campaignSend")?.addEventListener("click", (event) =>
    void sendCampaignApply(c, event.currentTarget, CAMPAIGN_APPLY_VALUE, sheet.querySelector("#campaignMessage")?.value || ""),
  );
  sheet.querySelector("#campaignCancelSend")?.addEventListener("click", (event) =>
    void sendCampaignApply(c, event.currentTarget, CAMPAIGN_CANCEL_VALUE, ""),
  );
}

async function sendCampaignApply(c, button, value, message) {
  const applying = value === CAMPAIGN_APPLY_VALUE;
  if (button) {
    button.disabled = true;
    button.textContent = "送っています…";
  }
  try {
    await api.request("/api/public/responses", {
      method: "POST",
      body: {
        surveyId: CAMPAIGN_APPLY_SURVEY_ID,
        customer: appState.customer,
        answers: [
          { questionId: CAMPAIGN_APPLY_TITLE_QUESTION, value: c.title || c.label || "" },
          { questionId: CAMPAIGN_APPLY_QUESTION_ID, value },
          { questionId: CAMPAIGN_APPLY_MESSAGE_ID, value: String(message || "").trim() },
          { questionId: CAMPAIGN_APPLY_ID_QUESTION, value: c.id },
        ],
      },
    });
    openCampaignSheet(c, applying ? "done" : "canceled");
    // ホームのボタンを新しい状態に（申し込み済み・キャンセル）
    await loadHistory();
  } catch (error) {
    openCampaignSheet(
      c,
      applying ? "confirm" : "cancel",
      error?.message || "送れませんでした。電波のよいところで、もう一度お試しください。",
    );
  }
}

function renderHomeCampaignStatus() {
  renderMonitorRecruit();
  renderCampaignButtons();
  if (!homeCampaignStatus) return;
  if (!hasCustomerSession() || appState.historyLoading || appState.historyLoadError) {
    homeCampaignStatus.innerHTML = "";
    return;
  }
  const monitorHtml = renderHomeMonitorDiscountCard() + renderHomeMonitorCard();
  if (isMonitorHome()) {
    homeCampaignStatus.innerHTML = monitorHtml;
    return;
  }
  const { completedCount, current } = computeCampaignCards();
  const currentVisits = current.length;
  if (!isCampaignStampEnabled() || (completedCount <= 0 && currentVisits <= 0)) {
    homeCampaignStatus.innerHTML = monitorHtml;
    return;
  }
  const cardNumber = completedCount + 1;
  const stampDates = new Map();
  current.forEach((at, index) => stampDates.set(index + 1, at));
  homeCampaignStatus.innerHTML = `
    <article class="ticket-home-card">
      <div class="ticket-home-head">
        <div>
          <strong>キャンペーン</strong>
          <div class="meta">来店ごとにスタンプがたまります（キャンペーン終了で新しいカードへ）</div>
          <div class="meta">完了したキャンペーン: ${completedCount}回</div>
        </div>
        <span class="badge open">${escapeHtml(`${cardNumber}枚目`)}</span>
      </div>
      <div class="ticket-progress-card">
        <div class="ticket-progress-head">
          <strong>${escapeHtml(`${cardNumber}枚目のキャンペーン`)}</strong>
          <span>${currentVisits}回</span>
        </div>
        ${
          // 回数を決めないので、押した数＋次の来店の空き枠を1つ並べる（院長 2026-11-16）
          // 回数で列の数が変わるとスタンプが重なるので、6回券と同じ3列で増やしていく（院長 2026-11-16）
          renderTicketStampProgress(currentVisits + 1, currentVisits, stampDates, { columns: 3 })
        }
      </div>
    </article>
    ${monitorHtml}
  `;
}

// どなたのスタンプカードなのかを、カードの見出しに出す。
// 端末を共有されている場合に「これは自分の記録か」がすぐ分かるようにする。
function renderHomeTicketOwner() {
  const el = document.querySelector("#homeTicketOwner");
  if (!el) return;
  const name = normalizeText(appState.customer?.name);
  el.textContent = hasCustomerSession() && name
    ? `${name}様のスタンプカードです。`
    : "最新の回答内容から現在の回数券状況を表示します。";
  // 見出しも、モニターの方はモニターのスタンプに
  const 見出し = el.closest(".section-head")?.querySelector("h2");
  if (見出し) 見出し.textContent = isMonitorHome() ? "モニターのスタンプ" : "回数券スタンプ";
}

// 回数券スタンプの集計が終わるまで出すご案内。
//
// 受付での回数券の使用実績をまだ数え切れておらず、画面に出ている枚数・回数が
// 実際と違うことがある。黙っていると「間違っている」と受け取られてしまうので、
// **こちらで調整中であることを先にお伝えする。**
//
// **集計が終わったら false にすること。**出しっぱなしにすると、
// 正しくなったあとも「まだ違うのかもしれない」と思わせてしまう。
// 院長 2026-11-29「お知らせを削除」で false に（5名の回数券を数え直して入れ終え、
// 本番の7名とも使える回数券カードが入っているのを確かめた）。
// false にすると、回数券を選んでカードが無い・使い切った方は、ふだんどおりアンケートの前で止まる。
const 集計中のお知らせを出すか_ = false;

function renderHomeTicketNotice() {
  const 枠 = document.querySelector("#homeTicketNotice");
  if (!枠) return;
  // ログイン前は回数券そのものが出ないので、案内も出さない。
  if (!集計中のお知らせを出すか_ || !hasCustomerSession()) {
    枠.innerHTML = "";
    return;
  }
  枠.innerHTML = `
    <div class="ticket-notice" role="status">
      <strong>回数券スタンプを集計中です</strong>
      <p>
        ただいま回数券スタンプを集計しております。そのため、表示されている枚数・回数が
        実際と異なる場合がございます。<br>
        のちほどこちらで調整し、最新の状態を表示いたしますので、少々お待ちください。
      </p>
    </div>
  `;
}

function renderHomeTicketStatus() {
  renderHomeTicketNotice();
  renderHomeTicketOwner();
  renderHomeMilestoneReward();
  renderHomeCampaignStatus();
  if (!homeTicketStatus) return;
  // 期間中のモニターの方は、回数券のカードを隠す（モニターのカードは renderHomeCampaignStatus が出す）
  if (isMonitorHome()) {
    homeTicketStatus.innerHTML = "";
    return;
  }
  if (!hasCustomerSession()) {
    homeTicketStatus.innerHTML = `<div class="empty">ログインすると回数券スタンプを表示します。</div>`;
    return;
  }
  if (appState.historyLoading) {
    homeTicketStatus.innerHTML = `<div class="empty">回数券スタンプを読み込み中です。</div>`;
    return;
  }
  if (appState.historyLoadError) {
    homeTicketStatus.innerHTML = `<div class="empty">${escapeHtml(appState.historyLoadError)}</div>`;
    return;
  }

  const addCardControl = `
    <div class="ticket-next-sheet-action">
      <div class="meta">新規カードを追加（種類を選ぶと新しいスタンプカードを作成します）</div>
      <div class="action-row">
        <button class="secondary-button" type="button" data-add-ticket-card="6回券">6回券を追加</button>
        <button class="secondary-button" type="button" data-add-ticket-card="10回券">10回券を追加</button>
      </div>
    </div>
  `;

  const activeTicketCard = getActiveTicketCardState();
  if (!activeTicketCard) {
    homeTicketStatus.innerHTML = `
      <article class="ticket-home-card">
        <div class="empty">回数券カードがまだありません。下のボタンから追加してください。</div>
        ${addCardControl}
      </article>
    `;
    attachAddTicketCardHandlers();
    return;
  }

  const stampDates = getTicketProgressStampDates(
    activeTicketCard.ticketPlan,
    activeTicketCard.ticketSheetLabel,
    activeTicketCard.ticketCount,
  );

  homeTicketStatus.innerHTML = `
    <article class="ticket-home-card">
      <div class="ticket-home-head">
        <div>
          <strong>${escapeHtml(getCustomerDisplayName())}</strong>
          <div class="meta">会員番号: ${escapeHtml(getCustomerMemberNumber() || "未発行")}</div>
          ${activeTicketCard.response ? `<div class="meta">最新更新: ${formatDate(activeTicketCard.response.submittedAt)}</div>` : ""}
        </div>
        <span class="badge open">${escapeHtml(`${activeTicketCard.currentRound}回目`)}</span>
      </div>
      ${renderTicketStampList(activeTicketCard.ticketInfo)}
      ${renderTicketExpiry(activeTicketCard)}
      ${
        activeTicketCard.ticketCount
          ? `
            <div class="ticket-progress-card">
              <div class="ticket-progress-head">
                <strong>${escapeHtml(activeTicketCard.ticketSheetLabel || "-")}</strong>
                <span>${activeTicketCard.currentRound} / ${activeTicketCard.ticketCount}</span>
              </div>
              ${renderTicketStampProgress(activeTicketCard.ticketCount, activeTicketCard.currentRound, stampDates)}
            </div>
          `
          : ""
      }
      ${
        // カードの追加は、いつでもできるようにする。
        // 以前は「スタンプが全て埋まるまで」出さなかったが、受付で新しい回数券を
        // お買い上げになった時点で切り替えたい場面があり、お客様が進めなくなっていた。
        // ただ、うっかり押すと今の枚が締まってしまうので、埋まる前は折りたたんでおく。
        (activeTicketCard.ticketCount && activeTicketCard.currentRound >= activeTicketCard.ticketCount) ||
        isTicketCardExpired(activeTicketCard)
          ? addCardControl
          : `
            <details class="ticket-next-sheet-more">
              <summary>新しい回数券に切り替える</summary>
              <div class="meta">いまの${escapeHtml(activeTicketCard.ticketSheetLabel || "カード")}は ${activeTicketCard.currentRound} / ${activeTicketCard.ticketCount} です。新しい回数券をお求めになったときにお使いください。</div>
              ${addCardControl}
            </details>
          `
      }
    </article>
  `;

  attachAddTicketCardHandlers();
}

function attachAddTicketCardHandlers() {
  if (!homeTicketStatus) return;
  homeTicketStatus.querySelectorAll("[data-add-ticket-card]").forEach((button) => {
    button.addEventListener("click", () => {
      void addNewTicketCard(button.dataset.addTicketCard || "");
    });
  });
}

// 新規カードを追加（サーバの顧客プロフィールにも保存 → 管理アプリでも同じカードが見える）。
async function addNewTicketCard(plan) {
  const normalizedPlan = normalizeText(plan);
  if (normalizedPlan !== "6回券" && normalizedPlan !== "10回券") return;
  const current = getActiveTicketCardState();
  const currentSheet = current ? parseTicketSheet(current.ticketSheetLabel) : 0;
  const nextSheetNumber = (currentSheet || 0) + 1;
  try {
    const result = await api.request("/api/public/customer-profile/ticket-card", {
      method: "POST",
      body: {
        customer: appState.customer,
        ticketCard: { plan: normalizedPlan, sheetNumber: nextSheetNumber, round: 0 },
      },
    });
    syncCustomerProfileFromServer(result.customerProfile);
    appState.serverTicketCard = normalizeServerCustomerProfile(result.customerProfile).activeTicketCard || {
      plan: normalizedPlan,
      sheetNumber: nextSheetNumber,
      round: 0,
    };
    clearActiveTicketCardOverride();
    showToast(`${normalizedPlan}の新しいカードを追加しました。お支払いは受付でお願いします。`);
  } catch (error) {
    reportClientError("customer.addTicketCard", error, { plan: normalizedPlan, sheetNumber: nextSheetNumber });
    showToast(error.message || "カードを追加できませんでした。");
  }
  renderHomeTicketStatus();
  renderAnswerPanel();
}

function renderResponseTicketInfo(response) {
  const ticketInfo = getResponseTicketInfo(response);
  if (!ticketInfo.length) return "";
  return `
    <article class="ticket-info-card">
      <strong>回答者情報</strong>
      ${renderTicketStampList(ticketInfo)}
    </article>
  `;
}

// 以前の Google フォームの回答（院長の依頼 2026-12-07）。そのアンケートはもう公開していないが、
// 「履歴」には見るだけで出す。**ここ（履歴の画面）だけ**で足す。スタンプや回数の数え方は今の回答だけのまま
const PAST_FORM_SURVEY_PREFIX = "survey_gform_";

function isPastFormResponse(response) {
  return normalizeText(response?.surveyId).startsWith(PAST_FORM_SURVEY_PREFIX);
}

// 以前の Google フォームの回答の見出し。「ビジリス〜（Googleフォーム）」ではなく、
// 今のアンケートと同じ呼び方にする（院長 2026-12-08）
const PAST_FORM_TITLES = {
  survey_gform_session: "施術後アンケート",
  survey_gform_ticket_end: "回数券終了アンケート",
  survey_gform_monitor_end: "モニター終了アンケート",
};

function pastFormTitle(response) {
  const named = PAST_FORM_TITLES[normalizeText(response?.surveyId)];
  if (named) return named;
  return (
    normalizeText(response?.surveyTitle)
      .replace(/[（(]\s*Google\s*フォーム\s*[）)]\s*$/i, "")
      .replace(/^ビジリス\s*/, "")
      .trim() || "アンケート"
  );
}

function groupHistoryBySurvey() {
  const groups = new Map();
  const visible = getVisibleHistoryResponses();
  const pastForms = appState.history.filter((response) => isPastFormResponse(response) && !visible.includes(response));
  visible
    .concat(pastForms)
    .slice()
    .sort((a, b) => new Date(b.submittedAt) - new Date(a.submittedAt))
    .forEach((response) => {
      const key = normalizeText(response.surveyId || response.surveyTitle || response.id);
      const current = groups.get(key) || {
        surveyId: response.surveyId || key,
        surveyTitle: isPastFormResponse(response) ? pastFormTitle(response) : response.surveyTitle || "アンケート",
        latestAt: response.submittedAt,
        responses: [],
      };
      current.responses.push(response);
      if (new Date(response.submittedAt) > new Date(current.latestAt)) {
        current.latestAt = response.submittedAt;
      }
      groups.set(key, current);
    });
  return Array.from(groups.values()).sort((a, b) => new Date(b.latestAt) - new Date(a.latestAt));
}

function renderHistorySurveyGroups(groups) {
  historyList.innerHTML = `
    ${renderPendingNotice()}
    <div class="history-group-list">
      ${groups
        .map(
          (group) => `
            <button class="history-card history-nav-card" type="button" data-history-survey="${escapeHtml(group.surveyId)}">
              <strong>${escapeHtml(group.surveyTitle)}</strong>
              ${isPastFormResponse(group.responses[0]) ? `<div class="meta">以前の回答です（見るだけ）</div>` : ""}
              <div class="meta">回答数: ${group.responses.length}件</div>
              <div class="meta">最新回答: ${formatDate(group.latestAt)}</div>
            </button>
          `,
        )
        .join("")}
    </div>
  `;

  historyList.querySelectorAll("[data-history-survey]").forEach((button) => {
    button.addEventListener("click", () => {
      appState.historySurveyId = button.dataset.historySurvey || "";
      appState.historyResponseId = "";
      renderHistory();
    });
  });
}

function renderHistoryResponseList(group) {
  historyList.innerHTML = `
    ${renderPendingNotice()}
    <div class="section-head">
      <div>
        <strong>${escapeHtml(group.surveyTitle)}</strong>
        <div class="meta">最新順で表示しています。</div>
      </div>
      <button class="ghost-button" type="button" data-history-back="groups">戻る</button>
    </div>
    <div class="history-group-list">
      ${group.responses
        .slice()
        .sort((a, b) => new Date(b.submittedAt) - new Date(a.submittedAt))
        .map((response) => {
          const ticketInfo = getResponseTicketInfo(response);
          return `
            <button class="history-card history-nav-card" type="button" data-history-response="${escapeHtml(response.id)}">
              <div class="meta">${formatDate(response.submittedAt)}</div>
              ${
                ticketInfo.length
                  ? `
                    ${renderTicketStampList(ticketInfo)}
                  `
                  : `<div class="meta">この回答に回数券情報はありません。</div>`
              }
            </button>
          `;
        })
        .join("")}
    </div>
  `;

  historyList.querySelector('[data-history-back="groups"]')?.addEventListener("click", () => {
    appState.historySurveyId = "";
    appState.historyResponseId = "";
    renderHistory();
  });
  historyList.querySelectorAll("[data-history-response]").forEach((button) => {
    button.addEventListener("click", () => {
      appState.historyResponseId = button.dataset.historyResponse || "";
      renderHistory();
    });
  });
}

function renderHistoryDetail(group, response) {
  historyList.innerHTML = `
    ${renderPendingNotice()}
    <div class="section-head">
      <div>
        <strong>${escapeHtml(group.surveyTitle)}</strong>
        <div class="meta">${formatDate(response.submittedAt)}</div>
      </div>
      <button class="ghost-button" type="button" data-history-back="responses">戻る</button>
    </div>
    <article class="history-card">
      ${renderResponseTicketInfo(response)}
      ${response.answers
        // 以前の Google フォームの回答は、答えていない質問を出さない（「回数券と答えた方へ」など、人によって空の欄が多い）
        .filter((answer) => !isPastFormResponse(response) || normalizeText(Array.isArray(answer?.value) ? answer.value.join("") : answer?.value) || (Array.isArray(answer?.files) && answer.files.length))
        .map(
          (answer) => `
            <div class="history-answer">
              <strong>${escapeHtml(answer.label)}</strong><br />
              ${renderAnswerValue(answer)}
            </div>
          `,
        )
        .join("")}
      ${
        isPastFormResponse(response)
          ? `<div class="meta">以前の Google フォームの回答です。見るだけで、直すことはできません。</div>`
          : canEditResponse(response)
          ? `
            <div class="action-row">
              <div class="meta">回答後24時間以内は修正できます。</div>
              <button class="secondary-button" type="button" data-edit-response="${escapeHtml(response.id)}">修正する</button>
            </div>
          `
          : `<div class="meta">修正可能期間を過ぎています。</div>`
      }
    </article>
  `;

  historyList.querySelector('[data-history-back="responses"]')?.addEventListener("click", () => {
    appState.historyResponseId = "";
    renderHistory();
  });
  historyList.querySelectorAll("[data-edit-response]").forEach((button) => {
    button.addEventListener("click", () => startResponseEdit(button.dataset.editResponse));
  });
}

function renderHistory() {
  if (!appState.history.length) {
    historyList.innerHTML = `<div class="empty">まだ回答履歴はありません。</div>`;
    return;
  }
  const groups = groupHistoryBySurvey();
  if (!groups.some((group) => group.surveyId === appState.historySurveyId)) {
    appState.historySurveyId = "";
    appState.historyResponseId = "";
  }

  if (!appState.historySurveyId) {
    renderHistorySurveyGroups(groups);
    attachCommonButtons();
    return;
  }

  const group = groups.find((item) => item.surveyId === appState.historySurveyId);
  if (!group) {
    appState.historySurveyId = "";
    appState.historyResponseId = "";
    renderHistorySurveyGroups(groups);
    attachCommonButtons();
    return;
  }

  if (!group.responses.some((response) => response.id === appState.historyResponseId)) {
    appState.historyResponseId = "";
  }

  if (!appState.historyResponseId) {
    renderHistoryResponseList(group);
    attachCommonButtons();
    return;
  }

  const response = group.responses.find((item) => item.id === appState.historyResponseId);
  if (!response) {
    appState.historyResponseId = "";
    renderHistoryResponseList(group);
    attachCommonButtons();
    return;
  }

  renderHistoryDetail(group, response);
  attachCommonButtons();
}

function getCustomerMeasurements() {
  return appState.measurements
    .filter((measurement) => {
      if (!measurement.customerName) return true;
      return measurement.customerName === appState.customer.name;
    })
    .sort((a, b) => {
      const measuredDiff = new Date(b.measuredAt) - new Date(a.measuredAt);
      if (measuredDiff !== 0) return measuredDiff;
      return new Date(b.updatedAt || b.createdAt || 0) - new Date(a.updatedAt || a.createdAt || 0);
    });
}

function filterMeasurementsByPeriod(measurements, period) {
  if (!Array.isArray(measurements) || !measurements.length || period === "all") return measurements.slice();
  const latest = measurements
    .map((measurement) => new Date(measurement.measuredAt))
    .filter((date) => Number.isFinite(date.getTime()))
    .sort((a, b) => b - a)[0];
  if (!latest) return measurements.slice();
  const threshold = new Date(latest);
  if (period === "1m") threshold.setMonth(threshold.getMonth() - 1);
  else if (period === "6m") threshold.setMonth(threshold.getMonth() - 6);
  else if (period === "1y") threshold.setFullYear(threshold.getFullYear() - 1);
  return measurements.filter((measurement) => new Date(measurement.measuredAt) >= threshold);
}

function buildMeasurementHistoryRows(measurements) {
  const chronological = measurements
    .slice()
    .sort((a, b) => {
      const measuredDiff = new Date(a.measuredAt) - new Date(b.measuredAt);
      if (measuredDiff !== 0) return measuredDiff;
      return new Date(a.createdAt || 0) - new Date(b.createdAt || 0);
    });
  const first = chronological[0] || null;
  const rowsById = new Map();
  chronological.forEach((measurement, index) => {
    const previous = index > 0 ? chronological[index - 1] : null;
    const metrics = {};
    MEASUREMENT_METRICS.forEach((metric) => {
      const value = normalizeMeasurementValue(measurement[metric.key]);
      const previousValue = normalizeMeasurementValue(previous?.[metric.key]);
      const firstValue = normalizeMeasurementValue(first?.[metric.key]);
      metrics[metric.key] = {
        value,
        previousDelta:
          value === "" || previousValue === "" ? "" : roundMeasurementDelta(value - previousValue),
        firstDelta: value === "" || firstValue === "" ? "" : roundMeasurementDelta(value - firstValue),
      };
    });
    const thighRight = normalizeMeasurementValue(measurement.thighRight);
    const thighLeft = normalizeMeasurementValue(measurement.thighLeft);
    rowsById.set(measurement.id, {
      ...measurement,
      metrics,
      leftRightGap:
        thighRight === "" || thighLeft === "" ? "" : roundMeasurementDelta(Math.abs(thighRight - thighLeft)),
    });
  });
  return measurements.map((measurement) => rowsById.get(measurement.id)).filter(Boolean);
}

function isMeasurementPhotoAnswer(answer, response) {
  const questionId = normalizeText(answer?.questionId);
  const label = normalizeText(answer?.label);
  if (!Array.isArray(answer?.files) || !answer.files.length) return false;
  if (
    SESSION_MONITOR_PHOTOS_QUESTION_IDS.includes(questionId) ||
    SESSION_TICKET_END_PHOTOS_QUESTION_IDS.includes(questionId)
  ) {
    return true;
  }
  if (
    [
      LEGACY_SESSION_MONITOR_PHOTOS_QUESTION_ID,
      LEGACY_SESSION_TICKET_END_PHOTOS_QUESTION_ID,
      "q_bijiris_session_ticket_photos",
      "q_ticket_end_photo_last",
    ].includes(questionId)
  ) {
    return true;
  }
  if (response?.surveyId === TICKET_END_SURVEY_ID && questionId === "q_ticket_end_photo_last") {
    return true;
  }
  return /(モニター|計測写真|回数券終了時)/.test(label);
}

function getMeasurementPhotoGroupKind(answer) {
  const questionId = normalizeText(answer?.questionId);
  const label = normalizeText(answer?.label);
  if (
    SESSION_MONITOR_PHOTOS_QUESTION_IDS.includes(questionId) ||
    questionId === LEGACY_SESSION_MONITOR_PHOTOS_QUESTION_ID ||
    label.includes("モニター")
  ) {
    return "monitor";
  }
  return "measurement";
}

function normalizeMeasurementPhotoStageLabel(label) {
  const normalized = normalizeText(label);
  if (!normalized) return "計測写真";
  if (normalized.includes("モニター")) return "モニター時写真";
  if (normalized.includes("回数券終了")) return "回数券終了時";
  const measuredMatch = normalized.match(/計測写真[（(]?(.+?)[）)]?$/);
  if (measuredMatch?.[1]) {
    const detail = measuredMatch[1].replace(/^[（(]|[）)]$/g, "").trim();
    return detail ? `計測写真(${detail})` : normalized;
  }
  const stripped = normalized.replace(/写真\s*\d*枚?/g, "").replace(/\s+/g, " ").trim();
  return stripped || normalized;
}

// サーバーが渡す計測写真（計測日ごと）から一覧を作る（院長 2026-12-07）。
// 管理画面の顧客の「計測写真」と同じもの（Google フォームで送った写真・受付で撮った写真も入り、二重は除いてある）
function shortMeasurementPhotoTiming(timing) {
  const parts = normalizeText(timing).split("・").map((part) => part.trim()).filter(Boolean);
  // アンケートの名前（「〜アンケート（1回目の写真）」など）ではない方を選ぶ
  const plain = parts.find((part) => !/アンケート/.test(part));
  if (plain) return plain;
  if (!parts.length) return "";
  // アンケート名しか無いときは、かっこ書きを外して「〜アンケート」→「〜時」に
  return parts[0].replace(/[（(].*?[）)]/g, "").replace(/アンケート$/, "時").trim();
}

function formatPhotoDaySlash(date) {
  const m = normalizeText(date).match(/^(\d{4})-(\d{2})-(\d{2})/);
  return m ? `${m[1]}/${m[2]}/${m[3]}` : "";
}

function buildMeasurementPhotoGroupsFromServer(days) {
  return days
    .filter((day) => Array.isArray(day?.files) && day.files.length)
    .map((day, index) => {
      const timing = normalizeText(day.timing);
      return {
        id: `day:${normalizeText(day.date) || index}`,
        response: null,
        questionId: "",
        label: "計測写真",
        files: day.files.filter((file) => normalizeText(file?.fileId)),
        kind: /モニター/.test(timing) ? "monitor" : "measurement",
        // 見出しは「回数券終了時　2026/12/08」の形（院長 2026-12-08）。
        // サーバーの timing は「回数券終了アンケート（1回目の写真）・回数券終了時」のように
        // アンケート名とつながって長くなるので、時期の言葉だけを取り出す
        stageLabel: [shortMeasurementPhotoTiming(timing), formatPhotoDaySlash(day.date)].filter(Boolean).join("　") || "計測写真",
        // 日付だけなので、その日の正午にしておく（時差で前の日に見えないように）
        submittedAt: normalizeText(day.date) ? `${normalizeText(day.date)}T12:00:00+09:00` : "",
        ticketInfo: [],
        dateOnly: true,
      };
    });
}

function buildMeasurementPhotoGroups() {
  if (Array.isArray(appState.measurementPhotoDays)) {
    return buildMeasurementPhotoGroupsFromServer(appState.measurementPhotoDays);
  }
  const responses = getVisibleHistoryResponses()
    .map((response, originalIndex) => ({ response, originalIndex }))
    .sort((a, b) => {
      const submittedDiff = new Date(a.response?.submittedAt) - new Date(b.response?.submittedAt);
      if (submittedDiff !== 0) return submittedDiff;
      const createdDiff = new Date(a.response?.createdAt || 0) - new Date(b.response?.createdAt || 0);
      if (createdDiff !== 0) return createdDiff;
      return a.originalIndex - b.originalIndex;
    });
  const groups = [];
  let trialCount = 0;
  let singleCount = 0;

  responses.forEach(({ response }, responseIndex) => {
    const answerMap = new Map((response.answers || []).map((answer) => [normalizeText(answer.questionId), answer]));
    const ticketMap = new Map(getResponseTicketInfo(response).map((item) => [item.label, item.value]));
    const sessionType = normalizeText(answerMap.get(SESSION_TYPE_QUESTION_ID)?.value);

    (response.answers || []).forEach((answer, answerIndex) => {
      if (!isMeasurementPhotoAnswer(answer, response)) return;
      const files = Array.isArray(answer.files) ? answer.files.filter(Boolean) : [];
      if (!files.length) return;

      const questionId = normalizeText(answer.questionId);
      const kind = getMeasurementPhotoGroupKind(answer);
      const ticketSheetLabel = normalizeText(ticketMap.get("何枚目") || "");
      let stageLabel = "";
      if (kind === "monitor") {
        stageLabel = "モニター時写真";
      } else if (ticketSheetLabel) {
        stageLabel = `回数券${ticketSheetLabel}終了時`;
      } else if (sessionType === "トライアル") {
        trialCount += 1;
        stageLabel = `トライアル${trialCount}回目`;
      } else if (sessionType === "単発") {
        singleCount += 1;
        stageLabel = `単発${singleCount}回目`;
      } else if (sessionType === "初回お試し") {
        stageLabel = "初回お試し";
      } else {
        stageLabel = normalizeMeasurementPhotoStageLabel(answer.label);
      }

      groups.push({
        id: `${normalizeText(response.id) || `response_${responseIndex}`}:${questionId || `photo_${answerIndex}`}`,
        response,
        questionId,
        label: normalizeText(answer.label) || "写真",
        files,
        kind,
        stageLabel,
        submittedAt: normalizeText(response.submittedAt),
        ticketInfo: getResponseTicketInfo(response),
      });
    });
  });

  return groups;
}

function getMeasurementPhotoCurrentLabel(group) {
  const count = Array.isArray(group?.files) ? group.files.length : 0;
  return count > 0 ? `計測写真${count}枚` : "計測写真";
}

function buildMeasurementPhotoTimelineEntries(photoGroups) {
  // 番号は古い方から #1, #2…（何回目の写真か分かるように）。並びは新しいものを上に（院長 2026-12-08）
  return photoGroups
    .map((group, index) => ({
      id: group.id,
      group,
      orderLabel: `${index + 1}`,
      submittedAt: group.submittedAt,
      title: group.stageLabel,
      photoLabel: getMeasurementPhotoCurrentLabel(group),
    }))
    .reverse();
}

function renderMeasurementSummaryCards(measurements) {
  if (!measurements.length) {
    return `<div class="empty">まだ計測記録はありません。</div>`;
  }
  const latest = measurements[0];
  const first = measurements[measurements.length - 1];
  const thighGap =
    latest.thighRight !== "" && latest.thighLeft !== ""
      ? roundMeasurementDelta(Math.abs(latest.thighRight - latest.thighLeft))
      : "";
  return `
    <div class="measurement-summary-grid">
      <article class="measurement-summary-card">
        <div class="measurement-summary-label">最新測定日</div>
        <strong>${escapeHtml(formatDateOnly(latest.measuredAt))}</strong>
        <div class="meta">履歴 ${measurements.length}件</div>
      </article>
      <article class="measurement-summary-card">
        <div class="measurement-summary-label">最新 WHR</div>
        <strong>${escapeHtml(formatWhr(latest.whr))}</strong>
        <div class="meta">初回 ${escapeHtml(formatWhr(first.whr))}</div>
      </article>
      <article class="measurement-summary-card">
        <div class="measurement-summary-label">太もも左右差</div>
        <strong>${thighGap === "" ? "-" : `${escapeHtml(thighGap.toFixed(1))}cm`}</strong>
        <div class="meta">左右のバランス確認用</div>
      </article>
      ${MEASUREMENT_METRICS.map((metric) => {
        const latestValue = latest[metric.key];
        const firstValue = first[metric.key];
        const firstDelta =
          normalizeMeasurementValue(latestValue) === "" || normalizeMeasurementValue(firstValue) === ""
            ? ""
            : roundMeasurementDelta(normalizeMeasurementValue(latestValue) - normalizeMeasurementValue(firstValue));
        return `
          <article class="measurement-summary-card">
            <div class="measurement-summary-label">${escapeHtml(metric.label)}</div>
            <strong>${escapeHtml(formatMeasurementValue(latestValue))}</strong>
            <div class="meta">初回比 ${formatMeasurementDelta(firstDelta)}</div>
          </article>
        `;
      }).join("")}
    </div>
  `;
}

function renderMeasurementLineChart(title, measurements, metrics, options = {}) {
  const visibleMetrics = metrics.filter((metric) => appState.measurementMetricVisibility[metric.key] !== false);
  if (!measurements.length) {
    return `<div class="empty">まだグラフを表示できる計測記録がありません。</div>`;
  }
  if (!visibleMetrics.length) {
    return `<div class="empty">表示する項目を選択してください。</div>`;
  }

  const chronological = measurements
    .slice()
    .sort((a, b) => new Date(a.measuredAt) - new Date(b.measuredAt));
  const values = [];
  chronological.forEach((measurement) => {
    visibleMetrics.forEach((metric) => {
      const value = normalizeMeasurementValue(measurement[metric.key]);
      if (value !== "") values.push(Number(value));
    });
  });
  if (!values.length) {
    return `<div class="empty">表示できる数値がありません。</div>`;
  }

  const chartWidth = 720;
  const chartHeight = options.compact ? 220 : 280;
  const padding = { top: 20, right: 20, bottom: 44, left: 52 };
  const plotWidth = chartWidth - padding.left - padding.right;
  const plotHeight = chartHeight - padding.top - padding.bottom;
  const minValue = Math.min(...values);
  const maxValue = Math.max(...values);
  const pad = Math.max((maxValue - minValue) * 0.15, options.pad || 1);
  const domainMin = Math.max(0, Math.floor((minValue - pad) * 10) / 10);
  const domainMax = Math.ceil((maxValue + pad) * 10) / 10;
  const domainRange = domainMax - domainMin || 1;
  const xForIndex = (index) =>
    chronological.length === 1
      ? padding.left + plotWidth / 2
      : padding.left + (plotWidth * index) / (chronological.length - 1);
  const yForValue = (value) => padding.top + ((domainMax - value) / domainRange) * plotHeight;

  const grid = Array.from({ length: 5 }, (_, index) => {
    const value = domainMin + (domainRange * index) / 4;
    const y = yForValue(value);
    return `
      <g>
        <line x1="${padding.left}" y1="${y}" x2="${chartWidth - padding.right}" y2="${y}" class="measurement-grid-line" />
        <text x="${padding.left - 8}" y="${y + 4}" text-anchor="end" class="measurement-axis-label">
          ${escapeHtml(options.valueFormatter ? options.valueFormatter(value) : value.toFixed(1))}
        </text>
      </g>
    `;
  }).join("");

  const series = visibleMetrics
    .map((metric) => {
      const points = chronological
        .map((measurement, index) => {
          const value = normalizeMeasurementValue(measurement[metric.key]);
          if (value === "") return "";
          return `${xForIndex(index)},${yForValue(value)}`;
        })
        .filter(Boolean);
      if (!points.length) return "";
      const markers = chronological
        .map((measurement, index) => {
          const value = normalizeMeasurementValue(measurement[metric.key]);
          if (value === "") return "";
          return `
            <circle cx="${xForIndex(index)}" cy="${yForValue(value)}" r="4" fill="${metric.color}">
              <title>${escapeHtml(metric.label)} ${escapeHtml(formatDateOnly(measurement.measuredAt))}: ${escapeHtml(options.valueFormatter ? options.valueFormatter(value) : `${Number(value).toFixed(1)}${options.unit || ""}`)}</title>
            </circle>
          `;
        })
        .join("");
      return `
        <g>
          <polyline
            fill="none"
            stroke="${metric.color}"
            stroke-width="3"
            stroke-linecap="round"
            stroke-linejoin="round"
            points="${points.join(" ")}"
          />
          ${markers}
        </g>
      `;
    })
    .join("");

  const xLabels = chronological
    .map((measurement, index) => `
      <text x="${xForIndex(index)}" y="${chartHeight - 14}" text-anchor="middle" class="measurement-axis-label">
        ${escapeHtml(formatDateOnly(measurement.measuredAt).slice(5))}
      </text>
    `)
    .join("");

  return `
    <div class="measurement-legend">
      ${visibleMetrics
        .map((metric) => `
          <span class="measurement-legend-item">
            <span class="measurement-legend-dot" style="background:${metric.color}"></span>
            ${escapeHtml(metric.label)}
          </span>
        `)
        .join("")}
    </div>
    <div class="measurement-chart-shell">
      <svg class="measurement-chart" viewBox="0 0 ${chartWidth} ${chartHeight}" role="img" aria-label="${escapeHtml(title)}">
        ${grid}
        ${series}
        ${xLabels}
      </svg>
    </div>
  `;
}

function renderMeasurementHistoryList(measurements) {
  const rows = buildMeasurementHistoryRows(measurements);
  if (!rows.length) {
    return `<div class="empty">まだ計測履歴はありません。</div>`;
  }
  return `
    <div class="measurement-history-table-wrap">
      <table class="measurement-history-table">
        <thead>
          <tr>
            <th>測定日</th>
            <th>WHR</th>
            <th>左右差</th>
            ${MEASUREMENT_METRICS.map((metric) => `<th>${escapeHtml(metric.label)}</th>`).join("")}
          </tr>
        </thead>
        <tbody>
          ${rows
            .map((row) => `
              <tr>
                <td class="measurement-date-cell">
                  <strong>${escapeHtml(formatDateOnly(row.measuredAt))}</strong>
                </td>
                <td>
                  <div class="measurement-table-main">${escapeHtml(formatWhr(row.whr))}</div>
                </td>
                <td>
                  <div class="measurement-table-main">
                    ${row.leftRightGap === "" ? "-" : `${escapeHtml(row.leftRightGap.toFixed(1))}cm`}
                  </div>
                </td>
                ${MEASUREMENT_METRICS.map((metric) => {
                  const metricRow = row.metrics[metric.key];
                  return `
                    <td>
                      <div class="measurement-table-main">
                        ${escapeHtml(formatMeasurementValue(metricRow.value))}
                      </div>
                      <div class="measurement-table-sub">前回 ${formatMeasurementDelta(metricRow.previousDelta)}</div>
                      <div class="measurement-table-sub">初回 ${formatMeasurementDelta(metricRow.firstDelta)}</div>
                    </td>
                  `;
                }).join("")}
              </tr>
            `)
            .join("")}
        </tbody>
      </table>
    </div>
  `;
}

function renderMeasurementPhotoTimeline(entries) {
  if (!entries.length) {
    return `<div class="empty">まだ表示できる計測写真はありません。</div>`;
  }
  if (
    appState.selectedMeasurementPhotoComparisonId &&
    !entries.some((entry) => entry.id === appState.selectedMeasurementPhotoComparisonId)
  ) {
    appState.selectedMeasurementPhotoComparisonId = "";
  }

  return `
    <div class="measurement-photo-entry-list">
      ${entries
        .map(
          (entry) => `
            <article class="measurement-photo-entry">
              <button
                class="measurement-photo-entry-button ${entry.id === appState.selectedMeasurementPhotoComparisonId ? "is-active" : ""}"
                type="button"
                data-measurement-photo-entry="${escapeHtml(entry.id)}"
              >
                <div class="measurement-photo-entry-order">#${escapeHtml(entry.orderLabel)}</div>
                <strong>${escapeHtml(entry.title)}</strong>
                <div class="meta">${escapeHtml(entry.photoLabel)}</div>
                ${entry.group?.dateOnly ? "" : `<div class="meta">${escapeHtml(formatDate(entry.submittedAt))}</div>`}
              </button>
              ${
                entry.id === appState.selectedMeasurementPhotoComparisonId
                  ? `
                    <div class="measurement-photo-entry-body">
                      ${renderMeasurementPhotoSwipe(entry.group.files)}
                      ${renderTicketStampList(entry.group.ticketInfo || [])}
                    </div>
                  `
                  : ""
              }
            </article>
          `,
        )
        .join("")}
    </div>
  `;
}

function renderMeasurements() {
  if (!measurementPanel) return;
  if (!hasCustomerSession()) {
    measurementPanel.innerHTML = 登録のご案内();
    return;
  }
  // 合鍵が無い＝会員登録がまだの方。計測記録もお見せできないので、履歴と同じ案内を出す。
  if (!api.getCustomerToken()) {
    measurementPanel.innerHTML = 登録のご案内();
    return;
  }
  if (appState.historyLoading && !appState.measurements.length && !appState.history.length) {
    measurementPanel.innerHTML = `<div class="empty">読み込み中です。</div>`;
    return;
  }
  if (appState.historyLoadError && !appState.measurements.length && !appState.history.length) {
    measurementPanel.innerHTML = `<div class="empty">${escapeHtml(appState.historyLoadError)}</div>`;
    return;
  }

  const allMeasurements = getCustomerMeasurements();
  const filteredMeasurements = filterMeasurementsByPeriod(allMeasurements, appState.selectedMeasurementPeriod);
  const photoTimelineEntries = buildMeasurementPhotoTimelineEntries(buildMeasurementPhotoGroups());

  measurementPanel.innerHTML = `
    <div class="measurement-section">
      ${renderMeasurementSummaryCards(allMeasurements)}
      ${renderAnalysisSheets()}
      <article class="history-card">
        <div class="section-head">
          <div>
            <strong>推移グラフ</strong>
            <div class="meta">期間を切り替えて、部位ごとの変化を確認できます。</div>
          </div>
          <label>
            表示期間
            <select id="measurementPeriodFilter">
              ${MEASUREMENT_PERIOD_OPTIONS.map((option) => `
                <option value="${escapeHtml(option.value)}" ${appState.selectedMeasurementPeriod === option.value ? "selected" : ""}>
                  ${escapeHtml(option.label)}
                </option>
              `).join("")}
            </select>
          </label>
        </div>
        <div class="measurement-toggle-row">
          ${MEASUREMENT_METRICS.map((metric) => `
            <label class="measurement-toggle-chip">
              <input
                type="checkbox"
                data-toggle-measurement-metric="${escapeHtml(metric.key)}"
                ${appState.measurementMetricVisibility[metric.key] !== false ? "checked" : ""}
              />
              ${escapeHtml(metric.label)}
            </label>
          `).join("")}
          <label class="measurement-toggle-chip">
            <input
              type="checkbox"
              data-toggle-measurement-metric="whr"
              ${appState.measurementMetricVisibility.whr !== false ? "checked" : ""}
            />
            WHR
          </label>
        </div>
        ${renderMeasurementLineChart("部位別の推移", filteredMeasurements, MEASUREMENT_METRICS, {
          unit: "cm",
        })}
        ${
          appState.measurementMetricVisibility.whr !== false
            ? renderMeasurementLineChart(
                "WHR の推移",
                filteredMeasurements,
                [{ key: "whr", label: "WHR", color: "#7a5b9f", unit: "" }],
                {
                  compact: true,
                  pad: 0.03,
                  valueFormatter: (value) => Number(value).toFixed(3),
                },
              )
            : ""
        }
      </article>

      <article class="history-card">
        <strong>計測履歴</strong>
        <div class="meta">新しい記録が上に表示されます。表一覧で前回比と初回比を確認できます。</div>
        ${renderMeasurementHistoryList(filteredMeasurements)}
      </article>

      <article class="history-card">
        <strong>計測写真一覧</strong>
        <div class="meta">${Array.isArray(appState.measurementPhotoDays) ? "新しい計測日が上に並んでいます" : "新しいものが上に並んでいます"}。見たい項目のボタンを押すと、すぐ下に計測写真が表示されます。</div>
        ${renderMeasurementPhotoTimeline(photoTimelineEntries)}
      </article>
    </div>
  `;

  measurementPanel.querySelector("#measurementPeriodFilter")?.addEventListener("change", (event) => {
    appState.selectedMeasurementPeriod = event.currentTarget.value || "6m";
    renderMeasurements();
  });
  measurementPanel.querySelectorAll("[data-toggle-measurement-metric]").forEach((checkbox) => {
    checkbox.addEventListener("change", () => {
      appState.measurementMetricVisibility = {
        ...appState.measurementMetricVisibility,
        [checkbox.dataset.toggleMeasurementMetric]: checkbox.checked,
      };
      renderMeasurements();
    });
  });
  measurementPanel.querySelectorAll("[data-measurement-photo-entry]").forEach((button) => {
    button.addEventListener("click", () => {
      const nextId = button.dataset.measurementPhotoEntry || "";
      appState.selectedMeasurementPhotoComparisonId =
        appState.selectedMeasurementPhotoComparisonId === nextId ? "" : nextId;
      renderMeasurements();
    });
  });
  setupMeasurementPhotoCarousels(measurementPanel);
}

async function retryPendingSubmission() {
  if (!appState.pendingSubmission) return;
  try {
    const result = await api.request(appState.pendingSubmission.path, {
      method: appState.pendingSubmission.method,
      body: appState.pendingSubmission.body,
    });
    clearPendingSubmission();
    appState.lastSubmittedResponse = result.response || null;
    if (appState.pendingSubmission.surveyId) {
      clearSurveyDraft(appState.pendingSubmission.surveyId);
      appState.selectedSurveyId = appState.pendingSubmission.surveyId;
      appState.panelMode = "complete";
      appState.lastSubmissionWasEdit = appState.pendingSubmission.method === "PUT";
    }
    await loadHistory();
    renderSurveys();
    renderAnswerPanel();
    showToast("未送信の回答を再送信しました。");
  } catch (error) {
    reportClientError("customer.retryPending", error, {
      surveyId: appState.pendingSubmission?.surveyId,
    });
    showToast(error.message || "再送信できませんでした。");
  }
}

function attachCommonButtons() {
  document.querySelectorAll("[data-retry-pending]").forEach((button) => {
    button.addEventListener("click", () => {
      void retryPendingSubmission();
    });
  });
}

async function runAppUpdate() {
  if (appUpdateButton) {
    appUpdateButton.disabled = true;
    appUpdateButton.textContent = "更新中";
  }
  try {
    if ("serviceWorker" in navigator) {
      const registration = await navigator.serviceWorker.getRegistration();
      await registration?.update().catch(() => {});
      registration?.waiting?.postMessage({ type: "SKIP_WAITING" });
    }
    if ("caches" in window) {
      const cacheKeys = await caches.keys();
      await Promise.all(cacheKeys.filter((key) => key.startsWith(CACHE_PREFIX)).map((key) => caches.delete(key)));
    }
    showToast("アプリを更新しています。");
    const url = new URL(window.location.href);
    url.searchParams.set("appRefresh", String(Date.now()));
    window.location.replace(url.toString());
  } catch (error) {
    reportClientError("customer.appUpdate", error);
    showToast(error.message || "アプリを更新できませんでした。");
  } finally {
    if (appUpdateButton) {
      appUpdateButton.disabled = false;
      appUpdateButton.textContent = "更新";
    }
  }
}

async function pruneAppCaches() {
  if (!("caches" in window)) return;
  const cacheKeys = await caches.keys();
  const staleKeys = cacheKeys.filter(
    (key) => key.startsWith(CACHE_PREFIX) && key !== ACTIVE_CACHE_NAME,
  );
  await Promise.all(staleKeys.map((key) => caches.delete(key)));
}

async function runAutoCacheMaintenance({ force = false } = {}) {
  try {
    const lastRun = Number(localStorage.getItem(AUTO_CACHE_MAINTENANCE_KEY) || "0");
    const now = Date.now();
    if (!force && now - lastRun < AUTO_CACHE_MAINTENANCE_INTERVAL_MS) return;
    localStorage.setItem(AUTO_CACHE_MAINTENANCE_KEY, String(now));

    if ("serviceWorker" in navigator) {
      const registration = await navigator.serviceWorker.getRegistration();
      await registration?.update().catch(() => {});
      registration?.waiting?.postMessage({ type: "SKIP_WAITING" });
    }
    await pruneAppCaches();
  } catch (error) {
    reportClientError("customer.autoCacheMaintenance", error);
  }
}

function scheduleAutoCacheMaintenance(force = false) {
  const task = () => {
    void runAutoCacheMaintenance({ force });
  };
  if ("requestIdleCallback" in window) {
    window.requestIdleCallback(task, { timeout: 10000 });
    return;
  }
  window.setTimeout(task, 1200);
}

function setupAutoCacheMaintenance() {
  window.addEventListener("load", () => {
    scheduleAutoCacheMaintenance();
  });
  document.addEventListener("visibilitychange", () => {
    if (document.visibilityState === "visible") {
      scheduleAutoCacheMaintenance();
      // 豆知識は取りやめ。画面に戻ったときの取り直しも不要。
    }
  });
  window.setInterval(() => {
    scheduleAutoCacheMaintenance(true);
  }, AUTO_CACHE_MAINTENANCE_INTERVAL_MS);
}

function setupInstall() {
  if ("serviceWorker" in navigator) {
    window.addEventListener("load", () => {
      navigator.serviceWorker
        .register("./sw.js?v=20260603-01", { updateViaCache: "none" })
        .then((registration) => {
          const activateWaiting = () => {
            registration.waiting?.postMessage({ type: "SKIP_WAITING" });
          };
          activateWaiting();
          registration.addEventListener("updatefound", () => {
            registration.installing?.addEventListener("statechange", () => {
              if (registration.waiting) activateWaiting();
            });
          });
          return registration.update().catch(() => {});
        })
        .catch(() => {});
    });
  }

  window.addEventListener("beforeinstallprompt", (event) => {
    event.preventDefault();
    appState.installPrompt = event;
    installButton.hidden = false;
  });

  installButton.addEventListener("click", async () => {
    if (!appState.installPrompt) return;
    appState.installPrompt.prompt();
    await appState.installPrompt.userChoice;
    appState.installPrompt = null;
    installButton.hidden = true;
  });
}

// 会員登録フォームとパスコード再設定の処理は削除した。
// ログインは入口（/start/）だけで行い、このアプリでは本人確認をしない。

// お客様情報の入力欄はホーム画面から外した（入口の画面でお名前が分かるため）。
// 要素が無いことがあるので、あるときだけ受け付ける。
customerForm?.addEventListener("submit", async (event) => {
  event.preventDefault();
  try {
    const profile = readCustomerProfileFromForm(event.currentTarget);
    const previousName = appState.customer.name;
    appState.customer = {
      ...profile,
      historyMatchMode: appState.customer.historyMatchMode,
    };
    appState.pushServerSignature = "";
    saveLocal(CUSTOMER_KEY, appState.customer);
    syncCustomerForms();
    showToast("会員情報を保存しました。");
    if (previousName !== appState.customer.name) {
      appState.historySurveyId = "";
      appState.historyResponseId = "";
    }
    await loadHistory();
    await initializePushNotifications();
    renderHistory();
  } catch (error) {
    reportClientError("customer.profile.update", error);
    showToast(error.message || "お客様情報を保存できませんでした。");
  }
});

document.querySelectorAll("[data-page]").forEach((button) => {
  button.addEventListener("click", () => {
    if (!hasCustomerSession()) {
      setPage("login");
      return;
    }
    setPage(button.dataset.page);
  });
});

document.querySelector("#refreshButton").addEventListener("click", () => {
  void loadSurveys();
  if (hasCustomerSession()) void loadHistory();
});

// アプリを切り替えるための出口。ログイン状態も端末の記録も触らない。
// 一覧から選び直せばすぐ戻ってこられる。
// ログインを解きたいときは、入口の画面のログアウトを使う。
// まゆみ助産院アプリと同じ場所に置かれているので、2つ上が入口。
const LAUNCHER_PAGE_URL = "../../start/";

document.querySelector("#logoutButton")?.addEventListener("click", () => {
  location.href = LAUNCHER_PAGE_URL;
});

document.querySelector("#historyRefreshButton").addEventListener("click", () => {
  void loadHistory();
});
measurementRefreshButton?.addEventListener("click", () => {
  void loadHistory();
  void loadAnalysisSheets(true);
});
bijirisRefreshButton?.addEventListener("click", () => {
  void loadBijirisPosts();
});
pushToggleButton?.addEventListener("click", () => {
  void togglePushNotifications();
});
appUpdateButton?.addEventListener("click", () => {
  void runAppUpdate();
});

// ===== 画面のいちばん上で下に引っぱって離すと更新（院長の依頼 2026-11-16。まゆみ助産院アプリと同じ動き）=====
// 更新するのは、その画面の「更新」ボタンと同じもの（アンケート・回答の履歴・計測の分析シート・豆知識）。
// アプリそのものの入れ替え（上の「更新」）はしない。中で動かせる欄の中では動かさない。
let pullRefreshing = false;

async function refreshFromPull() {
  if (pullRefreshing) return;
  pullRefreshing = true;
  showToast("更新しています…");
  try {
    const page = document.querySelector(".page.active")?.id || "";
    const jobs = [loadSurveys()];
    if (hasCustomerSession()) jobs.push(loadHistory());
    if (page === "page-measurements") jobs.push(loadAnalysisSheets(true));
    if (page === "page-bijiris") jobs.push(loadBijirisPosts());
    await Promise.allSettled(jobs);
    showToast("更新しました。");
  } finally {
    pullRefreshing = false;
  }
}

(function setupPullRefresh() {
  const ptr = document.createElement("div");
  ptr.className = "ptr-indicator";
  ptr.innerHTML = '<span class="ptr-icon">↓</span><span class="ptr-text">引っぱって更新</span>';
  document.body.appendChild(ptr);
  const threshold = 70; // これだけ引っぱったら（指の動きの 1/2.5）、離したときに更新
  let startY = 0;
  let pulling = false;
  let dist = 0;

  function insideScrollable(el) {
    while (el && el !== document.body) {
      if (el.scrollHeight > el.clientHeight + 2) {
        const oy = getComputedStyle(el).overflowY;
        if ((oy === "auto" || oy === "scroll") && el.scrollTop > 0) return true;
      }
      el = el.parentElement;
    }
    return false;
  }
  function show() {
    const ready = dist >= threshold;
    ptr.style.transform = `translate(-50%, ${Math.min(dist, threshold + 30) - 50}px)`;
    ptr.style.opacity = String(Math.min(1, dist / 40));
    ptr.classList.toggle("ready", ready);
    ptr.querySelector(".ptr-text").textContent = ready ? "離すと更新" : "引っぱって更新";
  }
  function reset() {
    pulling = false;
    dist = 0;
    ptr.style.transition = "transform .2s, opacity .2s";
    ptr.style.transform = "translate(-50%, -50px)";
    ptr.style.opacity = "0";
    ptr.classList.remove("ready");
    setTimeout(() => { ptr.style.transition = ""; }, 220);
  }
  document.addEventListener("touchstart", (e) => {
    if (e.touches.length !== 1 || pullRefreshing) return;
    if ((window.scrollY || document.documentElement.scrollTop || 0) > 0) return;
    if (insideScrollable(e.target)) return;
    startY = e.touches[0].clientY;
    pulling = true;
    dist = 0;
  }, { passive: true });
  document.addEventListener("touchmove", (e) => {
    if (!pulling) return;
    const dy = e.touches[0].clientY - startY;
    if (dy <= 0 || (window.scrollY || 0) > 0) {
      if (dist) reset();
      else pulling = false;
      return;
    }
    dist = dy / 2.5;
    if (e.cancelable) e.preventDefault(); // 画面ごと引っぱられるのを止め、印だけを動かす
    show();
  }, { passive: false });
  document.addEventListener("touchend", () => {
    if (!pulling) return;
    const go = dist >= threshold;
    reset();
    if (go) void refreshFromPull();
  }, { passive: true });
  document.addEventListener("touchcancel", () => { if (pulling) reset(); }, { passive: true });
})();

setupInstall();
setupAutoCacheMaintenance();
window.addEventListener("beforeunload", (event) => {
  const hasAnyDraft = Object.keys(appState.drafts || {}).some((surveyId) =>
    hasDraftContent(getSurveyDraft(surveyId)),
  );
  if (!appState.pendingSubmission && !hasAnyDraft) return;
  event.preventDefault();
  event.returnValue = "";
});
window.addEventListener("error", (event) => {
  reportClientError("customer.window", event.error || event.message || "window error");
});
window.addEventListener("unhandledrejection", (event) => {
  reportClientError("customer.promise", event.reason || "unhandled rejection");
});
// お名前は入口の記録から直接いただく。
// これまでは入口がログインの瞬間に置いていく写しだけが頼りで、その写しが
// 無いとお名前が空になり、どなたのカードか出せなかった。入口の記録には
// お名前も会員IDも入っているので、開くたびにそこから取り直す。
入口のお名前を取り込む_();
入口から出ていたら片付ける_();

// 通信を始める前に、端末に残っている合鍵が「いま入口にお入りの方」のものか
// 確かめる。ここを後回しにすると、起動時のまとめ（アンケート・豆知識・履歴を
// 1回で取る呼び出し）が前の方の合鍵のまま飛び、サーバーが前の方の履歴を返す。
// それが数秒間そのまま画面に出ていた。判定に通信は要らない。
捨てるべき合鍵なら捨てる_();

// 通信を待つ前に、前回の内容で画面を埋めておく。
hydrateFromSnapshot();
syncCustomerForms();
renderRegistrationGuide();
renderHomeTicketStatus();
updatePushUi();
renderSurveys();
renderAnswerPanel();
renderMeasurements();
renderBijirisPosts();
// 通知の初期化は、アンケートが取れた直後に走るものが別にある（loadSurveys の中）。
// ここでも呼ぶと、いちばん待たされる最初の1回とGASの順番待ちを取り合う。
// 豆知識は取りやめたので、起動時に取りに行かない。
// この取得だけで1.7〜3.5秒かかっており、開くまでの待ち時間に乗っていた。
void loadSurveys();
setPage(hasCustomerSession() ? "home" : "login");


// 計測写真の見張りを始める。
//
// 写真は `<img src>` に印だけ入っていて、中身はまだ無い。
// ここから `?action=photoData`（お客様の札が要る）で取ってきて差し替える。
// **画面が描き直されるたびに拾う**ので、19か所ある差し込み側は触っていない。
if (window.BijirisPhotoLoader) {
  window.BijirisPhotoLoader.見張りを始める();
}
