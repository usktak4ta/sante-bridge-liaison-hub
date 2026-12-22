/**
 * ============================================================================
 * SANTE-BRIDGE (sante-bridge-liaison-hub) 本番コピペ用 全結合バンドルファイル
 * 結合順序: Config.js -> LedgerMatcher.js -> DocGenerator.js -> KintoneClient.js -> ReminderService.js -> PastDataMigration.js -> Code.js
 * ============================================================================
 */
// ============================================================================
// FILE: src/Config.js
// ============================================================================
/**
 * @fileoverview SANTE-BRIDGE 設定・定数・秘匿情報管理・Slack通知モジュール
 * サンテ溝上病院 地域連携・紹介返書管理＆第一報自動化システム
 */

const SANTE_INPUT_ROWS = Object.freeze({
  VISIT_DATE: 5,          // 5行目: 受診日 (YYYY-MM-DD)
  PATIENT_ID: 6,          // 6行目: 患者ID
  PATIENT_NAME: 7,        // 7行目: 患者氏名
  PHASE: 8,               // 8行目: 連携フェーズ
  VISIT_TYPE: 9,          // 9行目: 受入・送出形態
  FACILITY_NAME: 10,      // 10行目: 連携先施設名
  FACILITY_DEPT: 11,      // 11行目: 連携先診療科
  FACILITY_DOCTOR: 12,    // 12行目: 連携先医師名
  OUR_DEPT: 13,           // 13行目: 当院担当診療科
  OUR_DOCTOR: 14,         // 14行目: 担当医師
  NEED_FIRST_REPORT: 15,  // 15行目: 📝 第一報作成 (チェックボックス)
  REPORT_DOC_URL: 16,     // 16行目: 🔗 報告書ドキュメント (URL)
  FAX_SENT: 17,           // 17行目: ✅ FAX送信完了 (チェックボックス)
  TARGET_RECORD_INFO: 18, // 18行目: 🎯 返書消込ターゲットID
  REMARKS: 19,            // 19行目: 備考・連絡事項
  REFERRAL_DEPT: 20,      // 20行目: 紹介先診療科（宛先科）
});

const SANTE_INPUT_ROW_LABELS = Object.freeze([
  '受診日（返書時は返書日）',
  '患者ID',
  '患者氏名',
  '連携フェーズ',
  '受入・送出形態',
  '連携先施設名',
  '連携先診療科',
  '連携先医師名',
  '当院担当診療科',
  '担当医師',
  '📝 第一報作成',
  '🔗 報告書ドキュメント',
  '✅ FAX送信完了',
  '🎯 返書消込ターゲットID',
  '備考・連絡事項',
  '紹介先診療科（宛先科）',
]);

const SANTE_CONFIG = Object.freeze({
  SYSTEM_NAME: 'SANTE-BRIDGE (地域連携・紹介返書管理＆第一報自動化システム)',
  VERSION: '2.0.0',

  // シート名定義
  SHEETS: {
    INPUT: '紹介・逆紹介入力',
    FACILITY_MASTER: '施設マスター',
    LEDGER_SUFFIX: '年度_連携台帳', // 例: 2026年度_連携台帳
    PAST_MIGRATION: '【kintone一括登録用】紹介・逆紹介',
    UNREPLIED_DASHBOARD: '📋 未返書・FAX未送信一覧',
  },

  // タブ①: 紹介・逆紹介入力 シート座標定義（既存4〜19行目は維持し、20行目へ紹介先診療科を追加）
  INPUT_ROWS: SANTE_INPUT_ROWS,
  INPUT_ROW_LABELS: SANTE_INPUT_ROW_LABELS,
  INPUT_LAYOUT: {
    PASTE_CELL: 'C2',
    PASTE_RANGE: 'C2:C3',
    LABEL_COL: 2, // B列
    DATA_START_COL: 3, // C列以降に1患者＝1列で横展開
    STATUS_ROW: 4, // C4以降: 列処理ステータス表示行
    ROW_START: 5,
    ROW_END: 20,
    ROWS: SANTE_INPUT_ROWS,
    LABELS: SANTE_INPUT_ROW_LABELS,
  },

  // 連携フェーズ定数（入力シート上は6分類、kintoneアプリB側は従来4択のまま）
  PHASES: {
    FORWARD: '前方（紹介・受入）',
    BACKWARD: '後方（逆紹介・送出）',
    REPLY: '返書（経過・結果報告）',
    REPORT_LETTER: '報告書・お手紙',
    INQUIRY: '教示依頼（照会）',
    OTHER: 'その他（介護連携・対診）',
  },

  // 受入・送出形態定数
  VISIT_TYPES: {
    OUTPATIENT: '外来',
    INPATIENT: '入院',
    EXAM: '検査',
  },

  // 返書ステータス定数
  REPLY_STATUS: {
    UNCREATED: '未作成',
    COMPLETED: '作成・送付完了',
    NOT_REQUIRED: '返書不要（医師判断）',
    NOT_APPLICABLE: '対象外',
  },

  // 未返書リマインド抽出のカットオフ開始日（'YYYY-MM-DD' 指定時はその日より前の受診日を抽出対象外とする。'' は全期間対象）
  REPLY_TRACKING_START_DATE: '',

  // FAX送信状況定数
  FAX_STATUS: {
    UNSENT: '未送信',
    SENT: '送信完了',
    NOT_REQUIRED: '不要',
  },

  // 列処理ステータス定数（4行目表示・二重POST防止用）
  COLUMN_SYNC_STATUS: {
    PENDING: '⏳ 未連携',
    SYNCED: '✅ kintone反映済',
    DOC_READY: '📄 第一報作成済（未連携）',
    EXCLUDED_PENDING: '⏭ 連携対象外（確認済）',
    EXCLUDED_DONE: '✅ 登録対象外（完了）',
    PHASE_UNRESOLVED: '⚠ 連携フェーズ未確定のため保留',
    VISIT_DATE_UNRESOLVED: '⚠ 受診日未確定のため保留',
    REPLY_CANDIDATE_REVIEW: '⚠ 候補あり（施設/医師名要確認）',
    REPLY_NO_FORWARD: '📌 消込先なし（単独報告／過去分）',
    DUPLICATE_PREFIX: '⛔ 重複検出',
  },

  // タブ②: 年度別連携台帳 カラム定義（既存 A列〜R列は完全維持し、右端 S列=19列目へ「紹介先診療科」を追加）
  LEDGER_COLUMNS: {
    HEADERS: [
      'kintoneレコードID', // A列 (1)
      '登録日時',          // B列 (2)
      '受診日',            // C列 (3)
      '患者ID',            // D列 (4)
      '患者氏名',          // E列 (5)
      '連携フェーズ',      // F列 (6)
      '受入・送出形態',    // G列 (7)
      '更新用キー',        // H列 (8)
      '連携先施設名',      // I列 (9)
      '連携先診療科',      // J列 (10)
      '連携先医師名',      // K列 (11)
      '当院担当診療科',    // L列 (12)
      '担当医師',          // M列 (13)
      '返書ステータス',    // N列 (14)
      '返書日',            // O列 (15)
      '第一報URL',         // P列 (16)
      'FAX送信状況',       // Q列 (17)
      '備考・連絡事項',    // R列 (18)
      '紹介先診療科',      // S列 (19)
    ],
    // 0-based インデックス（配列操作用）
    INDEX: {
      KINTONE_RECORD_ID: 0,
      REGISTERED_AT: 1,
      VISIT_DATE: 2,
      PATIENT_ID: 3,
      PATIENT_NAME: 4,
      PHASE: 5,
      VISIT_TYPE: 6,
      LOOKUP_KEY: 7,
      FACILITY_NAME: 8,
      FACILITY_DEPT: 9,
      FACILITY_DOCTOR: 10,
      OUR_DEPT: 11,
      OUR_DOCTOR: 12,
      REPLY_STATUS: 13,
      REPLY_DATE: 14,
      FIRST_REPORT_URL: 15,
      FAX_STATUS: 16,
      REMARKS: 17,
      REFERRAL_DEPT: 18,
    },
    // 1-based 列番号（Sheet.getRange 用）
    COL_NUM: {
      KINTONE_RECORD_ID: 1,
      REGISTERED_AT: 2,
      VISIT_DATE: 3,
      PATIENT_ID: 4,
      PATIENT_NAME: 5,
      PHASE: 6,
      VISIT_TYPE: 7,
      LOOKUP_KEY: 8,
      FACILITY_NAME: 9,
      FACILITY_DEPT: 10,
      FACILITY_DOCTOR: 11,
      OUR_DEPT: 12,
      OUR_DOCTOR: 13,
      REPLY_STATUS: 14,
      REPLY_DATE: 15,
      FIRST_REPORT_URL: 16,
      FAX_STATUS: 17,
      REMARKS: 18,
      REFERRAL_DEPT: 19,
    },
  },

  // タブ③: 施設マスター カラム定義
  FACILITY_MASTER_COLUMNS: {
    HEADERS: [
      '更新用キー',
      '正式名称',
      '住所',
      'FAX番号',
      '略称・別名1',
      '略称・別名2',
      '略称・別名3',
    ],
    INDEX: {
      LOOKUP_KEY: 0,    // A列
      OFFICIAL_NAME: 1, // B列
      ADDRESS: 2,       // C列
      FAX_NUMBER: 3,    // D列
      ALIAS_START: 4,   // E列以降すべて略称・別名リストとして走査
    },
  },

  // kintone アプリB (App ID: 195) ＆ 施設マスター (App ID: 175) デフォルト設定＆フィールドコードマッピング
  KINTONE: {
    DEFAULT_APP_ID: '195',
    DEFAULT_MASTER_APP_ID: '175',
    BATCH_LIMIT: 100, // kintone REST API 1リクエストあたりの最大レコード数
    MAX_AUTO_RECOVERY_RETRIES: 8, // フィールド未定義エラー時の自動除外リトライ上限
    REFERRAL_DEPT_OPTIONS: [
      '脳神経内科外科',
      '整形外科',
      '内科',
      '血管外科',
      'リハビリテーション科',
      '放射線科・検査',
      '指定なし（担当医・救急等）',
    ],
    OUR_DEPT_OPTIONS: [
      '脳神経内科外科',
      '内科',
      '血管外科',
      '整形外科',
      'リハビリテーション科',
    ],
    OUR_DOCTOR_OPTIONS: [
      // 常勤7名
      '溝上泰一朗',
      '上床武史',
      '尤郁偉',
      '田中淳',
      '奈田慎一',
      '村山賢一郎',
      '大江健介',
      // 非常勤6名
      '吉原智仁',
      '劉軒',
      '泉政寛',
      '佐々木威治',
      '渡部暁夫',
      '矢野勝巳',
    ],
    FIELD_CODES: {
      VISIT_DATE: '受診日',
      PATIENT_ID: '患者ID',
      PATIENT_NAME: '患者氏名',
      PHASE: '連携フェーズ',
      DIRECTION: '連携方向', // 既存フィールド互換用（前方（紹介・受入） / 後方（逆紹介・送出））
      VISIT_TYPE: '受入・送出形態',
      LOOKUP_KEY: '更新用キー',
      FACILITY_NAME: '連携先施設名',
      FACILITY_DEPT: '連携先診療科',
      REFERRAL_DEPT: '紹介先診療科',
      FACILITY_DOCTOR: '連携先医師名',
      OUR_DEPT: '当院担当診療科',
      OUR_DOCTOR: '担当医師',
      REPLY_STATUS: '返書ステータス',
      REPLY_DATE: '返書日',
      FIRST_REPORT_URL: '第一報URL',
      FAX_STATUS: 'FAX送信状況',
      REMARKS: '備考・連絡事項',
    },
    MASTER_FIELD_CODES: {
      RECORD_ID: 'レコード番号',
      LOOKUP_KEY: '更新用キー',
      OFFICIAL_NAME: '施設名',
      CORP_NAME: '法人名・会社名',
      ADDRESS: '住所',
      FAX_NUMBER: 'FAX番号',
    },
  },

  // PropertiesService のキー名定義
  PROPERTY_KEYS: {
    KINTONE_DOMAIN: 'KINTONE_DOMAIN',                   // 例: sante-mizogami.cybozu.com
    KINTONE_APP_ID: 'KINTONE_APP_ID',                   // デフォルト: 195
    KINTONE_MASTER_APP_ID: 'KINTONE_MASTER_APP_ID',     // デフォルト: 175（医療機関・施設等データベース）
    KINTONE_API_TOKEN: 'KINTONE_API_TOKEN',             // アプリ195のAPIトークン（閲覧・追加・編集権限）
    KINTONE_API_TOKEN_MASTER: 'KINTONE_API_TOKEN_MASTER', // ルックアップ参照元（医療機関・施設マスター）のAPIトークン
    REPORT_TEMPLATE_DOC_ID: 'REPORT_TEMPLATE_DOC_ID',   // 第一報GoogleドキュメントテンプレートID
    REPORT_OUTPUT_FOLDER_ID: 'REPORT_OUTPUT_FOLDER_ID', // 生成した第一報ドキュメントの保存先フォルダID
    SLACK_WEBHOOK_URL: 'SLACK_WEBHOOK_URL',             // エラー・マイルストーン通知用Slack Incoming Webhook URL
    // LINE WORKS Bot (API 2.0) 定期リマインド通知用
    LW_CLIENT_ID: 'LW_CLIENT_ID',
    LW_CLIENT_SECRET: 'LW_CLIENT_SECRET',
    LW_SERVICE_ACCOUNT: 'LW_SERVICE_ACCOUNT',
    LW_PRIVATE_KEY: 'LW_PRIVATE_KEY',
    LW_BOT_ID: 'LW_BOT_ID',
    LW_REMINDER_TARGET_ID: 'LW_REMINDER_TARGET_ID',     // 送信先トークルーム(Channel)ID または ユーザーID
  },
});

/**
 * PropertiesService から秘匿設定値を取得する
 * @return {{
 *   kintoneDomain: string,
 *   kintoneAppId: string,
 *   kintoneMasterAppId: string,
 *   kintoneApiToken: string,
 *   kintoneApiTokenMaster: string,
 *   reportTemplateDocId: string,
 *   reportOutputFolderId: string,
 *   slackWebhookUrl: string,
 *   lwClientId: string,
 *   lwClientSecret: string,
 *   lwServiceAccount: string,
 *   lwPrivateKey: string,
 *   lwBotId: string,
 *   lwReminderTargetId: string
 * }}
 */
function getSecretConfig() {
  const props = PropertiesService.getScriptProperties();
  const keys = SANTE_CONFIG.PROPERTY_KEYS;

  return {
    kintoneDomain: (props.getProperty(keys.KINTONE_DOMAIN) || '').trim(),
    kintoneAppId: (props.getProperty(keys.KINTONE_APP_ID) || SANTE_CONFIG.KINTONE.DEFAULT_APP_ID).trim(),
    kintoneMasterAppId: (
      props.getProperty(keys.KINTONE_MASTER_APP_ID) || SANTE_CONFIG.KINTONE.DEFAULT_MASTER_APP_ID
    ).trim(),
    kintoneApiToken: (props.getProperty(keys.KINTONE_API_TOKEN) || '').trim(),
    kintoneApiTokenMaster: (props.getProperty(keys.KINTONE_API_TOKEN_MASTER) || '').trim(),
    reportTemplateDocId: (props.getProperty(keys.REPORT_TEMPLATE_DOC_ID) || '').trim(),
    reportOutputFolderId: (props.getProperty(keys.REPORT_OUTPUT_FOLDER_ID) || '').trim(),
    slackWebhookUrl: (props.getProperty(keys.SLACK_WEBHOOK_URL) || '').trim(),
    lwClientId: (props.getProperty(keys.LW_CLIENT_ID) || '').trim(),
    lwClientSecret: (props.getProperty(keys.LW_CLIENT_SECRET) || '').trim(),
    lwServiceAccount: (props.getProperty(keys.LW_SERVICE_ACCOUNT) || '').trim(),
    lwPrivateKey: (props.getProperty(keys.LW_PRIVATE_KEY) || '').trim(),
    lwBotId: (props.getProperty(keys.LW_BOT_ID) || '').trim(),
    lwReminderTargetId: (props.getProperty(keys.LW_REMINDER_TARGET_ID) || '').trim(),
  };
}

/**
 * 初回セットアップ用: スクリプトプロパティのプレースホルダーを初期化する
 * （GASエディタから1回実行、または設定ダイアログから更新可能）
 */
function initScriptPropertiesTemplate() {
  const props = PropertiesService.getScriptProperties();
  const current = props.getProperties();
  const defaults = {
    [SANTE_CONFIG.PROPERTY_KEYS.KINTONE_DOMAIN]: 'your-subdomain.cybozu.com',
    [SANTE_CONFIG.PROPERTY_KEYS.KINTONE_APP_ID]: SANTE_CONFIG.KINTONE.DEFAULT_APP_ID,
    [SANTE_CONFIG.PROPERTY_KEYS.KINTONE_MASTER_APP_ID]: SANTE_CONFIG.KINTONE.DEFAULT_MASTER_APP_ID,
    [SANTE_CONFIG.PROPERTY_KEYS.KINTONE_API_TOKEN]: '',
    [SANTE_CONFIG.PROPERTY_KEYS.KINTONE_API_TOKEN_MASTER]: '',
    [SANTE_CONFIG.PROPERTY_KEYS.REPORT_TEMPLATE_DOC_ID]: '',
    [SANTE_CONFIG.PROPERTY_KEYS.REPORT_OUTPUT_FOLDER_ID]: '',
    [SANTE_CONFIG.PROPERTY_KEYS.SLACK_WEBHOOK_URL]: '',
    [SANTE_CONFIG.PROPERTY_KEYS.LW_CLIENT_ID]: '',
    [SANTE_CONFIG.PROPERTY_KEYS.LW_CLIENT_SECRET]: '',
    [SANTE_CONFIG.PROPERTY_KEYS.LW_SERVICE_ACCOUNT]: '',
    [SANTE_CONFIG.PROPERTY_KEYS.LW_PRIVATE_KEY]: '',
    [SANTE_CONFIG.PROPERTY_KEYS.LW_BOT_ID]: '',
    [SANTE_CONFIG.PROPERTY_KEYS.LW_REMINDER_TARGET_ID]: '',
  };

  Object.keys(defaults).forEach((key) => {
    if (!Object.prototype.hasOwnProperty.call(current, key)) {
      props.setProperty(key, defaults[key]);
    }
  });
  Logger.log('ScriptProperties のテンプレートキーを初期化しました。');
}

/**
 * 指定日付（未指定時は現在日時）から日本の会計年度（4月1日〜翌3月31日）を算出する
 * @param {Date|string=} dateInput
 * @return {number} 会計年度（例: 2026）
 */
function getFiscalYear(dateInput) {
  let d;
  if (!dateInput) {
    d = new Date();
  } else if (dateInput instanceof Date && !isNaN(dateInput.getTime())) {
    d = dateInput;
  } else {
    const parsed = new Date(String(dateInput).replace(/\//g, '-'));
    d = isNaN(parsed.getTime()) ? new Date() : parsed;
  }

  const year = d.getFullYear();
  const month = d.getMonth() + 1; // 1〜12
  return month >= 4 ? year : year - 1;
}

/**
 * 会計年度に対応する台帳シート名を返す（例: "2026年度_連携台帳"）
 * @param {number=} fiscalYear
 * @return {string}
 */
function getLedgerSheetName(fiscalYear) {
  const fy = fiscalYear || getFiscalYear();
  return `${fy}${SANTE_CONFIG.SHEETS.LEDGER_SUFFIX}`;
}

/**
 * 日付を YYYY-MM-DD 形式の文字列に正規化する
 * @param {Date|string|null|undefined} value
 * @return {string} YYYY-MM-DD 形式（変換不可の場合は空文字またはトリム済文字列）
 */
function formatDateYMD(value) {
  if (value === null || value === undefined || value === '') {
    return '';
  }
  if (value instanceof Date && !isNaN(value.getTime())) {
    return Utilities.formatDate(value, 'Asia/Tokyo', 'yyyy-MM-dd');
  }
  const str = String(value)
    .trim()
    .replace(/[年月]/g, '-')
    .replace(/日/g, '')
    .replace(/\//g, '-')
    .replace(/\./g, '-');

  const match = str.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (match) {
    const y = match[1];
    const m = match[2].padStart(2, '0');
    const d = match[3].padStart(2, '0');
    return `${y}-${m}-${d}`;
  }
  return str;
}

/**
 * 受診日を検証付きで YYYY-MM-DD 形式へ正規化する（空または解析不能な文字列の場合は '' を返す）
 * @param {Date|string|null|undefined} value
 * @return {string} YYYY-MM-DD または ''
 */
function normalizeValidVisitDateYMD(value) {
  const formatted = formatDateYMD(value);
  return /^\d{4}-\d{2}-\d{2}$/.test(formatted) ? formatted : '';
}

/**
 * 現在日時を YYYY-MM-DD HH:mm:ss 形式で取得する
 * @return {string}
 */
function formatDateTimeNow() {
  return Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd HH:mm:ss');
}

/**
 * Slack Incoming Webhook へメッセージを送信する
 * @param {string} title 通知タイトル
 * @param {string} message 本文メッセージ
 * @param {'INFO'|'SUCCESS'|'WARNING'|'ERROR'=} level 通知レベル
 * @param {Object=} extraFields 追加フィールド（key-value）
 * @return {boolean} 送信成功可否
 */
function sendSlackNotification(title, message, level, extraFields) {
  const { slackWebhookUrl } = getSecretConfig();
  if (!slackWebhookUrl) {
    Logger.log(
      `[Slack通知スキップ(URL未設定)] [${level || 'INFO'}] ${title} (length: ${String(message || '').length})`
    );
    return false;
  }

  const levelMap = {
    INFO: { emoji: 'ℹ️', color: '#2eb886' },
    SUCCESS: { emoji: '✅', color: '#2eb886' },
    WARNING: { emoji: '⚠️', color: '#daa038' },
    ERROR: { emoji: '🚨', color: '#e01e5a' },
  };
  const badge = levelMap[level] || levelMap.INFO;

  const fields = [];
  if (extraFields && typeof extraFields === 'object') {
    Object.keys(extraFields).forEach((k) => {
      fields.push({
        title: k,
        value: String(extraFields[k]),
        short: true,
      });
    });
  }

  const payload = {
    text: `${badge.emoji} *${SANTE_CONFIG.SYSTEM_NAME}*\n*${title}*`,
    attachments: [
      {
        color: badge.color,
        text: message,
        fields: fields,
        footer: `SANTE-BRIDGE v${SANTE_CONFIG.VERSION} | ${formatDateTimeNow()}`,
      },
    ],
  };

  try {
    const response = UrlFetchApp.fetch(slackWebhookUrl, {
      method: 'post',
      contentType: 'application/json',
      payload: JSON.stringify(payload),
      muteHttpExceptions: true,
    });
    const code = response.getResponseCode();
    if (code < 200 || code >= 300) {
      Logger.log(`Slack通知エラー (HTTP ${code}): ${response.getContentText()}`);
      return false;
    }
    return true;
  } catch (err) {
    Logger.log(`Slack通知例外: ${err && err.message ? err.message : err}`);
    return false;
  }
}

/**
 * 致命的エラー発生時にSlackへアラート通知を送信する
 * @param {string} context エラー発生箇所（例: "kintone POST通信"）
 * @param {Error|string} error エラーオブジェクトまたはメッセージ
 * @param {Object=} metadata 付随メタデータ
 * @param {{includeStack?: boolean}=} options オプション設定
 */
function notifySlackError(context, error, metadata, options) {
  const includeStack = Boolean(options && options.includeStack === true);
  const errorMsg =
    error instanceof Error
      ? includeStack
        ? `${error.message}\n\`\`\`${error.stack || ''}\`\`\``
        : String(error.message || '')
      : String(error);
  sendSlackNotification(
    `致命的エラー発生: ${context}`,
    errorMsg,
    'ERROR',
    metadata
  );
}

/**
 * 開発マイルストーン・デプロイ完了・バッチ処理完了をSlackへ通知する
 * @param {string} milestoneTitle マイルストーン名
 * @param {string} summary 概要メッセージ
 * @param {Object=} stats 統計情報
 */
function notifySlackMilestone(milestoneTitle, summary, stats) {
  sendSlackNotification(milestoneTitle, summary, 'SUCCESS', stats);
}

// ============================================================================
// FILE: src/LedgerMatcher.js
// ============================================================================
/**
 * @fileoverview 施設マスター名寄せ・年度別台帳管理・5重ロック自動照合エンジン
 * サンテ溝上病院 地域連携・紹介返書管理＆第一報自動化システム (SANTE-BRIDGE)
 */

/**
 * 文字列の空白（半角・全角）をすべて除去し、全角英数字を半角へ正規化する
 * @param {string|number|null|undefined} str
 * @return {string}
 */
function normalizeCompactString(str) {
  if (str === null || str === undefined) return '';
  return String(str)
    .replace(/[Ａ-Ｚａ-ｚ０-９]/g, (s) => String.fromCharCode(s.charCodeAt(0) - 0xfee0))
    .replace(/[\s\u3000]+/g, '')
    .trim();
}

/**
 * 過剰除去ガード対象となる施設種別語・汎用名称（これのみが残る場合は直前の文字列を保持する）
 */
const FACILITY_GENERIC_NAME_REGEX =
  /^(?:立)?(?:病院|医院|診療所|クリニック|センター|施設|中央病院|総合病院|記念病院|市民病院|県立病院|市立病院|町立病院|村立病院|赤十字病院|共立病院|協立病院|厚生病院|労災病院|大学病院|医学部附属病院|附属病院|医療センター|総合医療センター|地域医療センター|保健センター|健康管理センター|リハビリテーション病院|リハビリ病院|整形外科病院|脳神経外科病院|内科クリニック|外科クリニック|整形外科クリニック|診療センター)$/;

/**
 * 法人名除去の対象外として先頭に保護する施設ブランド名プレフィックス
 */
const FACILITY_PROTECTED_BRAND_PREFIX_REGEX = /^(?:済生会)/;

/**
 * 除去後の文字列が有効な固有施設名として残るかを判定する
 * （2文字未満、または施設種別語・汎用名称のみになる場合は false）
 * @param {string} candidate
 * @return {boolean}
 */
function isValidNormalizedFacilityRemainder(candidate) {
  if (!candidate || candidate.length < 2) return false;
  return !FACILITY_GENERIC_NAME_REGEX.test(candidate);
}

/**
 * 正規表現によるプレフィックス除去を「有効な固有施設名が残る場合のみ」適用するヘルパー
 * @param {string} current
 * @param {RegExp} pattern
 * @return {{ value: string, stripped: boolean }}
 */
function stripFacilityPrefixSafely(current, pattern) {
  const next = current.replace(pattern, '');
  if (next === current) {
    return { value: current, stripped: false };
  }
  if (!isValidNormalizedFacilityRemainder(next)) {
    return { value: current, stripped: false };
  }
  return { value: next, stripped: true };
}

/**
 * 施設マスター照合・返書消込用の施設名正規化関数
 * NFKC正規化・空白除去・括弧法人略称除去・機構/法人格プレフィックス除去・法人名除去を
 * 過剰除去ガード付きで適用し、照合用コア施設名を返す
 * @param {string|number|null|undefined} raw
 * @return {string}
 */
function normalizeFacilityName(raw) {
  if (raw === null || raw === undefined || raw === '') return '';

  let s = String(raw)
    // NFKC正規化（全角英数・記号→半角、半角カナ→全角カナ）
    .normalize('NFKC')
    // 前後および中間の空白除去（半角・全角スペース・タブ等）
    .replace(/[\s\u3000]+/g, '');

  if (!s) return '';

  // 先頭に医療法人・社会福祉法人等の法人格プレフィックス（またはその括弧略称）が存在したか
  let hasCorpPrefix = false;

  // 0. 括弧書きの法人・機構略称の検出と除去
  // 先頭が法人格の括弧略称 (医), (特医), (社医), (財), (福), (社福), (一社), (一財), (公社), (公財) 等の場合は法人格ありとみなす
  const leadingCorpAbbrRegex = /^\((?:医|特医|社医|医社|医財|財|一財|公財|社|一社|公社|福|社福|宗)\)/;
  if (leadingCorpAbbrRegex.test(s)) {
    const res = stripFacilityPrefixSafely(s, leadingCorpAbbrRegex);
    if (res.stripped) {
      s = res.value;
      hasCorpPrefix = true;
    }
  }

  // 文頭・文中の括弧略称 (医), (特医), (社医), (財), (独), (福), (JCHO), (NHO), (一社), (公財), (社福), (社団), (財団) 等を除去
  const bracketAbbrRemoved = s.replace(
    /\((?:医|特医|社医|医社|医財|財|一財|公財|社|一社|公社|独|独法|地独|福|社福|学|宗|社団|財団|JCHO|NHO)\)/gi,
    ''
  );
  if (isValidNormalizedFacilityRemainder(bracketAbbrRemoved)) {
    s = bracketAbbrRemoved;
  }

  // 1. 独立行政法人・地方独立行政法人・国立/公立大学法人・機構プレフィックス除去
  const publicOrgRes = stripFacilityPrefixSafely(
    s,
    /^(?:地方独立行政法人|独立行政法人|国立大学法人|公立大学法人)/
  );
  s = publicOrgRes.value;

  const agencyRes = stripFacilityPrefixSafely(
    s,
    /^(?:国立病院機構|地域医療機能推進機構|労働者健康安全機構|JCHO|NHO)/i
  );
  s = agencyRes.value;

  // 2. 医療法人・社会福祉法人等の法人格プレフィックス除去
  const corpPrefixRes = stripFacilityPrefixSafely(
    s,
    /^(?:特定医療法人|社会医療法人|医療法人社団|医療法人財団|医療法人|社会福祉法人|一般社団法人|一般財団法人|公益社団法人|公益財団法人|宗教法人)/
  );
  if (corpPrefixRes.stripped) {
    s = corpPrefixRes.value;
    hasCorpPrefix = true;
  }

  // 学校法人は法人格のみ除去（大学名への誤適用を防ぐため hasCorpPrefix は立てない）
  const schoolCorpRes = stripFacilityPrefixSafely(s, /^学校法人/);
  s = schoolCorpRes.value;

  // 「恩賜財団」は法人格プレフィックス側（社会福祉法人の後続または単独）で除去し、「済生会」は施設ブランド名として残す
  const onshiRes = stripFacilityPrefixSafely(s, /^恩賜財団/);
  s = onshiRes.value;

  // (医)社団〇〇 のような省略表記の直後に残る「社団」「財団」を除去
  if (hasCorpPrefix) {
    const subCorpRes = stripFacilityPrefixSafely(s, /^(?:社団|財団)/);
    s = subCorpRes.value;
  }

  // 3. 生活協同組合・協同組合プレフィックスはそれ自体が法人格のため単独でも除去対象とする
  // （単語単位の否定先読みにより、「医療」を含む「佐賀県医療生活協同組合」等も正しく除去）
  const coopRes = stripFacilityPrefixSafely(
    s,
    /^(?:(?!(?:病院|診療所|クリニック|医院|センター|施設)).)*?(?:生活協同組合|農業協同組合連合会|協同組合連合会|協同組合)/
  );
  s = coopRes.value;

  // 4. 法人格に続く法人名部分（〇〇会・〇〇會・〇〇堂・〇〇社団・〇〇財団、およびロコメディカル等）の除去
  // ※ 先頭に法人格プレフィックスが存在した場合のみ実行し、保護ブランド名（済生会）および汎用名称のみになるケースは保護する
  if (hasCorpPrefix && !FACILITY_PROTECTED_BRAND_PREFIX_REGEX.test(s)) {
    const corpNameRes = stripFacilityPrefixSafely(
      s,
      /^(?:(?!(?:病院|診療所|クリニック|医院|センター|施設)).)+?(?:財団|社団|会|會|堂)/
    );
    s = corpNameRes.value;

    // 例外的なカタカナ法人名プレフィックス（ロコメディカル等）
    if (!corpNameRes.stripped) {
      const katakanaCorpRes = stripFacilityPrefixSafely(s, /^(?:ロコメディカル)/);
      s = katakanaCorpRes.value;
    }
  }

  return s.trim();
}

/**
 * 施設名比較用に法人格接頭辞・法人名や空白を除去したコア名称を返す（後方互換エイリアス）
 * @param {string} name
 * @return {string}
 */
function normalizeFacilityCoreName(name) {
  return normalizeFacilityName(name);
}

/**
 * 施設マスターシートから全レコードを読み込み、メモリ上の検索リストとして返す
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet=} ss
 * @return {Array<{
 *   lookupKey: string,
 *   officialName: string,
 *   address: string,
 *   faxNumber: string,
 *   aliases: Array<string>,
 *   normalizedCandidates: Array<string>,
 *   coreCandidates: Array<string>
 * }>}
 */
function loadFacilityMasterList(ss) {
  const spreadsheet = ss || SpreadsheetApp.getActiveSpreadsheet();
  const sheet = spreadsheet.getSheetByName(SANTE_CONFIG.SHEETS.FACILITY_MASTER);
  if (!sheet) {
    Logger.log(`警告: シート「${SANTE_CONFIG.SHEETS.FACILITY_MASTER}」が見つかりません。`);
    return [];
  }

  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  if (lastRow < 2 || lastCol < 2) {
    return [];
  }

  const values = sheet.getRange(2, 1, lastRow - 1, lastCol).getValues();
  const idx = SANTE_CONFIG.FACILITY_MASTER_COLUMNS.INDEX;
  const masterList = [];

  values.forEach((row) => {
    const lookupKey = String(row[idx.LOOKUP_KEY] || '').trim();
    const officialName = String(row[idx.OFFICIAL_NAME] || '').trim();
    if (!officialName) return;

    const address = String(row[idx.ADDRESS] || '').trim();
    const faxNumber = String(row[idx.FAX_NUMBER] || '').trim();

    // E列以降のすべてのセル（およびセル内のカンマ・読点区切り）を別名リストとして展開
    const rawAliases = [];
    for (let c = idx.ALIAS_START; c < row.length; c++) {
      const cellVal = String(row[c] || '').trim();
      if (cellVal) {
        cellVal.split(/[、,，／\/]+/).forEach((part) => {
          const trimmed = part.trim();
          if (trimmed) rawAliases.push(trimmed);
        });
      }
    }

    const allNames = [officialName, ...rawAliases];
    const normalizedCandidates = allNames
      .map((n) => normalizeCompactString(n))
      .filter(Boolean);
    const coreCandidates = allNames
      .map((n) => normalizeFacilityName(n))
      .filter(Boolean);

    masterList.push({
      lookupKey,
      officialName,
      address,
      faxNumber,
      aliases: rawAliases,
      normalizedCandidates,
      coreCandidates,
    });
  });

  return masterList;
}

/**
 * 連携先施設名を施設マスターと照合し、正式名称・更新用キー・FAX番号へ解決（名寄せ）する
 * @param {string} rawFacilityName OCR抽出または手入力された施設名
 * @param {Array<Object>=} facilityMasterList 事前ロード済みの施設マスター配列（省略時は自動取得）
 * @return {{
 *   lookupKey: string,
 *   officialName: string,
 *   address: string,
 *   faxNumber: string,
 *   isMatched: boolean,
 *   matchType: 'exact'|'core'|'partial'|'none',
 *   candidates: Array<{officialName: string, lookupKey: string}>
 * }}
 */
function resolveFacility(rawFacilityName, facilityMasterList) {
  const trimmedInput = String(rawFacilityName || '').trim();
  if (!trimmedInput) {
    return {
      lookupKey: '',
      officialName: '',
      address: '',
      faxNumber: '',
      isMatched: false,
      matchType: 'none',
      candidates: [],
    };
  }

  const list = facilityMasterList || loadFacilityMasterList();
  const normInput = normalizeCompactString(trimmedInput);
  const coreInput = normalizeFacilityName(trimmedInput);

  // Step 1: 完全一致（正式名称 または 略称・別名リスト）
  for (let i = 0; i < list.length; i++) {
    const item = list[i];
    if (item.normalizedCandidates.includes(normInput)) {
      return {
        lookupKey: item.lookupKey,
        officialName: item.officialName,
        address: item.address,
        faxNumber: item.faxNumber,
        isMatched: true,
        matchType: 'exact',
        candidates: [],
      };
    }
  }

  // Step 2: 法人格を除いたコア名称での完全一致
  if (coreInput) {
    for (let i = 0; i < list.length; i++) {
      const item = list[i];
      if (item.coreCandidates.includes(coreInput)) {
        return {
          lookupKey: item.lookupKey,
          officialName: item.officialName,
          address: item.address,
          faxNumber: item.faxNumber,
          isMatched: true,
          matchType: 'core',
          candidates: [],
        };
      }
    }
  }

  // Step 3: 部分一致（2文字以上の場合のみ）
  if (coreInput.length >= 2) {
    const candidates = [];
    for (let i = 0; i < list.length; i++) {
      const item = list[i];
      const matched = item.coreCandidates.some(
        (cand) => cand.length >= 2 && (cand.includes(coreInput) || coreInput.includes(cand))
      );
      if (matched) {
        candidates.push({
          officialName: item.officialName,
          lookupKey: item.lookupKey,
        });
      }
    }
    if (candidates.length > 0) {
      return {
        lookupKey: '',
        officialName: trimmedInput,
        address: '',
        faxNumber: '',
        isMatched: false,
        matchType: 'partial',
        candidates: candidates,
      };
    }
  }

  // 未ヒット時は元の施設名を維持して返却
  return {
    lookupKey: '',
    officialName: trimmedInput,
    address: '',
    faxNumber: '',
    isMatched: false,
    matchType: 'none',
    candidates: [],
  };
}

/**
 * シートの実最大行数（getMaxRows）を超えない安全なデータ行数を返す
 * （実最大行数が startRow 未満の場合のみ必要最小限だけ拡張する）
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @param {number} startRow 1-based 開始行
 * @return {number} 1以上の安全な行数
 */
function getSafeSheetDataRowCount(sheet, startRow) {
  const safeStart = Math.max(1, Number(startRow) || 2);
  const maxRows = typeof sheet.getMaxRows === 'function' ? sheet.getMaxRows() : safeStart;
  if (maxRows >= safeStart) {
    return maxRows - safeStart + 1;
  }
  if (typeof sheet.insertRowsAfter === 'function' && maxRows >= 1) {
    sheet.insertRowsAfter(maxRows, safeStart - maxRows);
    return 1;
  }
  return 1;
}

/**
 * シートの実最大列数（getMaxColumns）が requiredCols 未満の場合のみ自動で列を追加する
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @param {number} requiredCols 必要な1-based列数
 */
function ensureSheetMinColumns(sheet, requiredCols) {
  if (!sheet || !requiredCols || typeof sheet.getMaxColumns !== 'function') return;
  const maxCols = sheet.getMaxColumns();
  if (maxCols < requiredCols && typeof sheet.insertColumnsAfter === 'function' && maxCols >= 1) {
    sheet.insertColumnsAfter(maxCols, requiredCols - maxCols);
  }
}

/**
 * 年度別台帳シートにヘッダー装飾（#0F4C5C）、行列スクロール固定（1行目・5列目E列まで）、
 * 全選択肢列（F/G/L/M/N/Q/S列）のプルダウン入力規則、およびN列・Q列の条件付き書式ルールを適用する
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 */
function applyLedgerSheetFormatting(sheet) {
  if (!sheet) return;

  const headers = SANTE_CONFIG.LEDGER_COLUMNS.HEADERS;
  ensureSheetMinColumns(sheet, headers.length);
  const headerRange = sheet.getRange(1, 1, 1, headers.length);

  // ヘッダーが未設定の場合は見出し文字列をセット
  const firstCellVal = String(sheet.getRange(1, 1).getValue() || '').trim();
  if (!firstCellVal) {
    headerRange.setValues([headers]);
  }

  // 既存の18列台帳に対しても、S1（19列目）が空欄なら「紹介先診療科」ヘッダーを非破壊補完する
  const colNum = SANTE_CONFIG.LEDGER_COLUMNS.COL_NUM;
  const referralDeptCol = colNum.REFERRAL_DEPT; // 19 (S列)
  const s1Cell = sheet.getRange(1, referralDeptCol);
  if (!String(s1Cell.getValue() || '').trim()) {
    s1Cell.setValue(headers[SANTE_CONFIG.LEDGER_COLUMNS.INDEX.REFERRAL_DEPT]);
  }

  // A1:S1 ヘッダー装飾（ディープティール #0F4C5C / 白太字 / 中央揃え）
  headerRange
    .setBackground('#0F4C5C')
    .setFontColor('#FFFFFF')
    .setFontWeight('bold')
    .setHorizontalAlignment('center');

  // 1行目（ヘッダー）と A〜E列（5列目: 患者氏名まで）を常時スクロール固定
  sheet.setFrozenRows(1);
  sheet.setFrozenColumns(5);

  // シート実最大行数を超えない安全な範囲（2行目〜getMaxRows()）へ各選択肢プルダウンを設定
  const dataRowCount = getSafeSheetDataRowCount(sheet, 2);
  const buildListRule = (values) =>
    SpreadsheetApp.newDataValidation().requireValueInList(values, true).setAllowInvalid(true).build();

  // F列（連携フェーズ: 台帳登録対象の前方・後方の2択のみに限定）
  sheet
    .getRange(2, colNum.PHASE, dataRowCount, 1)
    .setDataValidation(
      buildListRule([SANTE_CONFIG.PHASES.FORWARD, SANTE_CONFIG.PHASES.BACKWARD])
    );

  // G列（受入・送出形態: 3択）
  const visitTypeList = [SANTE_CONFIG.VISIT_TYPES.OUTPATIENT, SANTE_CONFIG.VISIT_TYPES.INPATIENT];
  if (SANTE_CONFIG.VISIT_TYPES.EXAM) visitTypeList.push(SANTE_CONFIG.VISIT_TYPES.EXAM);
  sheet.getRange(2, colNum.VISIT_TYPE, dataRowCount, 1).setDataValidation(buildListRule(visitTypeList));

  // L列（当院担当診療科: 5択）
  sheet
    .getRange(2, colNum.OUR_DEPT, dataRowCount, 1)
    .setDataValidation(buildListRule(SANTE_CONFIG.KINTONE.OUR_DEPT_OPTIONS));

  // M列（担当医師: 13名）
  sheet
    .getRange(2, colNum.OUR_DOCTOR, dataRowCount, 1)
    .setDataValidation(buildListRule(SANTE_CONFIG.KINTONE.OUR_DOCTOR_OPTIONS));

  // S列（紹介先診療科: 7択、既存 A〜R列のデータには一切触らない）
  sheet
    .getRange(2, referralDeptCol, dataRowCount, 1)
    .setDataValidation(buildListRule(SANTE_CONFIG.KINTONE.REFERRAL_DEPT_OPTIONS));

  // Q列（FAX送信状況: 3択・未送信ハイライト条件付き書式）
  const faxStatusCol = colNum.FAX_STATUS; // 17 (Q列)
  const replyStatusCol = colNum.REPLY_STATUS; // 14 (N列)
  const faxStatusRange = sheet.getRange(2, faxStatusCol, dataRowCount, 1);
  faxStatusRange.setDataValidation(
    buildListRule([
      SANTE_CONFIG.FAX_STATUS.UNSENT,
      SANTE_CONFIG.FAX_STATUS.SENT,
      SANTE_CONFIG.FAX_STATUS.NOT_REQUIRED,
    ])
  );

  const unsentFaxRule = SpreadsheetApp.newConditionalFormatRule()
    .whenTextEqualTo(SANTE_CONFIG.FAX_STATUS.UNSENT)
    .setBackground('#FFF2CC')
    .setRanges([faxStatusRange])
    .build();

  // N列（返書ステータス: 4択・条件付き書式設定）
  const statusRange = sheet.getRange(2, replyStatusCol, dataRowCount, 1);
  statusRange.setDataValidation(
    buildListRule([
      SANTE_CONFIG.REPLY_STATUS.UNCREATED,
      SANTE_CONFIG.REPLY_STATUS.COMPLETED,
      SANTE_CONFIG.REPLY_STATUS.NOT_REQUIRED,
      SANTE_CONFIG.REPLY_STATUS.NOT_APPLICABLE,
    ])
  );

  const uncreatedRule = SpreadsheetApp.newConditionalFormatRule()
    .whenTextEqualTo(SANTE_CONFIG.REPLY_STATUS.UNCREATED)
    .setBackground('#F4CCCC')
    .setRanges([statusRange])
    .build();

  const completedRule = SpreadsheetApp.newConditionalFormatRule()
    .whenTextEqualTo(SANTE_CONFIG.REPLY_STATUS.COMPLETED)
    .setBackground('#D9EAD3')
    .setRanges([statusRange])
    .build();

  const notRequiredRule = SpreadsheetApp.newConditionalFormatRule()
    .whenTextEqualTo(SANTE_CONFIG.REPLY_STATUS.NOT_REQUIRED)
    .setBackground('#E6E6E6')
    .setRanges([statusRange])
    .build();

  // 既存の他列ルールは維持しつつ、N列・Q列の重複ルールを防いで設定
  const existingRules = sheet.getConditionalFormatRules() || [];
  const filteredRules = existingRules.filter((rule) => {
    const ranges = rule.getRanges();
    return !ranges.some(
      (r) => r.getColumn() === replyStatusCol || r.getColumn() === faxStatusCol
    );
  });

  filteredRules.push(uncreatedRule, completedRule, notRequiredRule, unsentFaxRule);
  sheet.setConditionalFormatRules(filteredRules);
}

/**
 * 指定された会計年度の台帳シートを取得する（存在しない場合は新規作成・ヘッダー初期化する）
 * @param {number=} fiscalYear 会計年度（例: 2026）
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet=} ss
 * @param {boolean=} forceFormat 既存シートにも強制的にUI固定・条件付き書式を再適用するか
 * @return {GoogleAppsScript.Spreadsheet.Sheet}
 */
function getOrCreateLedgerSheet(fiscalYear, ss, forceFormat) {
  const spreadsheet = ss || SpreadsheetApp.getActiveSpreadsheet();
  const sheetName = getLedgerSheetName(fiscalYear);
  let sheet = spreadsheet.getSheetByName(sheetName);

  if (!sheet) {
    sheet = spreadsheet.insertSheet(sheetName);
    applyLedgerSheetFormatting(sheet);
  } else if (forceFormat) {
    applyLedgerSheetFormatting(sheet);
  }

  return sheet;
}

/**
 * 照合対象となる年度別台帳シート群（当年度＋存在する場合は前年度）を取得する
 * @param {string|Date=} baseDate
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet=} ss
 * @return {Array<{sheet: GoogleAppsScript.Spreadsheet.Sheet, fiscalYear: number, sheetName: string}>}
 */
function getCandidateLedgerSheets(baseDate, ss) {
  const spreadsheet = ss || SpreadsheetApp.getActiveSpreadsheet();
  const currentFy = getFiscalYear(baseDate);
  const prevFy = currentFy - 1;
  const result = [];

  // 当年度台帳（存在しない場合は自動生成）
  const currentSheet = getOrCreateLedgerSheet(currentFy, spreadsheet);
  result.push({
    sheet: currentSheet,
    fiscalYear: currentFy,
    sheetName: currentSheet.getName(),
  });

  // 前年度台帳（シートが存在する場合のみ参照対象に追加）
  const prevSheetName = getLedgerSheetName(prevFy);
  const prevSheet = spreadsheet.getSheetByName(prevSheetName);
  if (prevSheet) {
    result.push({
      sheet: prevSheet,
      fiscalYear: prevFy,
      sheetName: prevSheetName,
    });
  }

  return result;
}

/**
 * 【ロック1: 患者特定】
 * 患者IDが一致（ID空欄時はスペース除去後の患者氏名が一致）するかを判定する
 * @param {string} inputPatientId
 * @param {string} inputPatientName
 * @param {string} ledgerPatientId
 * @param {string} ledgerPatientName
 * @return {boolean}
 */
function isLock1PatientMatched(inputPatientId, inputPatientName, ledgerPatientId, ledgerPatientName) {
  const normInputId = normalizeCompactString(inputPatientId);
  const normLedgerId = normalizeCompactString(ledgerPatientId);

  // 両方に患者IDが存在する場合は患者IDで判定（先頭ゼロ有無の揺れも許容）
  if (normInputId !== '' && normLedgerId !== '') {
    if (normInputId === normLedgerId) return true;
    const strippedInput = normInputId.replace(/^0+/, '');
    const strippedLedger = normLedgerId.replace(/^0+/, '');
    return strippedInput !== '' && strippedInput === strippedLedger;
  }

  // いずれかの患者IDが空欄の場合はスペース除去後の患者氏名で判定
  const normInputName = normalizeCompactString(inputPatientName);
  const normLedgerName = normalizeCompactString(ledgerPatientName);
  if (!normInputName || !normLedgerName) return false;

  return normInputName === normLedgerName;
}

/**
 * 【ロック2: 施設特定】
 * 名寄せ後の連携先施設名が完全一致（lookupKeyまたはコア名）するかを判定する
 * @param {{lookupKey: string, officialName: string}} inputFacility
 * @param {string} ledgerLookupKey
 * @param {string} ledgerFacilityName
 * @param {Array<Object>} facilityMasterList
 * @return {boolean}
 */
function isLock2FacilityMatched(inputFacility, ledgerLookupKey, ledgerFacilityName, facilityMasterList) {
  const normLedgerKey = normalizeCompactString(ledgerLookupKey);
  const normInputKey = normalizeCompactString(inputFacility.lookupKey);

  // 更新用キーが双方に存在し一致すれば確定一致
  if (normInputKey && normLedgerKey && normInputKey === normLedgerKey) {
    return true;
  }

  // 台帳側の施設名も施設マスターで名寄せ解決した上で比較
  const ledgerResolved = resolveFacility(ledgerFacilityName, facilityMasterList);
  if (
    normInputKey &&
    ledgerResolved.lookupKey &&
    normInputKey === normalizeCompactString(ledgerResolved.lookupKey)
  ) {
    return true;
  }

  const coreInput = normalizeFacilityName(inputFacility.officialName);
  const coreLedger = normalizeFacilityName(ledgerResolved.officialName || ledgerFacilityName);

  if (!coreInput || !coreLedger) return false;
  return coreInput === coreLedger;
}

/**
 * 医師名文字列をスペース除去後、`・` `、` `,` `／` `/` で分割し、敬称を除去した配列にする
 * @param {string} rawDoctorStr
 * @return {Array<string>}
 */
function splitAndNormalizeDoctors(rawDoctorStr) {
  const compact = normalizeCompactString(rawDoctorStr);
  if (!compact) return [];

  return compact
    .split(/[・、,，／\/]+/)
    .map((token) => {
      // 末尾の敬称・役職（「先生」「医師」「Dr.」等）を除去したコア医師名も抽出
      const stripped = token
        .replace(/^(Dr\.?|Ｄｒ\.?)/i, '')
        .replace(/(先生|医師|院長|副院長|部長|医長|科長|教授|准教授)$/, '');
      return stripped || token;
    })
    .filter(Boolean);
}

/**
 * 【ロック3: 医師名の「含む」部分一致・連名対応】
 * 台帳側の連携先医師名と今回抽出された連携先医師名について、スペース除去後、
 * `・` `、` `,` `／` `/` で分割した配列同士を比較し、いずれかの医師名が部分一致（includes）していれば一致とみなす
 * @param {string} inputDoctorStr
 * @param {string} ledgerDoctorStr
 * @return {boolean}
 */
function isLock3DoctorMatched(inputDoctorStr, ledgerDoctorStr) {
  const inputDoctors = splitAndNormalizeDoctors(inputDoctorStr);
  const ledgerDoctors = splitAndNormalizeDoctors(ledgerDoctorStr);

  if (inputDoctors.length === 0 || ledgerDoctors.length === 0) {
    return false;
  }

  return ledgerDoctors.some((ledgerDoc) =>
    inputDoctors.some(
      (inputDoc) => ledgerDoc.includes(inputDoc) || inputDoc.includes(ledgerDoc)
    )
  );
}

/**
 * 【ロック4: 未返書状態】
 * 連携フェーズが「前方（紹介・受入）」であり、返書日が空欄かつ
 * 返書ステータスが完了系（作成・送付完了 / 返書不要（医師判断） / 対象外）ではない（未作成または空欄）かを判定する
 * @param {string} ledgerPhase
 * @param {string} ledgerReplyStatus
 * @param {string|Date} ledgerReplyDate
 * @return {boolean}
 */
function isLock4UnrepliedForward(ledgerPhase, ledgerReplyStatus, ledgerReplyDate) {
  const phaseStr = String(ledgerPhase || '').trim();
  const isForward =
    phaseStr === SANTE_CONFIG.PHASES.FORWARD || phaseStr.startsWith('前方');
  if (!isForward) {
    return false;
  }

  const replyDateStr = formatDateYMD(ledgerReplyDate);
  if (replyDateStr !== '') {
    return false;
  }

  const statusStr = String(ledgerReplyStatus || '').trim();
  if (
    statusStr === SANTE_CONFIG.REPLY_STATUS.COMPLETED ||
    statusStr === SANTE_CONFIG.REPLY_STATUS.NOT_REQUIRED ||
    statusStr === SANTE_CONFIG.REPLY_STATUS.NOT_APPLICABLE ||
    statusStr.startsWith(SANTE_CONFIG.REPLY_STATUS.NOT_APPLICABLE)
  ) {
    return false;
  }

  return statusStr === SANTE_CONFIG.REPLY_STATUS.UNCREATED || statusStr === '';
}

/**
 * 18行目（🎯 返書消込ターゲットID）の表示文字列を生成する
 * フォーマット: `kintone#<レコードID> (<受診日>受診分)`
 * （台帳ソート後もズレないよう行番号は含めない）
 * @param {string|number} kintoneRecordId
 * @param {number|string=} ledgerRowNumber 後方互換用の任意引数（2引数呼び出し時は visitDate として解釈）
 * @param {string=} visitDate
 * @return {string}
 */
function formatTargetRecordInfo(kintoneRecordId, ledgerRowNumber, visitDate) {
  const recId = String(kintoneRecordId || '').trim();
  const rawDate = visitDate !== undefined ? visitDate : typeof ledgerRowNumber === 'string' ? ledgerRowNumber : '';
  const dateStr = formatDateYMD(rawDate) || '日付不明';
  return `kintone#${recId} (${dateStr}受診分)`;
}

/**
 * 18行目（🎯 返書消込ターゲットID）の文字列をパースし、消込に必要な識別子を抽出する
 * 新書式 `kintone#<ID> (<受診日>受診分)` および旧書式 `kintone#<ID> / 台帳#<行番号> (<受診日>受診分)` の両対応
 * @param {string} targetInfoStr
 * @return {{
 *   kintoneRecordId: string,
 *   ledgerRowNumber: number,
 *   visitDate: string,
 *   fiscalYear: number
 * }|null}
 */
function parseTargetRecordInfo(targetInfoStr) {
  const str = String(targetInfoStr || '').trim();
  if (!str) return null;

  const kintoneMatch = str.match(/kintone#(\d+)/i);
  const ledgerMatch = str.match(/台帳#(\d+)/);
  const dateMatch = str.match(/\((\d{4}-\d{2}-\d{2})受診分\)/);

  if (!kintoneMatch) {
    return null;
  }

  const visitDate = dateMatch ? dateMatch[1] : '';
  const fiscalYear = visitDate ? getFiscalYear(visitDate) : getFiscalYear();

  return {
    kintoneRecordId: kintoneMatch[1],
    ledgerRowNumber: ledgerMatch ? parseInt(ledgerMatch[1], 10) : 0,
    visitDate: visitDate,
    fiscalYear: fiscalYear,
  };
}

/**
 * 5重ロック候補のソート比較関数:
 * 1. 返書日 >= 前方受診日（または同日）を満たす候補を優先
 * 2. 受診日が最も新しい行を優先（ロック5: 最新優先）
 * 3. 同日の場合は行番号が大きい方を優先
 * @param {{visitDate: string, ledgerRowNumber: number}} a
 * @param {{visitDate: string, ledgerRowNumber: number}} b
 * @param {string} replyVisitDateYMD
 * @return {number}
 */
function compareFiveLockCandidates(a, b, replyVisitDateYMD) {
  const aEligible = Boolean(a.visitDate) && (!replyVisitDateYMD || a.visitDate <= replyVisitDateYMD);
  const bEligible = Boolean(b.visitDate) && (!replyVisitDateYMD || b.visitDate <= replyVisitDateYMD);
  if (aEligible !== bEligible) {
    return aEligible ? -1 : 1;
  }
  if (a.visitDate !== b.visitDate) {
    return b.visitDate.localeCompare(a.visitDate);
  }
  return b.ledgerRowNumber - a.ledgerRowNumber;
}

/**
 * 【要件A: 5重ロック自動照合】
 * 連携フェーズが「返書（経過・結果報告）」または「後方（逆紹介・送出）」のデータについて、
 * 年度別台帳（当年度＋必要に応じて前年度）から5重ロック条件をすべて満たす最新受診日の行を検索する。
 * 複数候補がある場合は「返書日 >= 前方受診日（同日含む）」を優先し、
 * 完全一致が見つからない場合はロック1・4のみ一致した部分候補（施設/医師名要確認）と
 * 前方レコード不在を区別して返却する。
 *
 * @param {{
 *   visitDate: string,
 *   patientId: string,
 *   patientName: string,
 *   phase: string,
 *   facilityName: string,
 *   facilityDoctor: string,
 *   lookupKey?: string
 * }} inputRecord
 * @param {Array<Object>=} facilityMasterList
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet=} ss
 * @return {{
 *   matched: boolean,
 *   kintoneRecordId: string,
 *   ledgerRowNumber: number,
 *   ledgerSheetName: string,
 *   visitDate: string,
 *   formattedTargetInfo: string,
 *   unmatchedReason: ''|'candidate_mismatch'|'no_forward_record',
 *   partialCandidates: Array<{
 *     kintoneRecordId: string,
 *     ledgerRowNumber: number,
 *     ledgerSheetName: string,
 *     visitDate: string,
 *     facilityName: string,
 *     facilityDoctor: string,
 *     lock2Matched: boolean,
 *     lock3Matched: boolean
 *   }>
 * }}
 */
function findFiveLockTarget(inputRecord, facilityMasterList, ss) {
  const emptyResult = {
    matched: false,
    kintoneRecordId: '',
    ledgerRowNumber: 0,
    ledgerSheetName: '',
    visitDate: '',
    formattedTargetInfo: '',
    unmatchedReason: '',
    partialCandidates: [],
  };

  const phase = String(inputRecord.phase || '').trim();
  const isTargetPhase =
    phase === SANTE_CONFIG.PHASES.REPLY ||
    phase === SANTE_CONFIG.PHASES.BACKWARD ||
    phase.startsWith('返書') ||
    phase.startsWith('後方');

  if (!isTargetPhase) {
    return emptyResult;
  }

  // 受診日が空または未確定の場合は今日の日付で照合せずスキップする
  const validVisitDate = normalizeValidVisitDateYMD(inputRecord.visitDate);
  if (!validVisitDate) {
    return emptyResult;
  }

  const masterList = facilityMasterList || loadFacilityMasterList(ss);
  const resolvedInputFacility = resolveFacility(inputRecord.facilityName, masterList);
  if (inputRecord.lookupKey && !resolvedInputFacility.lookupKey) {
    resolvedInputFacility.lookupKey = inputRecord.lookupKey;
  }

  const candidateSheets = getCandidateLedgerSheets(inputRecord.visitDate, ss);
  const idx = SANTE_CONFIG.LEDGER_COLUMNS.INDEX;
  const matchedCandidates = [];
  const partialCandidates = [];

  candidateSheets.forEach(({ sheet, sheetName }) => {
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) return;

    const values = sheet
      .getRange(2, 1, lastRow - 1, SANTE_CONFIG.LEDGER_COLUMNS.HEADERS.length)
      .getValues();

    for (let i = 0; i < values.length; i++) {
      const row = values[i];
      const sheetRowNumber = i + 2; // 2行目開始

      const ledgerKintoneId = String(row[idx.KINTONE_RECORD_ID] || '').trim();
      const ledgerVisitDate = formatDateYMD(row[idx.VISIT_DATE]);
      const ledgerPatientId = String(row[idx.PATIENT_ID] || '').trim();
      const ledgerPatientName = String(row[idx.PATIENT_NAME] || '').trim();
      const ledgerPhase = String(row[idx.PHASE] || '').trim();
      const ledgerLookupKey = String(row[idx.LOOKUP_KEY] || '').trim();
      const ledgerFacilityName = String(row[idx.FACILITY_NAME] || '').trim();
      const ledgerFacilityDoctor = String(row[idx.FACILITY_DOCTOR] || '').trim();
      const ledgerReplyStatus = String(row[idx.REPLY_STATUS] || '').trim();
      const ledgerReplyDate = row[idx.REPLY_DATE];

      // ロック4（未返書状態 ＆ 前方紹介レコード）を先に判定して高速フィルタリング
      if (!isLock4UnrepliedForward(ledgerPhase, ledgerReplyStatus, ledgerReplyDate)) {
        continue;
      }

      // ロック1（患者特定: 患者ID一致 または スペース除去後の患者氏名一致）
      if (
        !isLock1PatientMatched(
          inputRecord.patientId,
          inputRecord.patientName,
          ledgerPatientId,
          ledgerPatientName
        )
      ) {
        continue;
      }

      // ロック2（施設特定: lookupKey または normalizeFacilityName 完全一致。部分一致は許可しない）
      const lock2Matched = isLock2FacilityMatched(
        resolvedInputFacility,
        ledgerLookupKey,
        ledgerFacilityName,
        masterList
      );

      // ロック3（医師名の「含む」部分一致・連名対応）
      const lock3Matched = isLock3DoctorMatched(
        inputRecord.facilityDoctor,
        ledgerFacilityDoctor
      );

      if (lock2Matched && lock3Matched) {
        matchedCandidates.push({
          kintoneRecordId: ledgerKintoneId,
          ledgerRowNumber: sheetRowNumber,
          ledgerSheetName: sheetName,
          visitDate: ledgerVisitDate,
        });
      } else {
        partialCandidates.push({
          kintoneRecordId: ledgerKintoneId,
          ledgerRowNumber: sheetRowNumber,
          ledgerSheetName: sheetName,
          visitDate: ledgerVisitDate,
          facilityName: ledgerFacilityName,
          facilityDoctor: ledgerFacilityDoctor,
          lock2Matched: lock2Matched,
          lock3Matched: lock3Matched,
        });
      }
    }
  });

  if (matchedCandidates.length === 0) {
    if (partialCandidates.length > 0) {
      partialCandidates.sort((a, b) => compareFiveLockCandidates(a, b, validVisitDate));
      return {
        ...emptyResult,
        unmatchedReason: 'candidate_mismatch',
        partialCandidates: partialCandidates,
      };
    }
    return {
      ...emptyResult,
      unmatchedReason: 'no_forward_record',
      partialCandidates: [],
    };
  }

  // ロック5（最新優先 ＋ 返書日 >= 前方受診日優先）
  matchedCandidates.sort((a, b) => compareFiveLockCandidates(a, b, validVisitDate));

  const best = matchedCandidates[0];
  return {
    matched: true,
    kintoneRecordId: best.kintoneRecordId,
    ledgerRowNumber: best.ledgerRowNumber,
    ledgerSheetName: best.ledgerSheetName,
    visitDate: best.visitDate,
    formattedTargetInfo: formatTargetRecordInfo(
      best.kintoneRecordId,
      best.ledgerRowNumber,
      best.visitDate
    ),
    unmatchedReason: '',
    partialCandidates: [],
  };
}

/**
 * 新規登録（前方・後方）の重複登録ガード:
 * 既存台帳（当年度＋前年度）に同一の
 * 「患者ID（先頭ゼロ除去・半角正規化、空欄時は空白除去後の患者氏名） × 受診日 × 連携フェーズ × normalizeFacilityName(施設名)」
 * が存在するかを検索する
 *
 * @param {{
 *   visitDate: string,
 *   patientId: string,
 *   patientName: string,
 *   phase: string,
 *   facilityName: string
 * }} record
 * @param {Array<Object>=} facilityMasterList
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet=} ss
 * @return {{
 *   isDuplicate: boolean,
 *   kintoneRecordId: string,
 *   ledgerRowNumber: number,
 *   ledgerSheetName: string
 * }}
 */
function findDuplicateLedgerRecord(record, facilityMasterList, ss) {
  const emptyResult = {
    isDuplicate: false,
    kintoneRecordId: '',
    ledgerRowNumber: 0,
    ledgerSheetName: '',
  };

  if (!record) return emptyResult;

  const inputVisitDate = normalizeValidVisitDateYMD(record.visitDate);
  const inputPhase = String(record.phase || '').trim();
  if (!inputVisitDate || !inputPhase) {
    return emptyResult;
  }

  const masterList = facilityMasterList || loadFacilityMasterList(ss);
  const resolvedInput = resolveFacility(record.facilityName, masterList);
  const inputCoreFacility = normalizeFacilityName(
    resolvedInput.matchType === 'partial'
      ? record.facilityName
      : resolvedInput.officialName || record.facilityName
  );
  if (!inputCoreFacility) {
    return emptyResult;
  }

  const candidateSheets = getCandidateLedgerSheets(inputVisitDate, ss);
  const idx = SANTE_CONFIG.LEDGER_COLUMNS.INDEX;

  for (let sIdx = 0; sIdx < candidateSheets.length; sIdx++) {
    const { sheet, sheetName } = candidateSheets[sIdx];
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) continue;

    const values = sheet
      .getRange(2, 1, lastRow - 1, SANTE_CONFIG.LEDGER_COLUMNS.HEADERS.length)
      .getValues();

    for (let i = 0; i < values.length; i++) {
      const row = values[i];
      const ledgerVisitDate = normalizeValidVisitDateYMD(row[idx.VISIT_DATE]);
      if (ledgerVisitDate !== inputVisitDate) continue;

      const ledgerPhase = String(row[idx.PHASE] || '').trim();
      if (ledgerPhase !== inputPhase) continue;

      const ledgerPatientId = String(row[idx.PATIENT_ID] || '').trim();
      const ledgerPatientName = String(row[idx.PATIENT_NAME] || '').trim();
      if (
        !isLock1PatientMatched(
          record.patientId,
          record.patientName,
          ledgerPatientId,
          ledgerPatientName
        )
      ) {
        continue;
      }

      const ledgerFacilityName = String(row[idx.FACILITY_NAME] || '').trim();
      const ledgerResolved = resolveFacility(ledgerFacilityName, masterList);
      const ledgerCoreFacility = normalizeFacilityName(
        ledgerResolved.matchType === 'partial'
          ? ledgerFacilityName
          : ledgerResolved.officialName || ledgerFacilityName
      );
      if (!ledgerCoreFacility || ledgerCoreFacility !== inputCoreFacility) {
        continue;
      }

      return {
        isDuplicate: true,
        kintoneRecordId: String(row[idx.KINTONE_RECORD_ID] || '').trim(),
        ledgerRowNumber: i + 2,
        ledgerSheetName: sheetName,
      };
    }
  }

  return emptyResult;
}

/**
 * 年度別連携台帳シートのデータ行（A2:R<lastRow>）を
 * C列（受診日）昇順 → A列（kintoneレコードID）昇順で並び替える
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @return {boolean} ソートを実施した場合 true
 */
function sortLedgerSheetByVisitDate(sheet) {
  if (!sheet) return false;
  const lastRow = sheet.getLastRow();
  if (lastRow < 3) return false;

  const numCols = SANTE_CONFIG.LEDGER_COLUMNS.HEADERS.length; // 19 (A〜S列)
  const idx = SANTE_CONFIG.LEDGER_COLUMNS.INDEX;
  const dataRange = sheet.getRange(2, 1, lastRow - 1, numCols);
  const rows = dataRange.getValues();

  rows.sort((a, b) => {
    const dateA = formatDateYMD(a[idx.VISIT_DATE]);
    const dateB = formatDateYMD(b[idx.VISIT_DATE]);
    if (!dateA && dateB) return 1;
    if (dateA && !dateB) return -1;
    if (dateA !== dateB) {
      return dateA.localeCompare(dateB);
    }

    const idStrA = String(
      a[idx.KINTONE_RECORD_ID] !== undefined && a[idx.KINTONE_RECORD_ID] !== null
        ? a[idx.KINTONE_RECORD_ID]
        : ''
    ).trim();
    const idStrB = String(
      b[idx.KINTONE_RECORD_ID] !== undefined && b[idx.KINTONE_RECORD_ID] !== null
        ? b[idx.KINTONE_RECORD_ID]
        : ''
    ).trim();
    const idNumA = /^\d+$/.test(idStrA) ? parseInt(idStrA, 10) : NaN;
    const idNumB = /^\d+$/.test(idStrB) ? parseInt(idStrB, 10) : NaN;
    if (!isNaN(idNumA) && !isNaN(idNumB) && idNumA !== idNumB) {
      return idNumA - idNumB;
    }
    return idStrA.localeCompare(idStrB);
  });

  dataRange.setValues(rows);
  return true;
}

/**
 * 年度別台帳タブの最下行へ新規登録レコード群を一括追記し、受診日昇順で自動ソートする
 * @param {Array<{
 *   kintoneRecordId: string,
 *   registeredAt: string,
 *   visitDate: string,
 *   patientId: string,
 *   patientName: string,
 *   phase: string,
 *   visitType: string,
 *   lookupKey: string,
 *   facilityName: string,
 *   facilityDept: string,
 *   facilityDoctor: string,
 *   ourDept: string,
 *   ourDoctor: string,
 *   replyStatus: string,
 *   replyDate: string,
 *   firstReportUrl: string,
 *   faxStatus: string,
 *   remarks: string
 * }>} recordsToAppend
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet=} ss
 * @return {Array<{sheetName: string, rowNumber: number, kintoneRecordId: string}>}
 */
function appendRecordsToLedger(recordsToAppend, ss) {
  if (!recordsToAppend || recordsToAppend.length === 0) {
    return [];
  }

  const spreadsheet = ss || SpreadsheetApp.getActiveSpreadsheet();
  // 会計年度ごとにグループ化して一括追記（受診日が空のレコードは台帳行を作らない）
  const groupedByFy = {};
  recordsToAppend.forEach((rec) => {
    const validVisitDate = normalizeValidVisitDateYMD(rec.visitDate);
    if (!validVisitDate) return;
    const fy = getFiscalYear(validVisitDate);
    if (!groupedByFy[fy]) {
      groupedByFy[fy] = [];
    }
    groupedByFy[fy].push(rec);
  });

  const appendedMeta = [];

  Object.keys(groupedByFy).forEach((fyKey) => {
    const fy = parseInt(fyKey, 10);
    const sheet = getOrCreateLedgerSheet(fy, spreadsheet);
    const sheetName = sheet.getName();
    const startRow = sheet.getLastRow() + 1;
    const group = groupedByFy[fyKey];

    const rowValues = group.map((rec, idx) => {
      appendedMeta.push({
        sheetName: sheetName,
        rowNumber: startRow + idx,
        kintoneRecordId: rec.kintoneRecordId,
      });

      // kintone POST 側（buildKintonePostRecordPayload）と完全に一致するよう、
      // 台帳追記側でも担当診療科・担当医師を正規化し、退避メモをR列（備考・連絡事項）へ重複なく反映する
      const normalizedOur =
        typeof normalizeOurDeptAndDoctor === 'function'
          ? normalizeOurDeptAndDoctor(rec.ourDept, rec.ourDoctor, '', rec.remarks)
          : { dept: rec.ourDept || '', doctor: rec.ourDoctor || '', extraNote: '' };
      const finalRemarks =
        typeof mergeExtraNoteIntoRemarks === 'function'
          ? mergeExtraNoteIntoRemarks(rec.remarks, normalizedOur.extraNote)
          : String(rec.remarks || '').trim();
      const normalizedReferralDept =
        typeof normalizeReferralDeptOption === 'function'
          ? normalizeReferralDeptOption(rec.referralDept, rec.phase)
          : '';

      return [
        rec.kintoneRecordId,
        rec.registeredAt || formatDateTimeNow(),
        rec.visitDate,
        rec.patientId,
        rec.patientName,
        rec.phase,
        rec.visitType,
        rec.lookupKey,
        rec.facilityName,
        rec.facilityDept,
        rec.facilityDoctor,
        normalizedOur.dept,
        normalizedOur.doctor,
        rec.replyStatus,
        rec.replyDate,
        rec.firstReportUrl,
        rec.faxStatus,
        finalRemarks,
        normalizedReferralDept,
      ];
    });

    sheet
      .getRange(startRow, 1, rowValues.length, SANTE_CONFIG.LEDGER_COLUMNS.HEADERS.length)
      .setValues(rowValues);

    // 追記直後に受診日昇順 → kintoneレコードID昇順で自動並び替え
    sortLedgerSheetByVisitDate(sheet);
  });

  return appendedMeta;
}

/**
 * 年度別台帳の該当レコード（A列の kintoneレコードID 動的検索）の返書ステータス・返書日を更新する
 * （台帳ソート後も安全に一致行を特定するため、常時 A列の kintoneレコードID 検索で更新行を決定する）
 * @param {Array<{
 *   kintoneRecordId: string,
 *   ledgerRowNumber?: number,
 *   fiscalYear: number,
 *   replyDate: string
 * }>} updates
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet=} ss
 * @return {number} 更新成功行数
 */
function updateLedgerReplyRecords(updates, ss) {
  if (!updates || updates.length === 0) return 0;

  const spreadsheet = ss || SpreadsheetApp.getActiveSpreadsheet();
  const colNum = SANTE_CONFIG.LEDGER_COLUMNS.COL_NUM;
  let updatedCount = 0;

  updates.forEach((upd) => {
    const targetId = String(upd.kintoneRecordId || '').trim();
    if (!targetId) return;

    const candidateSheets = [];
    const primarySheet = getOrCreateLedgerSheet(upd.fiscalYear, spreadsheet);
    if (primarySheet) candidateSheets.push(primarySheet);
    if (upd.fiscalYear) {
      const prevSheet = spreadsheet.getSheetByName(getLedgerSheetName(upd.fiscalYear - 1));
      if (prevSheet) candidateSheets.push(prevSheet);
    }

    let matchedSheet = null;
    let targetRow = 0;

    for (let s = 0; s < candidateSheets.length; s++) {
      const sheet = candidateSheets[s];
      const lastRow = sheet.getLastRow();
      if (lastRow < 2) continue;

      const idValues = sheet
        .getRange(2, colNum.KINTONE_RECORD_ID, lastRow - 1, 1)
        .getValues();
      for (let i = 0; i < idValues.length; i++) {
        if (String(idValues[i][0] || '').trim() === targetId) {
          matchedSheet = sheet;
          targetRow = i + 2;
          break;
        }
      }
      if (targetRow >= 2) break;
    }

    if (matchedSheet && targetRow >= 2) {
      // N列(14): 返書ステータス = "作成・送付完了", O列(15): 返書日 = 今回の日付
      matchedSheet
        .getRange(targetRow, colNum.REPLY_STATUS, 1, 2)
        .setValues([[SANTE_CONFIG.REPLY_STATUS.COMPLETED, upd.replyDate]]);
      updatedCount++;
    } else {
      Logger.log(
        `警告: 台帳上で消込対象レコードが見つかりませんでした (kintone#${targetId})`
      );
    }
  });

  return updatedCount;
}

/**
 * 施設マスター1行の E列以降（略称・別名列）から別名トークン配列を抽出する
 * @param {Array<*>} row
 * @param {number} aliasStartIdx
 * @return {Array<string>}
 */
function splitFacilityAliasesFromCells(row, aliasStartIdx) {
  const aliases = [];
  if (!Array.isArray(row)) return aliases;
  for (let c = aliasStartIdx; c < row.length; c++) {
    const cellVal = String(row[c] !== undefined && row[c] !== null ? row[c] : '').trim();
    if (!cellVal) continue;
    cellVal.split(/[、,，／\/]+/).forEach((part) => {
      const trimmed = part.trim();
      if (trimmed) aliases.push(trimmed);
    });
  }
  return aliases;
}

/**
 * 複数の別名配列を出現順を維持しつつ正規化一致で重複排除マージする
 * @param {Array<string>} baseAliases
 * @param {Array<string>} extraAliases
 * @return {Array<string>}
 */
function mergeAliasListsDedup(baseAliases, extraAliases) {
  const result = [];
  const seen = new Set();
  const appendList = (list) => {
    (list || []).forEach((raw) => {
      const trimmed = String(raw || '').trim();
      if (!trimmed) return;
      const norm = normalizeCompactString(trimmed);
      if (!norm || seen.has(norm)) return;
      seen.add(norm);
      result.push(trimmed);
    });
  };
  appendList(baseAliases);
  appendList(extraAliases);
  return result;
}

/**
 * 別名配列を E〜G列（3列）へ格納する（3列とも埋まっている場合は G列へ「、」区切りで追記）
 * @param {Array<string>} aliases
 * @return {[string, string, string]}
 */
function packAliasesToThreeColumns(aliases) {
  const list = Array.isArray(aliases) ? aliases.filter(Boolean) : [];
  const colE = list[0] || '';
  const colF = list[1] || '';
  const colG = list.length > 2 ? list.slice(2).join('、') : '';
  return [colE, colF, colG];
}

/**
 * kintone 施設マスターレコード（fetchAllFacilityMasterRecordsFromKintone 形式または生API形式）を正規化する
 * @param {Object} rawRec
 * @return {{
 *   recordId: string,
 *   recordIdNum: number,
 *   lookupKey: string,
 *   officialName: string,
 *   corpName: string,
 *   address: string,
 *   faxNumber: string
 * }}
 */
function normalizeKintoneFacilityMasterRecord(rawRec) {
  const fc = SANTE_CONFIG.KINTONE.MASTER_FIELD_CODES;
  const pick = (normalizedKey, kintoneFieldCode) => {
    if (!rawRec || typeof rawRec !== 'object') return '';
    if (Object.prototype.hasOwnProperty.call(rawRec, normalizedKey)) {
      const v = rawRec[normalizedKey];
      return v !== null && v !== undefined ? String(v).trim() : '';
    }
    if (kintoneFieldCode && Object.prototype.hasOwnProperty.call(rawRec, kintoneFieldCode)) {
      const field = rawRec[kintoneFieldCode];
      if (field && typeof field === 'object' && Object.prototype.hasOwnProperty.call(field, 'value')) {
        return field.value !== null && field.value !== undefined ? String(field.value).trim() : '';
      }
      return field !== null && field !== undefined ? String(field).trim() : '';
    }
    return '';
  };

  const recordId = pick('recordId', fc.RECORD_ID) || pick('$id', '$id');
  const parsedNum = parseInt(recordId, 10);

  return {
    recordId: recordId,
    recordIdNum: isNaN(parsedNum) ? 0 : parsedNum,
    lookupKey: pick('lookupKey', fc.LOOKUP_KEY),
    officialName: pick('officialName', fc.OFFICIAL_NAME),
    corpName: pick('corpName', fc.CORP_NAME),
    address: pick('address', fc.ADDRESS),
    faxNumber: pick('faxNumber', fc.FAX_NUMBER),
  };
}

/**
 * 既存 `施設マスター` 行配列と kintone 施設マスターレコード配列をマージする純粋関数
 * - ① 既存シートの同一「更新用キー」重複行を別名・FAXを失わず1件へ自動統合
 * - ② 更新用キー空欄の手動仮登録行は末尾へ温存（kintone側に同一 normalizeFacilityName が存在する場合は別名のみ引き継いで重複解消）
 * - ③ kintone 側の同一「更新用キー」重複時はレコード番号が大きい方を採用（空キー／空施設名はスキップ）
 * - ④ 既存正式名称と新施設名が異なる改称時は旧名称を別名列へ自動退避（E〜G空き列、満杯時はG列へ「、」追記）
 *
 * @param {Array<Array<*>>} existingRows 施設マスター2行目以降の2次元配列
 * @param {Array<Object>} kintoneRecords kintone から取得したレコード配列
 * @return {{
 *   rows: Array<Array<string>>,
 *   stats: {
 *     totalCount: number,
 *     addedCount: number,
 *     updatedCount: number,
 *     renamedCount: number,
 *     archivedOldNameCount: number,
 *     duplicateMergedCount: number,
 *     preservedBlankKeyCount: number,
 *     skippedKintoneCount: number
 *   }
 * }}
 */
function mergeFacilityMasterRows(existingRows, kintoneRecords) {
  const idx = SANTE_CONFIG.FACILITY_MASTER_COLUMNS.INDEX;
  const stats = {
    totalCount: 0,
    addedCount: 0,
    updatedCount: 0,
    renamedCount: 0,
    archivedOldNameCount: 0,
    duplicateMergedCount: 0,
    preservedBlankKeyCount: 0,
    skippedKintoneCount: 0,
  };

  // ① 既存シートの読み込み＆同一「更新用キー」重複の自動統合＋空キー手動仮登録行の抽出
  const existingByKey = new Map();
  const manualBlankKeyRows = [];

  (existingRows || []).forEach((row) => {
    if (!Array.isArray(row)) return;
    const lookupKey = String(row[idx.LOOKUP_KEY] !== undefined && row[idx.LOOKUP_KEY] !== null ? row[idx.LOOKUP_KEY] : '').trim();
    const officialName = String(row[idx.OFFICIAL_NAME] !== undefined && row[idx.OFFICIAL_NAME] !== null ? row[idx.OFFICIAL_NAME] : '').trim();
    const address = String(row[idx.ADDRESS] !== undefined && row[idx.ADDRESS] !== null ? row[idx.ADDRESS] : '').trim();
    const faxNumber = String(row[idx.FAX_NUMBER] !== undefined && row[idx.FAX_NUMBER] !== null ? row[idx.FAX_NUMBER] : '').trim();
    const aliases = mergeAliasListsDedup([], splitFacilityAliasesFromCells(row, idx.ALIAS_START));

    if (!lookupKey && !officialName && !address && !faxNumber && aliases.length === 0) {
      return;
    }

    if (!lookupKey) {
      if (officialName) {
        manualBlankKeyRows.push({
          officialName: officialName,
          coreName: normalizeFacilityName(officialName),
          address: address,
          faxNumber: faxNumber,
          aliases: aliases,
        });
      }
      return;
    }

    if (existingByKey.has(lookupKey)) {
      const entry = existingByKey.get(lookupKey);
      stats.duplicateMergedCount++;
      if (!entry.officialName && officialName) {
        entry.officialName = officialName;
      } else if (
        officialName &&
        entry.officialName &&
        normalizeCompactString(officialName) !== normalizeCompactString(entry.officialName)
      ) {
        entry.aliases = mergeAliasListsDedup(entry.aliases, [officialName]);
      }
      if (!entry.address && address) {
        entry.address = address;
      }
      if (!entry.faxNumber && faxNumber) {
        entry.faxNumber = faxNumber;
      }
      entry.aliases = mergeAliasListsDedup(entry.aliases, aliases);
    } else {
      existingByKey.set(lookupKey, {
        lookupKey: lookupKey,
        officialName: officialName,
        address: address,
        faxNumber: faxNumber,
        aliases: aliases,
      });
    }
  });

  // ② kintone レコードの正規化・スキップ判定・同一更新用キー重複時はレコード番号が大きい方を採用
  const kintoneByKey = new Map();
  const kintoneKeyOrder = [];

  (kintoneRecords || []).forEach((rawRec) => {
    const rec = normalizeKintoneFacilityMasterRecord(rawRec);
    if (!rec.lookupKey || !rec.officialName) {
      stats.skippedKintoneCount++;
      return;
    }

    if (kintoneByKey.has(rec.lookupKey)) {
      const prev = kintoneByKey.get(rec.lookupKey);
      stats.duplicateMergedCount++;
      if (rec.recordIdNum >= prev.recordIdNum) {
        kintoneByKey.set(rec.lookupKey, rec);
      }
    } else {
      kintoneByKey.set(rec.lookupKey, rec);
      kintoneKeyOrder.push(rec.lookupKey);
    }
  });

  // kintone 側の normalizeFacilityName(施設名) -> lookupKey 索引を作成（空キー手動仮登録行の統合判定用）
  const kintoneCoreToKeys = new Map();
  kintoneKeyOrder.forEach((key) => {
    const rec = kintoneByKey.get(key);
    const core = normalizeFacilityName(rec.officialName);
    if (!core) return;
    if (!kintoneCoreToKeys.has(core)) {
      kintoneCoreToKeys.set(core, []);
    }
    kintoneCoreToKeys.get(core).push(key);
  });

  // 空キー手動仮登録行のうち、kintone 側に同一 normalizeFacilityName(施設名) が存在する行は別名だけ引き継いで重複解消
  const inheritedAliasesByKey = new Map();
  const preservedManualRows = [];

  manualBlankKeyRows.forEach((manualRow) => {
    const matchedKeys = manualRow.coreName ? kintoneCoreToKeys.get(manualRow.coreName) : null;
    if (matchedKeys && matchedKeys.length === 1) {
      const targetKey = matchedKeys[0];
      const prevInherited = inheritedAliasesByKey.get(targetKey) || [];
      inheritedAliasesByKey.set(
        targetKey,
        mergeAliasListsDedup(prevInherited, manualRow.aliases)
      );
      stats.duplicateMergedCount++;
    } else {
      preservedManualRows.push(manualRow);
    }
  });

  // ③ Upsert マージ ＆ 改称時の旧称自動退避
  const outputRows = [];

  kintoneKeyOrder.forEach((key) => {
    const kRec = kintoneByKey.get(key);
    const existing = existingByKey.get(key);
    const inheritedAliases = inheritedAliasesByKey.get(key) || [];

    let finalAddress = kRec.address;
    let finalFax = kRec.faxNumber;
    let mergedAliases = [];

    if (existing) {
      stats.updatedCount++;
      finalAddress = kRec.address || existing.address;
      finalFax = kRec.faxNumber || existing.faxNumber;
      mergedAliases = mergeAliasListsDedup(existing.aliases, inheritedAliases);

      // 改称検知: 既存正式名称と新施設名が異なる場合、旧正式名称を未登録なら別名列へ自動退避
      const oldOfficial = existing.officialName;
      if (
        oldOfficial &&
        normalizeCompactString(oldOfficial) !== normalizeCompactString(kRec.officialName)
      ) {
        stats.renamedCount++;
        const alreadyInAliases = mergedAliases.some(
          (a) => normalizeCompactString(a) === normalizeCompactString(oldOfficial)
        );
        if (!alreadyInAliases) {
          mergedAliases = mergeAliasListsDedup(mergedAliases, [oldOfficial]);
          stats.archivedOldNameCount++;
        }
      }
    } else {
      stats.addedCount++;
      mergedAliases = mergeAliasListsDedup([], inheritedAliases);
    }

    const [colE, colF, colG] = packAliasesToThreeColumns(mergedAliases);
    outputRows.push([
      kRec.lookupKey,
      kRec.officialName,
      finalAddress,
      finalFax,
      colE,
      colF,
      colG,
    ]);
  });

  // 温存対象の手動仮登録行（更新用キー空欄）を末尾へ出力
  preservedManualRows.forEach((manualRow) => {
    const [colE, colF, colG] = packAliasesToThreeColumns(manualRow.aliases);
    outputRows.push([
      '',
      manualRow.officialName,
      manualRow.address,
      manualRow.faxNumber,
      colE,
      colF,
      colG,
    ]);
  });

  stats.preservedBlankKeyCount = preservedManualRows.length;
  stats.totalCount = outputRows.length;

  return {
    rows: outputRows,
    stats: stats,
  };
}

/**
 * `施設マスター` シートの1行目ヘッダー書式を維持し、
 * A列（更新用キー）の重複検知条件付き書式（=COUNTIF($A$2:$A, A2)>1）を整備する
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 */
function applyFacilityMasterFormatting(sheet) {
  if (!sheet) return;

  const headers = SANTE_CONFIG.FACILITY_MASTER_COLUMNS.HEADERS;
  const firstCellVal = String(sheet.getRange(1, 1).getValue() || '').trim();
  if (!firstCellVal) {
    sheet
      .getRange(1, 1, 1, headers.length)
      .setValues([headers])
      .setBackground('#274e13')
      .setFontColor('#ffffff')
      .setFontWeight('bold')
      .setHorizontalAlignment('center');
  }
  sheet.setFrozenRows(1);

  const keyCol = SANTE_CONFIG.FACILITY_MASTER_COLUMNS.INDEX.LOOKUP_KEY + 1; // 1 (A列)
  const keyRowCount = getSafeSheetDataRowCount(sheet, 2);
  const keyRange = sheet.getRange(2, keyCol, keyRowCount, 1);

  const dupRule = SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied('=COUNTIF($A$2:$A, A2)>1')
    .setBackground('#F4CCCC')
    .setRanges([keyRange])
    .build();

  const existingRules = sheet.getConditionalFormatRules() || [];
  const filteredRules = existingRules.filter((rule) => {
    const ranges = rule.getRanges ? rule.getRanges() : [];
    return !ranges.some((r) => r.getColumn() === keyCol);
  });
  filteredRules.push(dupRule);
  sheet.setConditionalFormatRules(filteredRules);
}

/**
 * kintone 施設マスター（App ID: 175）から全件取得し、スプレッドシートの `施設マスター` タブを安全に同期する
 * - 取得0件または API エラー時は既存シートを一切書き換えず中断
 * - 定期トリガー実行時でも SpreadsheetApp.getUi() を呼ばず安全に完走し、エラー時のみ Slack 通知（includeStack: false）
 * - 手動実行時（options.isManual === true）は toast で統計サマリーを表示
 *
 * @param {{isManual?: boolean, ss?: GoogleAppsScript.Spreadsheet.Spreadsheet}=} options
 * @return {{
 *   synced: boolean,
 *   reason?: string,
 *   totalCount: number,
 *   addedCount: number,
 *   updatedCount: number,
 *   renamedCount: number,
 *   archivedOldNameCount: number,
 *   duplicateMergedCount: number,
 *   preservedBlankKeyCount: number,
 *   skippedKintoneCount: number
 * }}
 */
function syncFacilityMasterFromKintone(options) {
  const opts = options || {};
  const ss = opts.ss || SpreadsheetApp.getActiveSpreadsheet();
  const isManual = Boolean(opts.isManual);
  const secret = getSecretConfig();
  const masterAppId = secret.kintoneMasterAppId || SANTE_CONFIG.KINTONE.DEFAULT_MASTER_APP_ID;

  try {
    const kintoneRecords = fetchAllFacilityMasterRecordsFromKintone();
    if (!kintoneRecords || kintoneRecords.length === 0) {
      Logger.log(
        `[施設マスター同期中断] kintone (App ID: ${masterAppId}) の取得結果が0件のため、既存シートを変更せず中断しました。`
      );
      if (isManual && ss) {
        ss.toast(
          'kintone から取得できた施設マスターが 0件 のため、既存データの保護を優先し同期を中断しました。',
          '⚠️ 施設マスター同期中断',
          8
        );
      }
      return {
        synced: false,
        reason: 'EMPTY_KINTONE_RESULT',
        totalCount: 0,
        addedCount: 0,
        updatedCount: 0,
        renamedCount: 0,
        archivedOldNameCount: 0,
        duplicateMergedCount: 0,
        preservedBlankKeyCount: 0,
        skippedKintoneCount: 0,
      };
    }

    let sheet = ss.getSheetByName(SANTE_CONFIG.SHEETS.FACILITY_MASTER);
    if (!sheet) {
      sheet = ss.insertSheet(SANTE_CONFIG.SHEETS.FACILITY_MASTER);
    }

    const headers = SANTE_CONFIG.FACILITY_MASTER_COLUMNS.HEADERS;
    const prevLastRow = sheet.getLastRow();
    const prevLastCol = sheet.getLastColumn();
    const readCols = Math.max(prevLastCol, headers.length);
    const existingRows =
      prevLastRow >= 2 ? sheet.getRange(2, 1, prevLastRow - 1, readCols).getValues() : [];

    const mergeResult = mergeFacilityMasterRows(existingRows, kintoneRecords);
    const outputRows = mergeResult.rows;
    const stats = mergeResult.stats;

    if (outputRows.length === 0) {
      Logger.log(
        `[施設マスター同期中断] 有効な施設レコードが0件（スキップ: ${stats.skippedKintoneCount}件）のため、既存シートを変更せず中断しました。`
      );
      if (isManual && ss) {
        ss.toast(
          '有効な施設マスターレコードが 0件 のため、既存データの保護を優先し同期を中断しました。',
          '⚠️ 施設マスター同期中断',
          8
        );
      }
      return {
        synced: false,
        reason: 'NO_VALID_KINTONE_RECORDS',
        ...stats,
      };
    }

    // 1行目ヘッダー書式と重複検知条件付き書式を整備
    applyFacilityMasterFormatting(sheet);

    // 2行目以降を一括書き込み（A列・D列は文字列書式 @ を維持して先頭ゼロ欠落を防止）
    sheet.getRange(2, 1, outputRows.length, 1).setNumberFormat('@');
    sheet.getRange(2, 4, outputRows.length, 1).setNumberFormat('@');
    sheet.getRange(2, 1, outputRows.length, headers.length).setValues(outputRows);

    // H列以降の旧別名列が残っていた場合はマージ済のためクリア
    if (prevLastCol > headers.length) {
      sheet
        .getRange(2, headers.length + 1, outputRows.length, prevLastCol - headers.length)
        .clearContent();
    }

    // 重複統合等で元の最終行より行数が減った場合は余剰行を完全に消去
    const newLastRow = outputRows.length + 1;
    if (prevLastRow > newLastRow) {
      sheet
        .getRange(newLastRow + 1, 1, prevLastRow - newLastRow, Math.max(prevLastCol, headers.length))
        .clearContent();
    }

    const summaryText = `総件数: ${stats.totalCount}件（新規: ${stats.addedCount} / 更新: ${stats.updatedCount} / 改称・旧称退避: ${stats.renamedCount}(${stats.archivedOldNameCount}) / 重複統合: ${stats.duplicateMergedCount} / 空キー温存: ${stats.preservedBlankKeyCount}）`;
    Logger.log(`[施設マスター同期完了] ${summaryText}`);

    if (isManual && ss) {
      ss.toast(summaryText, '🔄 施設マスター同期完了', 8);
    }

    return {
      synced: true,
      ...stats,
    };
  } catch (err) {
    notifySlackError(
      '施設マスターkintone自動同期 (syncFacilityMasterFromKintone) エラー',
      err,
      {
        mode: isManual ? 'manual' : 'scheduled',
        masterAppId: String(masterAppId),
      },
      { includeStack: false }
    );
    if (isManual && ss) {
      ss.toast(`施設マスター同期エラー: ${err.message}`, '🚨 同期失敗', 10);
    }
    throw err;
  }
}

/**
 * ダッシュボードの基準年度・参照台帳構成メタ文字列を生成する
 * @param {number} currentFy
 * @param {string} currentLedgerName
 * @param {string} prevLedgerName
 * @param {boolean} hasPrevLedger
 * @return {string}
 */
function buildDashboardFiscalMetaText(currentFy, currentLedgerName, prevLedgerName, hasPrevLedger) {
  return hasPrevLedger
    ? `基準年度: ${currentFy}年度（${currentLedgerName}＋${prevLedgerName}）`
    : `基準年度: ${currentFy}年度（${currentLedgerName}のみ）`;
}

/**
 * `📋 未返書・FAX未送信一覧` ダッシュボードタブを作成・更新する
 * - 当年度台帳が未作成（例: 4月1日）であっても自動作成してから数式を構築する
 * - 前年度台帳が存在する場合のみ「当年度＋前年度」の2シート統合（COUNTIFS合算・HSTACK→VSTACK先結合→LET＋1回FILTER/SORT）を構成し、
 *   存在しない場合は当年度のみで安全に構築する（#REF! 防止）
 * - IFERROR / IFNA によるエラー隠蔽を廃止し、上段KPIセルが0のときだけ IF(件数セル=0, ...) でメッセージ表示する
 * - 左ブロック（未返書一覧: A〜M列）と右ブロック（第一報FAX未送信一覧: O〜W列）の間に余白列（N列）を動的確保し列衝突を防止する
 *
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet=} ss
 * @param {Date=} baseDate
 * @return {GoogleAppsScript.Spreadsheet.Sheet}
 */
function setupUnrepliedDashboardSheet(ss, baseDate) {
  const spreadsheet = ss || SpreadsheetApp.getActiveSpreadsheet();
  const dashboardName =
    (SANTE_CONFIG.SHEETS && SANTE_CONFIG.SHEETS.UNREPLIED_DASHBOARD) ||
    '📋 未返書・FAX未送信一覧';

  const refDate = baseDate || new Date();
  const currentFy = getFiscalYear(refDate);
  // 4月1日等の新年度直後でも当年度台帳不在による #REF! を防ぐため、必ず先に当年度台帳を用意する
  const currentLedgerSheet = getOrCreateLedgerSheet(currentFy, spreadsheet);
  const currentLedgerName = currentLedgerSheet.getName();
  const prevLedgerName = getLedgerSheetName(currentFy - 1);
  const prevLedgerSheet = spreadsheet.getSheetByName(prevLedgerName);
  const hasPrevLedger = Boolean(prevLedgerSheet);

  const escapeSheetRef = (name) => `'${String(name).replace(/'/g, "''")}'`;
  const L1 = escapeSheetRef(currentLedgerName);
  const L2 = hasPrevLedger ? escapeSheetRef(prevLedgerName) : '';
  const activeSheetRefs = hasPrevLedger ? [L1, L2] : [L1];

  const unrepliedHeaders = [
    '区分',
    '経過日数',
    '受診日',
    '形態',
    '患者ID',
    '患者氏名',
    '連携先施設名',
    '連携先医師名',
    '当院担当診療科',
    '担当医師',
    '備考・連絡事項',
    'kintoneレコードID',
    '対象台帳名',
  ];
  const unsentFaxHeaders = [
    '受診日',
    '形態',
    '患者ID',
    '患者氏名',
    '連携先施設名',
    '担当医師',
    '第一報URL',
    'kintoneレコードID',
    '対象台帳名',
  ];

  // 左ブロック列数から余白列・右ブロック開始列を動的に算出（左右の接触・上書き衝突を構造的に防止）
  const leftColCount = unrepliedHeaders.length; // 13 (A〜M列)
  const spacerCol = leftColCount + 1;           // 14 (N列)
  const rightStartCol = spacerCol + 1;          // 15 (O列)
  const rightColCount = unsentFaxHeaders.length; // 9 (O〜W列)
  const totalRequiredCols = rightStartCol + rightColCount - 1; // 23 (W列)

  let sheet = spreadsheet.getSheetByName(dashboardName);
  if (!sheet) {
    sheet = spreadsheet.insertSheet(dashboardName);
  } else if (sheet.clear) {
    sheet.clear();
  }
  ensureSheetMinColumns(sheet, totalRequiredCols);

  const fiscalMetaText = buildDashboardFiscalMetaText(
    currentFy,
    currentLedgerName,
    prevLedgerName,
    hasPrevLedger
  );

  // 1行目: タイトルバー＋案内
  const titleRange = sheet.getRange(1, 1, 1, 10); // A1:J1
  titleRange
    .setValue('📋 未返書・第一報FAX未送信 一覧ダッシュボード')
    .setBackground('#0F4C5C')
    .setFontColor('#FFFFFF')
    .setFontWeight('bold')
    .setFontSize(13);
  if (titleRange.merge) titleRange.merge();

  const noteSpanCols = Math.max(1, totalRequiredCols - 10);
  const noteRange = sheet.getRange(1, 11, 1, noteSpanCols); // K1:W1
  const noticeText = hasPrevLedger
    ? `※自動集計シートです（${fiscalMetaText}）。ステータス変更は各年度台帳タブで行ってください`
    : `※自動集計シートです（${fiscalMetaText}）。ステータス変更は「${currentLedgerName}」タブで行ってください`;
  noteRange
    .setValue(noticeText)
    .setBackground('#0F4C5C')
    .setFontColor('#E0F2F1')
    .setFontSize(10)
    .setHorizontalAlignment('right');
  if (noteRange.merge) noteRange.merge();

  // 3〜9行目（A〜D列）: KPI サマリーカード
  const kpiTitleRange = sheet.getRange(3, 1, 1, 4); // A3:D3
  kpiTitleRange
    .setValue('📊 KPI サマリー')
    .setBackground('#1F4E78')
    .setFontColor('#FFFFFF')
    .setFontWeight('bold');
  if (kpiTitleRange.merge) kpiTitleRange.merge();

  sheet
    .getRange(4, 1, 1, 4)
    .setValues([['指標', '', '', '件数']])
    .setBackground('#D9E1F2')
    .setFontWeight('bold');
  if (sheet.getRange(4, 1, 1, 3).merge) sheet.getRange(4, 1, 1, 3).merge();
  sheet.getRange(4, 4).setHorizontalAlignment('right');

  const forwardStr = SANTE_CONFIG.PHASES.FORWARD;
  const uncreatedStr = SANTE_CONFIG.REPLY_STATUS.UNCREATED;
  const inpatientStr = SANTE_CONFIG.VISIT_TYPES.INPATIENT;
  const unsentFaxStr = SANTE_CONFIG.FAX_STATUS.UNSENT;

  // 当年度＋前年度（存在時）の COUNTIFS を合算生成するヘルパー（下段 FILTER 条件と完全一致）
  const buildUnrepliedCountifsFormula = (extraCriteriaFn) => {
    const terms = activeSheetRefs.map((L) => {
      const extra = extraCriteriaFn ? extraCriteriaFn(L) : '';
      const extraPart = extra ? `,${extra}` : '';
      return (
        `COUNTIFS(${L}!$F$2:$F,"${forwardStr}"${extraPart},${L}!$N$2:$N,"${uncreatedStr}")` +
        `+COUNTIFS(${L}!$F$2:$F,"${forwardStr}"${extraPart},${L}!$N$2:$N,"",${L}!$O$2:$O,"")`
      );
    });
    return `=${terms.join('+')}`;
  };
  const buildUnsentFaxCountifsFormula = () =>
    `=${activeSheetRefs.map((L) => `COUNTIFS(${L}!$Q$2:$Q,"${unsentFaxStr}")`).join('+')}`;

  const kpiItems = [
    {
      row: 5,
      label: '⏳ 未返書 合計件数',
      formula: buildUnrepliedCountifsFormula(),
      bg: '#F8F9FA',
    },
    {
      row: 6,
      label: '🚨 うち 外来・検査（要優先）',
      formula: buildUnrepliedCountifsFormula((L) => `${L}!$G$2:$G,"<>${inpatientStr}"`),
      bg: '#FEF7E0',
    },
    {
      row: 7,
      label: '🏥 うち 入院（経過フォロー）',
      formula: buildUnrepliedCountifsFormula((L) => `${L}!$G$2:$G,"${inpatientStr}"`),
      bg: '#E8F0FE',
    },
    {
      row: 8,
      label: '📠 第一報FAX 未送信件数',
      formula: buildUnsentFaxCountifsFormula(),
      bg: '#FFF2CC',
    },
  ];

  kpiItems.forEach((item) => {
    const labelRange = sheet.getRange(item.row, 1, 1, 3);
    labelRange.setValue(item.label).setFontWeight('bold').setBackground(item.bg);
    if (labelRange.merge) labelRange.merge();

    sheet
      .getRange(item.row, 4)
      .setFormula(item.formula)
      .setFontWeight('bold')
      .setFontSize(12)
      .setHorizontalAlignment('right')
      .setBackground(item.bg);
  });

  // 9行目: 基準年度・参照台帳メタセル（ensureDashboardMatchesCurrentFiscalYear がこの値で年度切替を自動検知）
  const refLabelRange = sheet.getRange(9, 1, 1, 2);
  refLabelRange.setValue('📚 基準年度・参照台帳').setBackground('#F1F3F4').setFontWeight('bold');
  if (refLabelRange.merge) refLabelRange.merge();
  const refValRange = sheet.getRange(9, 3, 1, 2);
  refValRange.setValue(fiscalMetaText).setBackground('#F1F3F4').setHorizontalAlignment('right');
  if (refValRange.merge) refValRange.merge();

  sheet
    .getRange(3, 1, 7, 4)
    .setBorder(true, true, true, true, true, true, '#B4C6E7', SpreadsheetApp.BorderStyle.SOLID);

  // 3行目〜（F〜I列）: 担当医師別 未返書内訳表（OUR_DOCTOR_OPTIONS 全員＋未割当（空欄）＋合計）
  sheet
    .getRange(3, 6, 1, 4) // F3:I3
    .setValues([['担当医師', '外来・検査', '入院', '合計']])
    .setBackground('#1F4E78')
    .setFontColor('#FFFFFF')
    .setFontWeight('bold')
    .setHorizontalAlignment('center');

  const doctors = SANTE_CONFIG.KINTONE.OUR_DOCTOR_OPTIONS || [];
  const docStartRow = 4;
  doctors.forEach((docName, idx) => {
    const r = docStartRow + idx;
    sheet.getRange(r, 6).setValue(docName);
    sheet
      .getRange(r, 7)
      .setFormula(
        buildUnrepliedCountifsFormula((L) => `${L}!$M$2:$M,$F${r},${L}!$G$2:$G,"<>${inpatientStr}"`)
      );
    sheet
      .getRange(r, 8)
      .setFormula(
        buildUnrepliedCountifsFormula((L) => `${L}!$M$2:$M,$F${r},${L}!$G$2:$G,"${inpatientStr}"`)
      );
    sheet.getRange(r, 9).setFormula(`=G${r}+H${r}`).setFontWeight('bold');
  });

  // 未割当（空欄）行（13名時は17行目）
  const unassignedRow = docStartRow + doctors.length;
  sheet.getRange(unassignedRow, 6).setValue('未割当（空欄）');
  sheet
    .getRange(unassignedRow, 7)
    .setFormula(
      buildUnrepliedCountifsFormula((L) => `${L}!$M$2:$M,"",${L}!$G$2:$G,"<>${inpatientStr}"`)
    );
  sheet
    .getRange(unassignedRow, 8)
    .setFormula(
      buildUnrepliedCountifsFormula((L) => `${L}!$M$2:$M,"",${L}!$G$2:$G,"${inpatientStr}"`)
    );
  sheet.getRange(unassignedRow, 9).setFormula(`=G${unassignedRow}+H${unassignedRow}`).setFontWeight('bold');

  // 合計行（13名時は18行目）
  const totalRow = unassignedRow + 1;
  sheet
    .getRange(totalRow, 6)
    .setValue('合計')
    .setFontWeight('bold')
    .setBackground('#D9E1F2');
  sheet
    .getRange(totalRow, 7)
    .setFormula(`=SUM(G${docStartRow}:G${unassignedRow})`)
    .setFontWeight('bold')
    .setBackground('#D9E1F2');
  sheet
    .getRange(totalRow, 8)
    .setFormula(`=SUM(H${docStartRow}:H${unassignedRow})`)
    .setFontWeight('bold')
    .setBackground('#D9E1F2');
  sheet
    .getRange(totalRow, 9)
    .setFormula(`=SUM(I${docStartRow}:I${unassignedRow})`)
    .setFontWeight('bold')
    .setBackground('#D9E1F2');

  sheet
    .getRange(3, 6, totalRow - 3 + 1, 4)
    .setBorder(true, true, true, true, true, true, '#B4C6E7', SpreadsheetApp.BorderStyle.SOLID);

  // 下段一覧ブロックの開始行を医師数から動的算出（上段KPI／医師別合計行と必ず2行以上の余白を空けて衝突防止）
  const upperSectionEndRow = Math.max(9, totalRow);
  const listSectionTitleRow = upperSectionEndRow + 3; // 余白2行（13名時は21行目）
  const listHeaderRow = listSectionTitleRow + 1;      // 13名時は22行目
  const listDataStartRow = listHeaderRow + 1;         // 13名時は23行目

  // 各台帳シートの A2:R（18列）に行数を揃えた「対象台帳名」列（19列目）を HSTACK 付与する共通式
  // ※単一文字列を HSTACK へ直接渡すと2行目以降が #N/A になるため ARRAYFORMULA(IF(ROW(...), "台帳名")) で行数を一致させる
  const buildSheetTaggedRowsExpr = (sheetRef, rawSheetName) => {
    const escapedLabel = String(rawSheetName).replace(/"/g, '""');
    return `HSTACK(${sheetRef}!A2:R,ARRAYFORMULA(IF(ROW(${sheetRef}!A2:A),"${escapedLabel}")))`;
  };
  const combinedAllRowsExpr = hasPrevLedger
    ? `VSTACK(${buildSheetTaggedRowsExpr(L1, currentLedgerName)},${buildSheetTaggedRowsExpr(L2, prevLedgerName)})`
    : buildSheetTaggedRowsExpr(L1, currentLedgerName);

  // 左ブロック（A〜M列, 13列）: 🚨 未返書一覧（外来・検査優先・受診日昇順）
  const leftSectionHeader = sheet.getRange(listSectionTitleRow, 1, 1, leftColCount);
  leftSectionHeader
    .setValue('🚨 未返書一覧（外来・検査優先・受診日昇順）')
    .setBackground('#7F2B2B')
    .setFontColor('#FFFFFF')
    .setFontWeight('bold');
  if (leftSectionHeader.merge) leftSectionHeader.merge();

  sheet
    .getRange(listHeaderRow, 1, 1, leftColCount)
    .setValues([unrepliedHeaders])
    .setBackground('#0F4C5C')
    .setFontColor('#FFFFFF')
    .setFontWeight('bold')
    .setHorizontalAlignment('center');

  // 外側の IFERROR / IFNA 隠蔽は撤廃し、上段KPI($D$5)が0のときだけメッセージ表示。
  // 経過日数のみ ISERROR(d) で #REF! 等を透過させつつ、日付変換不能な文字列のときだけ "" にする内側ガードを適用。
  // LET で結合配列を1回だけ定義し、FILTER→HSTACK(優先度,区分,経過日数,表示11列)→SORT→CHOOSECOLS で安全に展開
  const unrepliedListFormula =
    `=IF($D$5=0,"🎉 現在、未返書はありません",LET(` +
    `all,${combinedAllRowsExpr},` +
    `f,FILTER(all,(INDEX(all,0,6)="${forwardStr}")*((INDEX(all,0,14)="${uncreatedStr}")+((INDEX(all,0,14)="")*(INDEX(all,0,15)="")))),` +
    `d,INDEX(f,0,3),` +
    `prio,ARRAYFORMULA(IF(INDEX(f,0,7)="${inpatientStr}",2,1)),` +
    `cat,ARRAYFORMULA(IF(INDEX(f,0,7)="${inpatientStr}","🏥 入院","🚨 外来・検査")),` +
    `days,ARRAYFORMULA(IF(ISERROR(d),d,IF(d="","",IFERROR(INT(TODAY()-VALUE(d)),"")))),` +
    `tbl,HSTACK(prio,cat,days,CHOOSECOLS(f,3,7,4,5,9,11,12,13,18,1,19)),` +
    `CHOOSECOLS(SORT(tbl,1,TRUE,4,TRUE),2,3,4,5,6,7,8,9,10,11,12,13,14)))`;
  sheet.getRange(listDataStartRow, 1).setFormula(unrepliedListFormula);

  // 右ブロック（O〜W列, 9列、N列スペーサー）: 📠 第一報FAX未送信一覧（受診日昇順）
  const rightSectionHeader = sheet.getRange(listSectionTitleRow, rightStartCol, 1, rightColCount);
  rightSectionHeader
    .setValue('📠 第一報FAX未送信一覧（受診日昇順）')
    .setBackground('#7F6000')
    .setFontColor('#FFFFFF')
    .setFontWeight('bold');
  if (rightSectionHeader.merge) rightSectionHeader.merge();

  sheet
    .getRange(listHeaderRow, rightStartCol, 1, rightColCount)
    .setValues([unsentFaxHeaders])
    .setBackground('#0F4C5C')
    .setFontColor('#FFFFFF')
    .setFontWeight('bold')
    .setHorizontalAlignment('center');

  // IFNA を撤廃し、上段KPI($D$8)が0のときだけメッセージ表示。kintoneレコードID(col1)と対象台帳名(col19)を含む
  const unsentFaxListFormula =
    `=IF($D$8=0,"✅ 未送信の第一報FAXはありません",LET(` +
    `all,${combinedAllRowsExpr},` +
    `f,FILTER(all,INDEX(all,0,17)="${unsentFaxStr}"),` +
    `SORT(CHOOSECOLS(f,3,7,4,5,9,13,16,1,19),1,TRUE)))`;
  sheet.getRange(listDataStartRow, rightStartCol).setFormula(unsentFaxListFormula);

  // 条件付き書式（A<listDataStartRow>:M）: シート実最大行数を超えない範囲で設定
  const listCondRowCount = getSafeSheetDataRowCount(sheet, listDataStartRow);
  const unrepliedListRange = sheet.getRange(listDataStartRow, 1, listCondRowCount, leftColCount);

  const urgentOutpatientRule = SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied(`=AND($A${listDataStartRow}="🚨 外来・検査",$B${listDataStartRow}>=14)`)
    .setBackground('#FCE8E6')
    .setRanges([unrepliedListRange])
    .build();

  const normalOutpatientRule = SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied(`=$A${listDataStartRow}="🚨 外来・検査"`)
    .setBackground('#FEF7E0')
    .setRanges([unrepliedListRange])
    .build();

  const inpatientRule = SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied(`=$A${listDataStartRow}="🏥 入院"`)
    .setBackground('#E8F0FE')
    .setRanges([unrepliedListRange])
    .build();

  sheet.setConditionalFormatRules([
    urgentOutpatientRule,
    normalOutpatientRule,
    inpatientRule,
  ]);

  sheet.setColumnWidth(spacerCol, 24); // 余白列スペーサー（N列）
  sheet.setFrozenRows(1);

  if (!ss && spreadsheet) {
    spreadsheet.toast(
      `「${dashboardName}」を ${fiscalMetaText} で作成・更新しました。`,
      '📋 ダッシュボード更新完了',
      6
    );
  }

  return sheet;
}

/**
 * ダッシュボードが存在する場合に基準年度および前年度台帳シート有無との一致を検証し、
 * 年度切替（4月1日等）や前年度台帳追加によるズレを検知したら自動で再構築する。
 * 万一の例外時にも呼び出し元の本体処理（展開・一括実行・定期処理）を止めないよう try/catch で隔離する（PHI非出力）。
 *
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet=} ss
 * @param {Date=} baseDate
 * @return {{checked: boolean, rebuilt: boolean, reason: string, fiscalYear?: number}}
 */
function ensureDashboardMatchesCurrentFiscalYear(ss, baseDate) {
  try {
    const spreadsheet = ss || SpreadsheetApp.getActiveSpreadsheet();
    if (!spreadsheet) {
      return { checked: false, rebuilt: false, reason: 'NO_SPREADSHEET' };
    }
    const dashboardName =
      (SANTE_CONFIG.SHEETS && SANTE_CONFIG.SHEETS.UNREPLIED_DASHBOARD) ||
      '📋 未返書・FAX未送信一覧';
    const dashSheet = spreadsheet.getSheetByName(dashboardName);
    if (!dashSheet) {
      return { checked: true, rebuilt: false, reason: 'DASHBOARD_NOT_EXISTS' };
    }

    const refDate = baseDate || new Date();
    const currentFy = getFiscalYear(refDate);
    const currentLedgerName = getLedgerSheetName(currentFy);
    const prevLedgerName = getLedgerSheetName(currentFy - 1);
    const hasPrevLedger = Boolean(spreadsheet.getSheetByName(prevLedgerName));
    const expectedMeta = buildDashboardFiscalMetaText(
      currentFy,
      currentLedgerName,
      prevLedgerName,
      hasPrevLedger
    );
    const actualMeta = String(dashSheet.getRange(9, 3).getValue() || '').trim();

    if (actualMeta !== expectedMeta) {
      setupUnrepliedDashboardSheet(spreadsheet, refDate);
      Logger.log(
        `[ダッシュボード年度自動更新] 基準年度/参照台帳の更新を検知し再構築しました (FY:${currentFy}, hasPrev:${hasPrevLedger})`
      );
      return { checked: true, rebuilt: true, reason: 'FISCAL_META_MISMATCH', fiscalYear: currentFy };
    }

    return { checked: true, rebuilt: false, reason: 'UP_TO_DATE', fiscalYear: currentFy };
  } catch (err) {
    Logger.log(
      `[ダッシュボード年度確認スキップ] ${err && err.message ? err.message : 'unknown error'}`
    );
    return { checked: false, rebuilt: false, reason: 'ERROR_ISOLATED' };
  }
}

// ============================================================================
// FILE: src/DocGenerator.js
// ============================================================================
/**
 * @fileoverview 第一報（受診・入院報告書）Googleドキュメント自動生成モジュール
 * サンテ溝上病院 地域連携・紹介返書管理＆第一報自動化システム (SANTE-BRIDGE)
 */

/**
 * Googleドキュメント（Body / Header / Footer）内のプレースホルダーを一括置換する
 * @param {GoogleAppsScript.Document.Document} doc
 * @param {Object<string, string>} replacements キー: プレースホルダー名（例: "{{患者氏名}}"）, 値: 置換文字列
 */
function replacePlaceholdersInDocument(doc, replacements) {
  const sections = [doc.getBody(), doc.getHeader(), doc.getFooter()].filter(Boolean);

  Object.keys(replacements).forEach((placeholder) => {
    // DocumentApp.replaceText は正規表現として解釈されるため `{` `}` をエスケープ
    const escapedPattern = placeholder.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    const safeValue = String(replacements[placeholder] !== undefined && replacements[placeholder] !== null ? replacements[placeholder] : '');

    sections.forEach((section) => {
      section.replaceText(escapedPattern, safeValue);
    });
  });
}

/**
 * 単一患者データから第一報（受診・入院報告書）Googleドキュメントを複製・生成する
 *
 * 置換対象プレースホルダー（全12項目）:
 *   {{報告日}}, {{連携先施設名}}, {{連携先診療科}}, {{連携先医師名}}, {{連携先FAX番号}},
 *   {{患者氏名}}, {{患者ID}}, {{受診日}}, {{受入・送出形態}}, {{当院担当診療科}}, {{担当医師}}, {{備考}}
 *
 * @param {{
 *   visitDate: string,
 *   patientId: string,
 *   patientName: string,
 *   phase: string,
 *   visitType: string,
 *   facilityName: string,
 *   facilityDept: string,
 *   facilityDoctor: string,
 *   faxNumber?: string,
 *   ourDept: string,
 *   ourDoctor: string,
 *   remarks: string
 * }} recordData
 * @param {Array<Object>=} facilityMasterList
 * @return {{docId: string, docUrl: string, docName: string}}
 */
function generateFirstReportDoc(recordData, facilityMasterList) {
  const secret = getSecretConfig();
  let templateDocId = secret.reportTemplateDocId;

  if (!templateDocId) {
    throw new Error(
      'スクリプトプロパティ「REPORT_TEMPLATE_DOC_ID」が未設定です。メニュー「⚙️ 初期設定 > 📄 第一報テンプレート自動生成」を実行するか、テンプレートのドキュメントIDを設定してください。'
    );
  }

  // 施設マスターから正式名称・FAX番号を補完
  const resolvedFacility = resolveFacility(recordData.facilityName, facilityMasterList);
  const facilityName = resolvedFacility.officialName || recordData.facilityName || '';
  const isFacilityConfirmed =
    resolvedFacility.matchType === 'exact' || resolvedFacility.matchType === 'core';
  const faxNumber = isFacilityConfirmed
    ? recordData.faxNumber || resolvedFacility.faxNumber || ''
    : '';

  const reportDate = formatDateYMD(new Date());
  const visitDate = normalizeValidVisitDateYMD(recordData.visitDate) || '（受診日未確定）';
  const patientName = String(recordData.patientName || '氏名未入力').trim();
  const visitType = String(recordData.visitType || SANTE_CONFIG.VISIT_TYPES.OUTPATIENT).trim();

  // ファイル名生成: 【第一報】2026-10-29_山田太郎様_〇〇クリニック
  const docTitle = `【第一報】${visitDate}_${patientName}様_${facilityName || '連携先医療機関'}`;

  let templateFile;
  try {
    templateFile = DriveApp.getFileById(templateDocId);
  } catch (err) {
    notifySlackError(
      '第一報テンプレート取得失敗',
      err,
      {
        templateDocId: templateDocId,
        patientId: recordData.patientId || '',
        column: recordData.colNumber || '',
      },
      { includeStack: false }
    );
    throw new Error(`第一報テンプレートファイル(ID: ${templateDocId})の取得に失敗しました: ${err.message}`);
  }

  // 出力先フォルダの指定があればそのフォルダへ複製、なければテンプレートと同じ親フォルダへ複製
  let copiedFile;
  if (secret.reportOutputFolderId) {
    try {
      const outputFolder = DriveApp.getFolderById(secret.reportOutputFolderId);
      copiedFile = templateFile.makeCopy(docTitle, outputFolder);
    } catch (folderErr) {
      Logger.log(`出力先フォルダ(${secret.reportOutputFolderId})取得失敗のためデフォルト保存先を使用します: ${folderErr.message}`);
      copiedFile = templateFile.makeCopy(docTitle);
    }
  } else {
    copiedFile = templateFile.makeCopy(docTitle);
  }

  const copiedDocId = copiedFile.getId();
  const doc = DocumentApp.openById(copiedDocId);

  const replacements = {
    '{{報告日}}': reportDate,
    '{{連携先施設名}}': facilityName,
    '{{連携先診療科}}': String(recordData.facilityDept || ''),
    '{{連携先医師名}}': String(recordData.facilityDoctor || ''),
    '{{連携先FAX番号}}': isFacilityConfirmed ? faxNumber : '（要確認: 施設マスター未一致）',
    '{{患者氏名}}': patientName,
    '{{患者ID}}': String(recordData.patientId || ''),
    '{{受診日}}': visitDate,
    '{{受入・送出形態}}': visitType,
    '{{当院担当診療科}}': String(recordData.ourDept || ''),
    '{{担当医師}}': String(recordData.ourDoctor || ''),
    // 院内備考（[ID要確認]・OCR注記・退職医メモ・返書不要メモ等）の外部第一報FAX誤露出を防止するため空文字で置換
    '{{備考}}': '',
    '{{備考・連絡事項}}': '',
  };

  replacePlaceholdersInDocument(doc, replacements);
  doc.saveAndClose();

  return {
    docId: copiedDocId,
    docUrl: copiedFile.getUrl(),
    docName: docTitle,
  };
}

/**
 * 初回構築支援用: サンテ溝上病院「受診・入院報告書（第一報）」の標準Googleドキュメントテンプレートを自動生成し、
 * スクリプトプロパティ `REPORT_TEMPLATE_DOC_ID` に自動登録する
 * @return {{docId: string, docUrl: string}}
 */
function createDefaultReportTemplateDoc() {
  const doc = DocumentApp.create('【テンプレート】サンテ溝上病院_受診・入院報告書（第一報）');
  const body = doc.getBody();
  body.clear();

  const titlePara = body.appendParagraph('ご紹介患者様 受診・入院のご報告（第一報）');
  titlePara.setHeading(DocumentApp.ParagraphHeading.HEADING1);
  titlePara.setAlignment(DocumentApp.HorizontalAlignment.CENTER);

  const datePara = body.appendParagraph('報告日: {{報告日}}');
  datePara.setAlignment(DocumentApp.HorizontalAlignment.RIGHT);

  body.appendParagraph(
    '{{連携先施設名}}\n{{連携先診療科}}　{{連携先医師名}} 先生 御机下\n（送信先FAX番号: {{連携先FAX番号}}）'
  );

  const senderPara = body.appendParagraph(
    'サンテ溝上病院 地域医療連携室\n担当診療科: {{当院担当診療科}} / 担当医師: {{担当医師}}'
  );
  senderPara.setAlignment(DocumentApp.HorizontalAlignment.RIGHT);

  body.appendParagraph(
    '\n平素より当院の地域医療連携に格別のご高配を賜り、厚く御礼申し上げます。\nご紹介いただきました下記患者様が当院を受診されましたので、取り急ぎ第一報をご報告申し上げます。\n'
  );

  const tableData = [
    ['患者氏名', '{{患者氏名}} 様', '当院患者ID', '{{患者ID}}'],
    ['受診・入院日', '{{受診日}}', '受入・送出形態', '{{受入・送出形態}}'],
    ['当院担当診療科', '{{当院担当診療科}}', '当院担当医師', '{{担当医師}}'],
    ['備考・連絡事項', '{{備考}}', '', ''],
  ];

  const table = body.appendTable(tableData);
  table.setBorderWidth(1);

  body.appendParagraph(
    '\n※ 詳細な診療経過・検査結果につきましては、後日改めて担当医より診療情報提供書（返書）にてご報告申し上げます。\nご不明な点がございましたら、地域医療連携室までお問い合わせください。'
  );

  doc.saveAndClose();

  const docId = doc.getId();
  const docUrl = doc.getUrl();
  PropertiesService.getScriptProperties().setProperty(
    SANTE_CONFIG.PROPERTY_KEYS.REPORT_TEMPLATE_DOC_ID,
    docId
  );

  Logger.log(`第一報テンプレートを作成し、REPORT_TEMPLATE_DOC_ID に設定しました: ${docUrl}`);
  return { docId, docUrl };
}

// ============================================================================
// FILE: src/KintoneClient.js
// ============================================================================
/**
 * @fileoverview kintone REST API クライアントモジュール（アプリB / App ID: 195 連携・Phase 2 強化版）
 * - ルックアップ参照元（施設マスター）APIトークンのカンマ連結対応
 * - 連携方向（DIRECTION）フィールド互換対応
 * - 未定義フィールドエラー（GAIA_FC01等）検知時の自動除外リトライ（Auto-Recovery）機能搭載
 */

/**
 * kintone API 通信設定を検証し、エンドポイントURLとヘッダーを構築する
 * ルックアップフィールド（更新用キー）参照用のマスタートークンが設定されている場合はカンマ連結する
 *
 * @return {{baseUrl: string, appId: string, headers: Object<string, string>}}
 */
function getKintoneRequestContext() {
  const secret = getSecretConfig();
  if (!secret.kintoneDomain) {
    throw new Error('スクリプトプロパティ「KINTONE_DOMAIN」が設定されていません。');
  }
  if (!secret.kintoneApiToken) {
    throw new Error('スクリプトプロパティ「KINTONE_API_TOKEN」が設定されていません。');
  }

  // ドメイン文字列に https:// が含まれている場合も安全に正規化
  const cleanDomain = secret.kintoneDomain
    .replace(/^https?:\/\//i, '')
    .replace(/\/+$/, '');

  // アプリBのトークンと施設マスター参照トークンをカンマ区切りで連結（重複排除）
  const rawTokens = [secret.kintoneApiToken, secret.kintoneApiTokenMaster]
    .filter(Boolean)
    .join(',')
    .split(',')
    .map((t) => t.trim())
    .filter(Boolean);
  const combinedToken = Array.from(new Set(rawTokens)).join(',');

  return {
    baseUrl: `https://${cleanDomain}/k/v1/records.json`,
    appId: secret.kintoneAppId || SANTE_CONFIG.KINTONE.DEFAULT_APP_ID,
    headers: {
      'X-Cybozu-API-Token': combinedToken,
    },
  };
}

/**
 * 書類の宛先科（紹介先診療科＝他院からのニーズ）を kintone アプリBの「紹介先診療科」7択へ正規化する。
 * - phase が渡されており、かつ「前方（紹介・受入）」以外（後方等）の場合は、入力値に関わらず必ず '' を返す。
 * - 前方（または phase 未指定の単体呼び出し）では7択へ正規化し、該当しない未登録文字列は '' を返して GAIA_FO01 を防止する。
 *
 * @param {string} rawReferralDept
 * @param {string=} phase
 * @return {string} 7択のいずれか、または空文字 ''
 */
function normalizeReferralDeptOption(rawReferralDept, phase) {
  const phaseStr = String(phase || '').trim();
  if (phaseStr && phaseStr !== SANTE_CONFIG.PHASES.FORWARD) {
    return '';
  }

  const s = normalizeCompactString(rawReferralDept);
  if (!s) return '';

  const validOptions = SANTE_CONFIG.KINTONE.REFERRAL_DEPT_OPTIONS || [
    '脳神経内科外科',
    '整形外科',
    '内科',
    '血管外科',
    'リハビリテーション科',
    '放射線科・検査',
    '指定なし（担当医・救急等）',
  ];

  // すでに7択のいずれかに完全一致
  if (validOptions.includes(s)) {
    return s;
  }

  const upper = s.toUpperCase();

  // 放射線科・検査
  if (
    s.includes('放射線') ||
    upper.includes('MRI') ||
    upper.includes('CT') ||
    s.includes('エコー') ||
    s.includes('内視鏡') ||
    s.includes('画像') ||
    s.includes('検査') ||
    s.includes('読影')
  ) {
    return '放射線科・検査';
  }

  // 指定なし（担当医・救急等）
  if (
    s.includes('指定なし') ||
    s.includes('担当医') ||
    s.includes('救急') ||
    s.includes('御侍史') ||
    s.includes('御机下') ||
    s.includes('一般外来') ||
    s.includes('未指定')
  ) {
    return '指定なし（担当医・救急等）';
  }

  // 血管外科（※脳神経系より先に判定）
  if (s.includes('血管外科') || s.includes('血外')) {
    return '血管外科';
  }

  // 脳神経内科外科
  if (
    s.includes('脳神経') ||
    s.includes('脳外') ||
    s.includes('脳内') ||
    s.includes('脳血管') ||
    s.includes('神経内科')
  ) {
    return '脳神経内科外科';
  }

  // 整形外科
  if (s.includes('整形')) {
    return '整形外科';
  }

  // リハビリテーション科
  if (s.includes('リハ')) {
    return 'リハビリテーション科';
  }

  // 内科
  if (
    s.includes('内科') ||
    s.includes('循環器') ||
    s.includes('消化器') ||
    s.includes('呼吸器') ||
    s.includes('総合診療')
  ) {
    return '内科';
  }

  return '';
}

/**
 * 既存の備考文字列へ退避メモ（extraNote）を重複なく追記する純粋ヘルパー
 * @param {string} rawRemarks
 * @param {string} extraNote
 * @return {string}
 */
function mergeExtraNoteIntoRemarks(rawRemarks, extraNote) {
  let finalRemarks = String(rawRemarks || '').trim();
  const note = String(extraNote || '').trim();
  if (note && !finalRemarks.includes(note)) {
    finalRemarks = finalRemarks ? `${finalRemarks} / ${note}` : note;
  }
  return finalRemarks;
}

/**
 * 当院担当診療科および担当医師名を正規化する（現役医師13名〔常勤7名＋非常勤6名〕・5診療科対応）
 * 退職医（野田明生・佐藤恭一）や選択肢外の医師・診療科はドロップダウン値から除外し、
 * 備考欄への退避テキスト（extraNote）として返すことで GAIA_FO01 エラーを防止する
 *
 * @param {string} rawDept
 * @param {string} rawDoc
 * @param {string=} inquiryCol
 * @param {string=} remarksCol
 * @return {{dept: string, doctor: string, extraNote: string}}
 */
function normalizeOurDeptAndDoctor(rawDept, rawDoc, inquiryCol, remarksCol) {
  let doc = String(rawDoc || '')
    .replace(/[\s\u3000]+/g, '')
    .replace(/^(?:Dr|Ｄｒ)[.．]?/i, '')
    .replace(/(先生|医師|(?:Dr|Ｄｒ)[.．]?)$/i, '');
  let dept = String(rawDept || '').trim();
  let extraNote = '';
  // 現役13名（常勤7名＋非常勤6名）の姓のみ・略称表記およびよくある誤字補正
  const doctorAliasMap = {
    溝上: '溝上泰一朗',
    尤: '尤郁偉',
    劉: '劉軒',
    上床: '上床武史',
    田中: '田中淳',
    田中準: '田中淳',
    奈田: '奈田慎一',
    吉原: '吉原智仁',
    泉: '泉政寛',
    佐々木: '佐々木威治',
    佐々木威浩: '佐々木威治',
    大江: '大江健介',
    大江陽介: '大江健介',
    大江健一: '大江健介',
    村山: '村山賢一郎',
    渡部: '渡部暁夫',
    矢野: '矢野勝巳',
    矢野勝己: '矢野勝巳',
  };
  if (Object.prototype.hasOwnProperty.call(doctorAliasMap, doc)) {
    doc = doctorAliasMap[doc];
  }
  if (!doc && String(inquiryCol || '').includes('佐々木')) {
    doc = '佐々木威治';
  }
  // 医師名から診療科の確定または補完（現役13名）
  if (['溝上泰一朗', '尤郁偉', '劉軒', '上床武史', '田中淳'].includes(doc)) dept = '脳神経内科外科';
  else if (['奈田慎一'].includes(doc)) dept = '血管外科';
  else if (['吉原智仁', '泉政寛', '佐々木威治', '矢野勝巳'].includes(doc)) dept = '整形外科';
  else if (['大江健介', '村山賢一郎', '渡部暁夫'].includes(doc)) dept = '内科';
  // 退職医（野田明生・佐藤恭一）は診療科だけ補完し、医師名は後段で備考へ退避
  else if (doc === '野田明生') dept = '整形外科';
  else if (doc === '佐藤恭一') dept = '内科';
  else {
    if (dept.includes('血管外科') || dept.includes('血外')) dept = '血管外科';
    else if (
      dept.includes('脳神経内科外科') ||
      dept.includes('脳神経外科') ||
      dept.includes('脳神経内科') ||
      dept.includes('脳血管内科') ||
      dept.includes('脳外') ||
      dept.includes('脳内') ||
      dept.includes('血管内科')
    ) {
      dept = '脳神経内科外科';
    }
    else if (dept.includes('整形') || String(inquiryCol || '').includes('整形')) dept = '整形外科';
    else if (dept.includes('リハ')) dept = 'リハビリテーション科';
    else if (
      dept.includes('内科') ||
      dept.includes('循環器') ||
      dept.includes('消化器') ||
      dept === '外科'
    ) {
      dept = '内科';
    }
  }
  const validDepts = SANTE_CONFIG.KINTONE.OUR_DEPT_OPTIONS;
  const validDoctors = SANTE_CONFIG.KINTONE.OUR_DOCTOR_OPTIONS;
  if (dept && !validDepts.includes(dept)) {
    extraNote += `当院科:${dept} `;
    dept = '';
  }
  if (doc && !validDoctors.includes(doc)) {
    extraNote += `旧/他担当医:${doc}`;
    doc = '';
  }
  return { dept: dept, doctor: doc, extraNote: extraNote.trim() };
}

/**
 * 入力シートの1列分のデータから kintone POST 用の record オブジェクトを構築する
 * @param {{
 *   visitDate: string,
 *   patientId: string,
 *   patientName: string,
 *   phase: string,
 *   visitType: string,
 *   lookupKey: string,
 *   facilityName: string,
 *   facilityDept: string,
 *   referralDept?: string,
 *   facilityDoctor: string,
 *   ourDept: string,
 *   ourDoctor: string,
 *   inquiry?: string,
 *   replyStatus: string,
 *   replyDate: string,
 *   firstReportUrl: string,
 *   faxStatus: string,
 *   remarks: string
 * }} item
 * @param {Set<string>=} excludedFieldsSet Auto-Recoveryで除外された未定義フィールドコードのSet
 * @return {Object} kintone record ペイロード
 */
function buildKintonePostRecordPayload(item, excludedFieldsSet) {
  const fc = SANTE_CONFIG.KINTONE.FIELD_CODES;
  const excluded = excludedFieldsSet || new Set();
  const record = {};

  const setField = (fieldCode, value) => {
    if (!fieldCode || excluded.has(fieldCode)) return;
    record[fieldCode] = { value: value };
  };

  if (item.visitDate) {
    setField(fc.VISIT_DATE, formatDateYMD(item.visitDate));
  }
  setField(fc.PATIENT_ID, String(item.patientId || ''));
  setField(fc.PATIENT_NAME, String(item.patientName || ''));

  // 連携フェーズ および 既存アプリB互換の「連携方向」の両方にセット（未定義片方はAuto-Recoveryで自動除外）
  const phaseVal = String(item.phase || '').trim();
  if (phaseVal) {
    setField(fc.PHASE, phaseVal);
  }
  if (
    phaseVal === SANTE_CONFIG.PHASES.FORWARD ||
    phaseVal === SANTE_CONFIG.PHASES.BACKWARD ||
    phaseVal.startsWith('前方') ||
    phaseVal.startsWith('後方')
  ) {
    setField(fc.DIRECTION, phaseVal);
  }

  const rawVisitType = String(item.visitType || '').trim();
  const visitTypeVal = rawVisitType ? normalizeVisitTypeForPhase(rawVisitType, phaseVal) : '';
  if (visitTypeVal) {
    setField(fc.VISIT_TYPE, visitTypeVal);
  }

  // ルックアップキーが存在する場合は更新用キーのみをセットし、施設名はルックアップの自動コピーに任せる
  // ルックアップキーが空のときだけ自由入力として施設名をセットする
  const lookupKeyStr = String(item.lookupKey || '').trim();
  if (lookupKeyStr) {
    setField(fc.LOOKUP_KEY, lookupKeyStr);
  } else if (item.facilityName) {
    setField(fc.FACILITY_NAME, String(item.facilityName));
  }

  const facilityDeptStr = String(item.facilityDept || '');
  setField(fc.FACILITY_DEPT, facilityDeptStr);
  // 「紹介先診療科」は連携先診療科（facilityDept）を流用せず、独立項目 referralDept のみを前方限定で7択正規化送信する
  const normalizedReferralDept = normalizeReferralDeptOption(item.referralDept, phaseVal);
  if (normalizedReferralDept) {
    setField(fc.REFERRAL_DEPT, normalizedReferralDept);
  }

  setField(fc.FACILITY_DOCTOR, String(item.facilityDoctor || ''));

  // 当院担当診療科・担当医師の13名正規化（空のドロップダウン値は送信せず、退職医・選択肢外は備考へ退避）
  const rawRemarks = String(item.remarks || '').trim();
  const normalizedOur = normalizeOurDeptAndDoctor(
    item.ourDept,
    item.ourDoctor,
    item.inquiry || '',
    rawRemarks
  );
  if (normalizedOur.dept) {
    setField(fc.OUR_DEPT, normalizedOur.dept);
  }
  if (normalizedOur.doctor) {
    setField(fc.OUR_DOCTOR, normalizedOur.doctor);
  }

  const replyStatusVal = String(item.replyStatus || '').trim();
  if (replyStatusVal) {
    setField(fc.REPLY_STATUS, replyStatusVal);
  }

  if (item.replyDate) {
    setField(fc.REPLY_DATE, formatDateYMD(item.replyDate));
  }
  setField(fc.FIRST_REPORT_URL, String(item.firstReportUrl || ''));
  const faxStatusVal = String(item.faxStatus || '').trim();
  if (faxStatusVal) {
    setField(fc.FAX_STATUS, faxStatusVal);
  }

  const finalRemarks = mergeExtraNoteIntoRemarks(rawRemarks, normalizedOur.extraNote);
  setField(fc.REMARKS, finalRemarks);

  return record;
}

/**
 * kintone APIエラーレスポンス（GAIA_FC01等）を解析し、
 * アプリB側に存在しない（またはルックアップコピー先等で直接書き込み不可の）フィールドコードを抽出する
 *
 * @param {string} responseText kintoneエラーレスポンスJSON文字列
 * @param {Array<string>} candidateFieldCodes 現在送信中のフィールドコード一覧
 * @param {Set<string>} alreadyExcluded 既に除外済みのフィールドコードSet
 * @return {Array<string>} 新たに除外すべきフィールドコード配列
 */
function extractMissingFieldCodesFromError(responseText, candidateFieldCodes, alreadyExcluded) {
  const detected = new Set();
  if (!responseText) return [];

  let parsed = null;
  try {
    parsed = JSON.parse(responseText);
  } catch (e) {
    // JSON以外のレスポンスの場合は空配列
    return [];
  }

  const code = String(parsed.code || '');
  const message = String(parsed.message || '');
  const isFieldErrorCode =
    code === 'GAIA_FC01' ||
    code === 'CB_VA01' ||
    message.includes('フィールド') ||
    message.toLowerCase().includes('field');

  if (!isFieldErrorCode) {
    return [];
  }

  // 1. エラーメッセージ内の括弧 `（フィールド名）` または `(fieldCode)` から抽出
  const bracketRegex = /[（(]([^）)]+)[）)]/g;
  let match;
  while ((match = bracketRegex.exec(message)) !== null) {
    const candidate = match[1].trim();
    if (candidate && !alreadyExcluded.has(candidate) && candidateFieldCodes.includes(candidate)) {
      detected.add(candidate);
    }
  }

  // 2. parsed.errors オブジェクトのキー（例: "records[0].第一報URL.value" や "record.返書ステータス.value"）から抽出
  if (parsed.errors && typeof parsed.errors === 'object') {
    Object.keys(parsed.errors).forEach((errKey) => {
      const errDetail = parsed.errors[errKey];
      const errMsgs = (errDetail && Array.isArray(errDetail.messages) ? errDetail.messages : []).join(' ');
      const isRecoverableFieldErr =
        code === 'GAIA_FC01' ||
        errMsgs.includes('見つかりません') ||
        errMsgs.includes('存在しません') ||
        errMsgs.includes('指定できません') ||
        errMsgs.toLowerCase().includes('not found');

      const keyMatch = errKey.match(/^records?(?:\[\d+\])?\.([^.]+)(?:\.value)?$/);
      if (keyMatch && isRecoverableFieldErr) {
        const fcName = keyMatch[1].trim();
        if (fcName && !alreadyExcluded.has(fcName)) {
          detected.add(fcName);
        }
      }
    });
  }

  // 3. GAIA_FC01 で括弧抽出できなかった場合のフォールバック: 拡張フィールド群がレスポンス本文に含まれているか確認
  if (detected.size === 0 && code === 'GAIA_FC01') {
    candidateFieldCodes.forEach((fcName) => {
      if (!alreadyExcluded.has(fcName) && responseText.includes(fcName)) {
        detected.add(fcName);
      }
    });
  }

  return Array.from(detected);
}

/**
 * Auto-Recovery機能付き kintone `/k/v1/records.json` リクエスト送信共通ヘルパー
 * 未定義フィールドエラー（GAIA_FC01等）発生時、該当フィールドを自動除外してリトライ送信する
 *
 * @param {'post'|'put'} method
 * @param {{baseUrl: string, appId: string, headers: Object<string, string>}} ctx
 * @param {function(Set<string>): Array<Object>} buildRecordsFn excludedFieldsSetを受け取りrecords配列を返す関数
 * @param {Set<string>} sharedExcludedFields チャンク間で共有する除外フィールドSet
 * @param {string} errorContextTitle Slackエラー通知用タイトル
 * @param {Object} errorMeta Slackエラー通知用メタデータ
 * @return {Object} パース済みのkintoneレスポンスオブジェクト
 */
function sendKintoneRequestWithAutoRecovery(
  method,
  ctx,
  buildRecordsFn,
  sharedExcludedFields,
  errorContextTitle,
  errorMeta
) {
  const maxRetries = SANTE_CONFIG.KINTONE.MAX_AUTO_RECOVERY_RETRIES || 8;
  const allCandidateCodes = Object.values(SANTE_CONFIG.KINTONE.FIELD_CODES);

  for (let attempt = 0; attempt <= maxRetries; attempt++) {
    const recordsPayload = buildRecordsFn(sharedExcludedFields);
    const body = {
      app: Number(ctx.appId) || ctx.appId,
      records: recordsPayload,
    };

    let response;
    try {
      response = UrlFetchApp.fetch(ctx.baseUrl, {
        method: method,
        contentType: 'application/json',
        headers: ctx.headers,
        payload: JSON.stringify(body),
        muteHttpExceptions: true,
      });
    } catch (networkErr) {
      notifySlackError(
        `${errorContextTitle} ネットワーク通信失敗`,
        'kintone API通信中にネットワークエラーが発生しました',
        errorMeta,
        { includeStack: false }
      );
      throw new Error(`${errorContextTitle} 通信中にネットワークエラーが発生しました`);
    }

    const statusCode = response.getResponseCode();
    const responseText = response.getContentText();

    if (statusCode >= 200 && statusCode < 300) {
      return JSON.parse(responseText);
    }

    // エラー発生時: 未定義フィールドによるエラーか判定し、該当フィールドを除外してリトライ
    const newlyDetectedFields = extractMissingFieldCodesFromError(
      responseText,
      allCandidateCodes,
      sharedExcludedFields
    );

    if (newlyDetectedFields.length > 0 && attempt < maxRetries) {
      newlyDetectedFields.forEach((fc) => sharedExcludedFields.add(fc));
      Logger.log(
        `[kintone Auto-Recovery] 未定義フィールドを検知したためペイロードから除外してリトライします (${attempt + 1}/${maxRetries}): ${newlyDetectedFields.join(', ')}`
      );
      continue;
    }

    let errorCode = 'UNKNOWN';
    const errorFieldCodes = [];
    try {
      const parsedErr = JSON.parse(responseText);
      if (parsedErr && parsedErr.code) {
        errorCode = String(parsedErr.code);
      }
      if (parsedErr && parsedErr.errors && typeof parsedErr.errors === 'object') {
        Object.keys(parsedErr.errors).forEach((errKey) => {
          const keyMatch = errKey.match(/^records?(?:\[\d+\])?\.([^.]+)(?:\.value)?$/);
          const fieldName = keyMatch ? keyMatch[1].trim() : errKey.trim();
          if (fieldName && !errorFieldCodes.includes(fieldName)) {
            errorFieldCodes.push(fieldName);
          }
        });
      }
    } catch (_) {
      // レスポンス本文やレコード値はSlackや例外メッセージへ出さない
    }

    const safeErrorSummary =
      errorFieldCodes.length > 0
        ? `HTTP ${statusCode} / code: ${errorCode} / fields: ${errorFieldCodes.join(', ')}`
        : `HTTP ${statusCode} / code: ${errorCode}`;

    notifySlackError(
      `${errorContextTitle} APIエラー (HTTP ${statusCode})`,
      safeErrorSummary,
      {
        ...errorMeta,
        httpStatus: String(statusCode),
        errorCode: errorCode,
        errorFields: errorFieldCodes.join(', ') || 'なし',
        excludedFields: Array.from(sharedExcludedFields).join(', ') || 'なし',
      },
      { includeStack: false }
    );
    throw new Error(`${errorContextTitle} APIエラー (HTTP ${statusCode}, code: ${errorCode})`);
  }

  throw new Error(`${errorContextTitle}: Auto-Recoveryのリトライ上限(${maxRetries}回)を超過しました。`);
}

/**
 * 【要件B-2】kintone アプリB（ID: 195）へ複数レコードを一括POST（新規登録）する
 * 100件を超える場合も自動でチャンク分割して送信し、未定義フィールドがあれば自動除外リトライした上で
 * 発番された全レコードID配列を返す
 *
 * @param {Array<Object>} recordsData 登録対象のレコードオブジェクト配列
 * @param {{onChunkSuccess?: function(Array<Object>, Array<string>, number): void}=} options チャンク成功時コールバック
 * @return {{ids: Array<string>, revisions: Array<string>, excludedFields: Array<string>}}
 */
function postRecordsToKintoneBatch(recordsData, options) {
  if (!recordsData || recordsData.length === 0) {
    return { ids: [], revisions: [], excludedFields: [] };
  }

  const ctx = getKintoneRequestContext();
  const batchLimit = SANTE_CONFIG.KINTONE.BATCH_LIMIT;
  const allIds = [];
  const allRevisions = [];
  const sharedExcludedFields = new Set();
  const onChunkSuccess =
    options && typeof options.onChunkSuccess === 'function' ? options.onChunkSuccess : null;

  for (let offset = 0; offset < recordsData.length; offset += batchLimit) {
    const chunk = recordsData.slice(offset, offset + batchLimit);

    const parsed = sendKintoneRequestWithAutoRecovery(
      'post',
      ctx,
      (excludedSet) => chunk.map((item) => buildKintonePostRecordPayload(item, excludedSet)),
      sharedExcludedFields,
      'kintone 一括POST',
      {
        appId: ctx.appId,
        chunkSize: chunk.length,
      }
    );

    const chunkIds = Array.isArray(parsed.ids) ? parsed.ids.map((id) => String(id)) : [];
    chunkIds.forEach((id) => allIds.push(id));
    if (Array.isArray(parsed.revisions)) {
      parsed.revisions.forEach((rev) => allRevisions.push(String(rev)));
    }
    if (onChunkSuccess) {
      onChunkSuccess(chunk, chunkIds, offset);
    }
  }

  return {
    ids: allIds,
    revisions: allRevisions,
    excludedFields: Array.from(sharedExcludedFields),
  };
}

/**
 * 【要件B-3】kintone アプリB（ID: 195）の既存レコードに対して「返書日」および「返書ステータス」を一括PUT更新する
 * アプリB側に「返書ステータス」フィールドが存在しない場合も Auto-Recovery により「返書日」のみで安全に更新を完遂する
 *
 * @param {Array<{
 *   kintoneRecordId: string,
 *   replyDate: string,
 *   replyStatus?: string
 * }>} putTargets
 * @return {{updatedIds: Array<string>, excludedFields: Array<string>}}
 */
function putReplyDatesToKintoneBatch(putTargets) {
  if (!putTargets || putTargets.length === 0) {
    return { updatedIds: [], excludedFields: [] };
  }

  const ctx = getKintoneRequestContext();
  const fc = SANTE_CONFIG.KINTONE.FIELD_CODES;
  const batchLimit = SANTE_CONFIG.KINTONE.BATCH_LIMIT;

  // 同一バッチ内で同じ kintoneRecordId が重複すると kintone PUT API がエラーになるため重複排除
  const dedupMap = new Map();
  putTargets.forEach((t) => {
    const idStr = String(t.kintoneRecordId || '').trim();
    if (!idStr) return;
    dedupMap.set(idStr, {
      kintoneRecordId: idStr,
      replyDate: formatDateYMD(t.replyDate) || formatDateYMD(new Date()),
      replyStatus: t.replyStatus || SANTE_CONFIG.REPLY_STATUS.COMPLETED,
    });
  });

  const uniqueTargets = Array.from(dedupMap.values());
  if (uniqueTargets.length === 0) {
    return { updatedIds: [], excludedFields: [] };
  }

  const updatedIds = [];
  const sharedExcludedFields = new Set();

  for (let offset = 0; offset < uniqueTargets.length; offset += batchLimit) {
    const chunk = uniqueTargets.slice(offset, offset + batchLimit);

    const parsed = sendKintoneRequestWithAutoRecovery(
      'put',
      ctx,
      (excludedSet) =>
        chunk.map((target) => {
          const recObj = {};
          if (!excludedSet.has(fc.REPLY_DATE)) {
            recObj[fc.REPLY_DATE] = { value: target.replyDate };
          }
          if (!excludedSet.has(fc.REPLY_STATUS)) {
            recObj[fc.REPLY_STATUS] = { value: target.replyStatus };
          }
          return {
            id: Number(target.kintoneRecordId) || target.kintoneRecordId,
            record: recObj,
          };
        }),
      sharedExcludedFields,
      'kintone 一括PUT（返書消込）',
      {
        appId: ctx.appId,
        targetIds: chunk.map((c) => c.kintoneRecordId).join(', '),
      }
    );

    if (Array.isArray(parsed.records)) {
      parsed.records.forEach((r) => updatedIds.push(String(r.id)));
    } else {
      chunk.forEach((c) => updatedIds.push(c.kintoneRecordId));
    }
  }

  return {
    updatedIds,
    excludedFields: Array.from(sharedExcludedFields),
  };
}

/**
 * kintone 施設マスター（医療機関・施設等データベース / App ID: 175）のレコードから
 * フィールド値を安全に文字列として抽出する
 * @param {Object} rec
 * @param {string} fieldCode
 * @return {string}
 */
function extractKintoneFieldValue(rec, fieldCode) {
  if (!rec || !fieldCode) return '';
  const field = rec[fieldCode];
  if (field && typeof field === 'object' && Object.prototype.hasOwnProperty.call(field, 'value')) {
    return field.value !== null && field.value !== undefined ? String(field.value).trim() : '';
  }
  return field !== null && field !== undefined ? String(field).trim() : '';
}

/**
 * kintone 施設マスター（App ID: 175）から全件レコードを ID シーク方式でページネーション取得する
 * - 認証には `KINTONE_API_TOKEN_MASTER` を使用
 * - `レコード番号 > <lastId> order by レコード番号 asc limit 500` で1,000件超にも対応
 * - `fields` クエリパラメータで必要6項目のみ取得して通信量を削減
 * - HTTPエラー時はレスポンス本文・トークンを一切漏らさず HTTPステータスとエラーコードのみで例外送出
 *
 * @return {Array<{
 *   recordId: string,
 *   lookupKey: string,
 *   officialName: string,
 *   corpName: string,
 *   address: string,
 *   faxNumber: string
 * }>}
 */
function fetchAllFacilityMasterRecordsFromKintone() {
  const secret = getSecretConfig();
  if (!secret.kintoneDomain) {
    throw new Error('スクリプトプロパティ「KINTONE_DOMAIN」が設定されていません。');
  }
  if (!secret.kintoneApiTokenMaster) {
    throw new Error(
      'スクリプトプロパティ「KINTONE_API_TOKEN_MASTER」が設定されていません。施設マスター（App ID: 175）の閲覧権限を持つAPIトークンを設定してください。'
    );
  }

  const cleanDomain = secret.kintoneDomain
    .replace(/^https?:\/\//i, '')
    .replace(/\/+$/, '');
  const masterAppId = secret.kintoneMasterAppId || SANTE_CONFIG.KINTONE.DEFAULT_MASTER_APP_ID;
  const fc = SANTE_CONFIG.KINTONE.MASTER_FIELD_CODES;
  const requiredFields = [
    fc.RECORD_ID,
    fc.LOOKUP_KEY,
    fc.OFFICIAL_NAME,
    fc.CORP_NAME,
    fc.ADDRESS,
    fc.FAX_NUMBER,
  ];
  const fieldsQuery = requiredFields
    .map((code, idx) => `fields[${idx}]=${encodeURIComponent(code)}`)
    .join('&');

  const pageLimit = 500;
  const maxPages = 50; // 無限ループ防止上限（最大25,000件）
  const allRecords = [];
  let lastRecordId = 0;

  for (let page = 0; page < maxPages; page++) {
    const queryStr = `${fc.RECORD_ID} > ${lastRecordId} order by ${fc.RECORD_ID} asc limit ${pageLimit}`;
    const url =
      `https://${cleanDomain}/k/v1/records.json` +
      `?app=${encodeURIComponent(masterAppId)}` +
      `&${fieldsQuery}` +
      `&query=${encodeURIComponent(queryStr)}`;

    let response;
    try {
      response = UrlFetchApp.fetch(url, {
        method: 'get',
        headers: {
          'X-Cybozu-API-Token': secret.kintoneApiTokenMaster,
        },
        muteHttpExceptions: true,
      });
    } catch (_) {
      throw new Error('kintone 施設マスター取得中にネットワークエラーが発生しました');
    }

    const statusCode = response.getResponseCode();
    const responseText = response.getContentText();

    if (statusCode < 200 || statusCode >= 300) {
      let errorCode = 'UNKNOWN';
      try {
        const parsedErr = JSON.parse(responseText);
        if (parsedErr && parsedErr.code) {
          errorCode = String(parsedErr.code);
        }
      } catch (_) {
        // レスポンス本文やトークンは一切例外メッセージ・ログへ含めない
      }
      throw new Error(`kintone 施設マスター取得APIエラー (HTTP ${statusCode}, code: ${errorCode})`);
    }

    let parsed;
    try {
      parsed = JSON.parse(responseText);
    } catch (_) {
      throw new Error('kintone 施設マスター取得APIのレスポンス解析に失敗しました');
    }

    const pageRecords = parsed && Array.isArray(parsed.records) ? parsed.records : [];
    if (pageRecords.length === 0) {
      break;
    }

    let maxIdInPage = lastRecordId;
    pageRecords.forEach((rawRec) => {
      const recIdStr =
        extractKintoneFieldValue(rawRec, fc.RECORD_ID) ||
        extractKintoneFieldValue(rawRec, '$id');
      const numericId = parseInt(recIdStr, 10);
      if (!isNaN(numericId) && numericId > maxIdInPage) {
        maxIdInPage = numericId;
      }

      allRecords.push({
        recordId: recIdStr,
        lookupKey: extractKintoneFieldValue(rawRec, fc.LOOKUP_KEY),
        officialName: extractKintoneFieldValue(rawRec, fc.OFFICIAL_NAME),
        corpName: extractKintoneFieldValue(rawRec, fc.CORP_NAME),
        address: extractKintoneFieldValue(rawRec, fc.ADDRESS),
        faxNumber: extractKintoneFieldValue(rawRec, fc.FAX_NUMBER),
      });
    });

    if (pageRecords.length < pageLimit) {
      break;
    }
    if (maxIdInPage <= lastRecordId) {
      throw new Error('kintone 施設マスター取得のページングIDが進展しないため中断しました');
    }
    if (page === maxPages - 1) {
      throw new Error(`kintone 施設マスター取得の最大ページ上限(${maxPages}ページ)を超過しました`);
    }
    lastRecordId = maxIdInPage;
  }

  return allRecords;
}

// ============================================================================
// FILE: src/ReminderService.js
// ============================================================================
/**
 * @fileoverview 未返書リスト抽出 ＆ LINE WORKS / Slack 定期リマインド通知モジュール (Phase 2)
 * サンテ溝上病院 地域連携・紹介返書管理＆第一報自動化システム (SANTE-BRIDGE)
 *
 * kintone APIを消費せず、スプレッドシートの「年度別連携台帳（当年度＋前年度）」を直接高速スキャンし、
 * 前方紹介の未返書案件を担当医師別にグルーピング・経過日数バッジ付与の上、
 * LINE WORKS Bot（プレーンテキスト形式）および Slack へ通知する。
 */

const REMINDER_BADGE = Object.freeze({
  URGENT_14D: '🚨', // 14日以上経過（至急・最優先フォロー）
  WARN_7D: '⚠️',    // 7日〜13日経過（医師への作成依頼タイミング）
  RECENT: '📌',     // 7日未満（直近受診・経過観察）
});

const REMINDER_TRIGGER_HANDLER = 'runScheduledUnrepliedReminder';

/**
 * 基準日と受診日（YYYY-MM-DD）から経過日数（日単位）を算出する
 * @param {string|Date} visitDateInput
 * @param {Date=} baseDateInput
 * @return {number} 経過日数（0以上）
 */
function calculateElapsedDays(visitDateInput, baseDateInput) {
  const visitYmd = formatDateYMD(visitDateInput);
  if (!visitYmd) return 0;

  const baseYmd = formatDateYMD(baseDateInput || new Date());
  const visitParts = visitYmd.split('-').map((n) => parseInt(n, 10));
  const baseParts = baseYmd.split('-').map((n) => parseInt(n, 10));

  if (visitParts.length < 3 || baseParts.length < 3) return 0;

  const visitUtc = Date.UTC(visitParts[0], visitParts[1] - 1, visitParts[2]);
  const baseUtc = Date.UTC(baseParts[0], baseParts[1] - 1, baseParts[2]);
  const diffDays = Math.floor((baseUtc - visitUtc) / (1000 * 60 * 60 * 24));
  return diffDays >= 0 ? diffDays : 0;
}

/**
 * 経過日数に応じた3段階の優先度バッジを返す
 * - 14日以上経過: 🚨（至急・最優先フォロー）
 * - 7日〜13日経過: ⚠️（医師への作成依頼タイミング）
 * - 7日未満: 📌（直近受診・経過観察）
 *
 * @param {number} elapsedDays
 * @return {string}
 */
function getElapsedBadge(elapsedDays) {
  if (elapsedDays >= 14) return REMINDER_BADGE.URGENT_14D;
  if (elapsedDays >= 7) return REMINDER_BADGE.WARN_7D;
  return REMINDER_BADGE.RECENT;
}

/**
 * YYYY-MM-DD 文字列を MM/dd 形式に変換する
 * @param {string} ymd
 * @return {string}
 */
function formatShortMonthDay(ymd) {
  const norm = formatDateYMD(ymd);
  const m = norm.match(/^\d{4}-(\d{2})-(\d{2})$/);
  if (!m) return norm || '--/--';
  return `${m[1]}/${m[2]}`;
}

/**
 * 日付を「YYYY/MM/dd(曜)」形式で返す
 * @param {Date=} dateObj
 * @return {string}
 */
function formatDateWithJapaneseWeekday(dateObj) {
  const d = dateObj || new Date();
  const ymdSlash = Utilities.formatDate(d, 'Asia/Tokyo', 'yyyy/MM/dd');
  const weekdays = ['日', '月', '火', '水', '木', '金', '土'];
  const jstStr = Utilities.formatDate(d, 'Asia/Tokyo', 'yyyy-MM-dd');
  const parts = jstStr.split('-').map((n) => parseInt(n, 10));
  const localDate = new Date(parts[0], parts[1] - 1, parts[2]);
  const wd = weekdays[localDate.getDay()] || '';
  return `${ymdSlash}(${wd})`;
}

/**
 * 医師名末尾の「先生」重複を防ぐためコア医師名を整形する
 * @param {string} rawDoctor
 * @param {string} fallbackText
 * @return {string}
 */
function cleanDoctorDisplayName(rawDoctor, fallbackText) {
  const trimmed = String(rawDoctor || '')
    .replace(/(先生|医師)+$/g, '')
    .trim();
  return trimmed || fallbackText;
}

/**
 * 当年度＋前年度の連携台帳（または渡されたレコード配列）から
 * 第一報FAX送信状況（Q列）が「未送信」の件数を集計する
 *
 * @param {Array<Array<*>|Object>|Date=} recordsOrBaseDate レコード配列（純粋関数呼び出し）または基準日
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet=} ss
 * @return {number} FAX未送信件数
 */
function countUnsentFirstReportFax(recordsOrBaseDate, ss) {
  const idx = SANTE_CONFIG.LEDGER_COLUMNS.INDEX;
  const unsentStatus = SANTE_CONFIG.FAX_STATUS.UNSENT;
  let count = 0;

  if (Array.isArray(recordsOrBaseDate)) {
    recordsOrBaseDate.forEach((rec) => {
      if (!rec) return;
      const faxStatus = Array.isArray(rec)
        ? String(rec[idx.FAX_STATUS] || '').trim()
        : String(rec.faxStatus || rec['FAX送信状況'] || '').trim();
      if (faxStatus === unsentStatus) {
        count++;
      }
    });
    return count;
  }

  const nowDate = recordsOrBaseDate || new Date();
  const candidateSheets = getCandidateLedgerSheets(nowDate, ss);
  candidateSheets.forEach(({ sheet }) => {
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) return;
    const values = sheet
      .getRange(2, 1, lastRow - 1, SANTE_CONFIG.LEDGER_COLUMNS.HEADERS.length)
      .getValues();
    for (let i = 0; i < values.length; i++) {
      if (String(values[i][idx.FAX_STATUS] || '').trim() === unsentStatus) {
        count++;
      }
    }
  });

  return count;
}

/**
 * 当年度および前年度の連携台帳シートを走査し、未返書の前方紹介レコードおよびFAX未送信件数を抽出する
 *
 * 抽出条件:
 * - ロック4（`isLock4UnrepliedForward`）を満たす（F列が前方紹介、O列返書日が空欄、
 *   N列返書ステータスが完了・返書不要（医師判断）・対象外ではない）
 * - `SANTE_CONFIG.REPLY_TRACKING_START_DATE` が `YYYY-MM-DD` で設定されている場合、
 *   その日より前の受診日は抽出対象外とする
 *
 * @param {Date=} baseDate
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet=} ss
 * @param {string=} trackingStartDateOverride カットオフ開始日（YYYY-MM-DD）の検証用オーバーライド
 * @return {{
 *   totalCount: number,
 *   outpatientExamCount: number,
 *   inpatientCount: number,
 *   over14DaysCount: number,
 *   over7DaysCount: number,
 *   under7DaysCount: number,
 *   unsentFaxCount: number,
 *   outpatientExamItems: Array<Object>,
 *   inpatientItems: Array<Object>,
 *   groupedByDoctor: Array<{
 *     doctorName: string,
 *     items: Array<{
 *       sheetName: string,
 *       rowNumber: number,
 *       kintoneRecordId: string,
 *       visitDate: string,
 *       visitDateShort: string,
 *       elapsedDays: number,
 *       badge: string,
 *       visitType: string,
 *       patientId: string,
 *       patientName: string,
 *       facilityName: string,
 *       facilityDoctor: string,
 *       ourDept: string,
 *       ourDoctor: string
 *     }>
 *   }>
 * }}
 */
function extractUnrepliedReferrals(baseDate, ss, trackingStartDateOverride) {
  const nowDate = baseDate || new Date();
  const candidateSheets = getCandidateLedgerSheets(nowDate, ss);
  const idx = SANTE_CONFIG.LEDGER_COLUMNS.INDEX;
  const rawCutoff =
    trackingStartDateOverride !== undefined
      ? trackingStartDateOverride
      : SANTE_CONFIG.REPLY_TRACKING_START_DATE;
  const cutoffDate = formatDateYMD(rawCutoff);

  const extractedItems = [];
  let over14DaysCount = 0;
  let over7DaysCount = 0;
  let under7DaysCount = 0;

  candidateSheets.forEach(({ sheet, sheetName }) => {
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) return;

    const values = sheet
      .getRange(2, 1, lastRow - 1, SANTE_CONFIG.LEDGER_COLUMNS.HEADERS.length)
      .getValues();

    for (let i = 0; i < values.length; i++) {
      const row = values[i];
      const phaseStr = String(row[idx.PHASE] || '').trim();
      const replyStatusStr = String(row[idx.REPLY_STATUS] || '').trim();

      // ロック4と共通判定（前方紹介 かつ 返書日空欄 かつ 作成・送付完了／返書不要（医師判断）／対象外ではない）
      if (!isLock4UnrepliedForward(phaseStr, replyStatusStr, row[idx.REPLY_DATE])) {
        continue;
      }

      const visitDate = formatDateYMD(row[idx.VISIT_DATE]);
      if (!visitDate) continue;

      // カットオフ開始日（REPLY_TRACKING_START_DATE）より前の受診日は抽出対象外
      if (cutoffDate && visitDate < cutoffDate) {
        continue;
      }

      const elapsedDays = calculateElapsedDays(visitDate, nowDate);
      const badge = getElapsedBadge(elapsedDays);

      if (elapsedDays >= 14) {
        over14DaysCount++;
      } else if (elapsedDays >= 7) {
        over7DaysCount++;
      } else {
        under7DaysCount++;
      }

      const rawOurDoctor = String(row[idx.OUR_DOCTOR] || '').trim();
      const ourDoctor = rawOurDoctor ? cleanDoctorDisplayName(rawOurDoctor, '担当医未定') : '担当医未定';

      extractedItems.push({
        sheetName: sheetName,
        rowNumber: i + 2,
        kintoneRecordId: String(row[idx.KINTONE_RECORD_ID] || '').trim(),
        visitDate: visitDate,
        visitDateShort: formatShortMonthDay(visitDate),
        elapsedDays: elapsedDays,
        badge: badge,
        visitType: String(row[idx.VISIT_TYPE] || SANTE_CONFIG.VISIT_TYPES.OUTPATIENT).trim(),
        patientId: String(row[idx.PATIENT_ID] || '未登録').trim() || '未登録',
        patientName: String(row[idx.PATIENT_NAME] || '氏名未入力').trim() || '氏名未入力',
        facilityName: String(row[idx.FACILITY_NAME] || '施設名未入力').trim() || '施設名未入力',
        facilityDoctor: cleanDoctorDisplayName(row[idx.FACILITY_DOCTOR], '担当医'),
        ourDept: String(row[idx.OUR_DEPT] || '').trim(),
        ourDoctor: ourDoctor,
      });
    }
  });

  // 外来・検査（要優先）と入院（経過フォロー）に分離し、それぞれ受診日昇順（古い順＝経過日数が長い順）に並べる
  const sortByVisitDateAsc = (a, b) => {
    if (a.visitDate !== b.visitDate) {
      return a.visitDate.localeCompare(b.visitDate);
    }
    if (b.elapsedDays !== a.elapsedDays) {
      return b.elapsedDays - a.elapsedDays;
    }
    return a.rowNumber - b.rowNumber;
  };
  const inpatientType = SANTE_CONFIG.VISIT_TYPES.INPATIENT;
  const outpatientExamItems = extractedItems
    .filter((item) => item.visitType !== inpatientType)
    .sort(sortByVisitDateAsc);
  const inpatientItems = extractedItems
    .filter((item) => item.visitType === inpatientType)
    .sort(sortByVisitDateAsc);

  // 当院担当医師（M列）ごとにグルーピング
  const doctorMap = new Map();
  extractedItems.forEach((item) => {
    if (!doctorMap.has(item.ourDoctor)) {
      doctorMap.set(item.ourDoctor, []);
    }
    doctorMap.get(item.ourDoctor).push(item);
  });

  // 各医師グループ内を経過日数が長い順（古い受診日順）にソート
  const groupedByDoctor = [];
  doctorMap.forEach((items, doctorName) => {
    items.sort((a, b) => {
      if (b.elapsedDays !== a.elapsedDays) {
        return b.elapsedDays - a.elapsedDays;
      }
      return a.visitDate.localeCompare(b.visitDate);
    });
    groupedByDoctor.push({
      doctorName: doctorName,
      items: items,
    });
  });

  // 医師グループの並び順: 最長経過日数が大きい医師順（「担当医未定」は末尾）
  groupedByDoctor.sort((a, b) => {
    if (a.doctorName === '担当医未定') return 1;
    if (b.doctorName === '担当医未定') return -1;
    const maxA = a.items.length > 0 ? a.items[0].elapsedDays : 0;
    const maxB = b.items.length > 0 ? b.items[0].elapsedDays : 0;
    if (maxB !== maxA) return maxB - maxA;
    return b.items.length - a.items.length;
  });

  const unsentFaxCount = countUnsentFirstReportFax(nowDate, ss);

  return {
    totalCount: extractedItems.length,
    outpatientExamCount: outpatientExamItems.length,
    inpatientCount: inpatientItems.length,
    over14DaysCount: over14DaysCount,
    over7DaysCount: over7DaysCount,
    under7DaysCount: under7DaysCount,
    unsentFaxCount: unsentFaxCount,
    outpatientExamItems: outpatientExamItems,
    inpatientItems: inpatientItems,
    groupedByDoctor: groupedByDoctor,
  };
}

/**
 * LINE WORKS向けにMarkdown記号（* 等）を一切含まないプレーンテキスト＋絵文字・罫線形式で
 * 未返書リマインドメッセージ（「外来・検査」と「入院」の2セクション分離＋第一報FAX未送信アラート）を構築する
 *
 * @param {ReturnType<typeof extractUnrepliedReferrals>} reportData
 * @param {Date=} baseDate
 * @return {string}
 */
function buildUnrepliedReminderPlainText(reportData, baseDate) {
  const dateHeader = formatDateWithJapaneseWeekday(baseDate || new Date());
  const total = reportData.totalCount || 0;
  const over14 = reportData.over14DaysCount || 0;
  const unsentFaxCount = Number(reportData.unsentFaxCount || 0);

  // 外来・検査 / 入院リストを準備（groupedByDoctor のみ渡された場合も後方互換で自動分離）
  const inpatientType = SANTE_CONFIG.VISIT_TYPES.INPATIENT;
  const sortByVisitDateAsc = (a, b) => {
    const da = String(a.visitDate || '');
    const db = String(b.visitDate || '');
    if (da !== db) return da.localeCompare(db);
    return (b.elapsedDays || 0) - (a.elapsedDays || 0);
  };

  let outpatientExamItems;
  let inpatientItems;
  if (
    Array.isArray(reportData.outpatientExamItems) &&
    Array.isArray(reportData.inpatientItems)
  ) {
    outpatientExamItems = reportData.outpatientExamItems.slice().sort(sortByVisitDateAsc);
    inpatientItems = reportData.inpatientItems.slice().sort(sortByVisitDateAsc);
  } else {
    const allItems = [];
    (reportData.groupedByDoctor || []).forEach((g) => {
      (g.items || []).forEach((item) => allItems.push(item));
    });
    outpatientExamItems = allItems
      .filter((item) => item.visitType !== inpatientType)
      .sort(sortByVisitDateAsc);
    inpatientItems = allItems
      .filter((item) => item.visitType === inpatientType)
      .sort(sortByVisitDateAsc);
  }

  const lines = [
    '━━━━━━━━━━━━━━━━━━━━',
    '📋 【地域連携室】紹介患者 返書未作成リマインド',
    `集計日: ${dateHeader}`,
    `未作成合計: ${total}件（外来・検査: ${outpatientExamItems.length}件 / 入院: ${inpatientItems.length}件 / 14日以上経過: ${over14}件）`,
    '━━━━━━━━━━━━━━━━━━━━',
  ];

  const appendFaxAlertIfNeeded = () => {
    if (unsentFaxCount > 0) {
      lines.push('');
      lines.push(
        `📠 第一報FAX未送信：${unsentFaxCount}件（台帳Q列／📋 未返書・FAX未送信一覧をご確認ください）`
      );
    }
  };

  if (total === 0) {
    lines.push('');
    lines.push('✅ 現在、未返書の前方紹介案件はありません。');
    appendFaxAlertIfNeeded();
    lines.push('━━━━━━━━━━━━━━━━━━━━');
    return lines.join('\n');
  }

  lines.push('🚨:14日以上経過(至急) ⚠️:7〜13日経過 📌:7日未満');

  const appendSection = (sectionTitle, items) => {
    lines.push('');
    lines.push('────────────────────');
    lines.push(`${sectionTitle}（${items.length}件）`);
    lines.push('────────────────────');

    if (items.length === 0) {
      lines.push('該当なし');
      return;
    }

    items.forEach((item, idx) => {
      if (idx > 0) {
        lines.push('');
      }
      const ourDocLabel =
        item.ourDoctor && item.ourDoctor !== '担当医未定'
          ? `${item.ourDoctor}先生`
          : '担当医未定';
      lines.push(
        `${item.badge} ${item.visitDateShort}受診(${item.elapsedDays}日経過) [${item.visitType || '外来'}] 担当:${ourDocLabel}`
      );
      lines.push(`ID:${item.patientId} ${item.patientName} 様`);
      lines.push(`紹介元: ${item.facilityName} ${item.facilityDoctor}先生`);
    });
  };

  appendSection('🚨【要優先】外来・検査の未返書', outpatientExamItems);
  appendSection('🏥【経過フォロー】入院の未返書', inpatientItems);

  lines.push('');
  lines.push('━━━━━━━━━━━━━━━━━━━━');
  if (unsentFaxCount > 0) {
    lines.push(
      `📠 第一報FAX未送信：${unsentFaxCount}件（台帳Q列／📋 未返書・FAX未送信一覧をご確認ください）`
    );
    lines.push('────────────────────');
  }
  lines.push('💡 作成済みの返書（経過・結果報告）または逆紹介状は、');
  lines.push('スキャンしてGemini JSONをC2セルへ貼り付けると');
  lines.push('5重ロック照合によりkintone・連携台帳から自動消込されます。');
  lines.push('━━━━━━━━━━━━━━━━━━━━');

  return lines.join('\n');
}

/**
 * LINE WORKS 向け未返書リマインドメッセージ構築関数のエイリアス
 * @param {ReturnType<typeof extractUnrepliedReferrals>} reportData
 * @param {Date=} baseDate
 * @return {string}
 */
function buildLineWorksReminderMessage(reportData, baseDate) {
  return buildUnrepliedReminderPlainText(reportData, baseDate);
}

/**
 * Base64URL エンコードヘルパー（LINE WORKS JWT署名用）
 * @param {string|Array<number>} input
 * @return {string}
 */
function base64UrlEncode(input) {
  const encoded =
    typeof input === 'string'
      ? Utilities.base64EncodeWebSafe(input, Utilities.Charset.UTF_8)
      : Utilities.base64EncodeWebSafe(input);
  return encoded.replace(/=+$/, '');
}

/**
 * LINE WORKS API 2.0 サービスアカウント認証（JWT RS256）でアクセストークンを取得する
 * @param {{
 *   lwClientId: string,
 *   lwClientSecret: string,
 *   lwServiceAccount: string,
 *   lwPrivateKey: string
 * }} secret
 * @return {string} accessToken
 */
function getLineWorksAccessToken(secret) {
  const nowSec = Math.floor(Date.now() / 1000);
  const header = { alg: 'RS256', typ: 'JWT' };
  const payload = {
    iss: secret.lwClientId,
    sub: secret.lwServiceAccount,
    iat: nowSec,
    exp: nowSec + 3600,
  };

  const signingInput = `${base64UrlEncode(JSON.stringify(header))}.${base64UrlEncode(
    JSON.stringify(payload)
  )}`;

  // PropertiesServiceに1行で保存された秘密鍵の `\n` エスケープを実際の改行コードへ復元
  const normalizedPrivateKey = secret.lwPrivateKey.replace(/\\n/g, '\n').trim();
  const signatureBytes = Utilities.computeRsaSha256Signature(signingInput, normalizedPrivateKey);
  const jwtAssertion = `${signingInput}.${base64UrlEncode(signatureBytes)}`;

  const tokenUrl = 'https://auth.worksmobile.com/oauth2/v2.0/token';
  const formPayload = {
    assertion: jwtAssertion,
    grant_type: 'urn:ietf:params:oauth:grant-type:jwt-bearer',
    client_id: secret.lwClientId,
    client_secret: secret.lwClientSecret,
    scope: 'bot',
  };

  const response = UrlFetchApp.fetch(tokenUrl, {
    method: 'post',
    contentType: 'application/x-www-form-urlencoded',
    payload: formPayload,
    muteHttpExceptions: true,
  });

  const code = response.getResponseCode();
  const text = response.getContentText();
  if (code < 200 || code >= 300) {
    throw new Error(`LINE WORKS OAuthトークン取得失敗 (HTTP ${code}): ${text}`);
  }

  const parsed = JSON.parse(text);
  if (!parsed.access_token) {
    throw new Error(`LINE WORKS OAuthレスポンスに access_token が含まれていません: ${text}`);
  }
  return parsed.access_token;
}

/**
 * LINE WORKS Bot 経由で指定のトークルーム（Channel ID）またはユーザーへプレーンテキストメッセージを送信する
 * @param {string} plainTextMessage
 * @return {{sent: boolean, reason?: string}}
 */
function sendLineWorksBotMessage(plainTextMessage) {
  const secret = getSecretConfig();
  const hasLwConfig =
    secret.lwClientId &&
    secret.lwClientSecret &&
    secret.lwServiceAccount &&
    secret.lwPrivateKey &&
    secret.lwBotId &&
    secret.lwReminderTargetId;

  if (!hasLwConfig) {
    Logger.log('[LINE WORKS通知スキップ] LW_* スクリプトプロパティが未設定です。');
    return { sent: false, reason: 'LW_PROPERTIES_NOT_CONFIGURED' };
  }

  const accessToken = getLineWorksAccessToken(secret);
  const botId = encodeURIComponent(secret.lwBotId);
  const targetId = encodeURIComponent(secret.lwReminderTargetId);

  const messagePayload = JSON.stringify({
    content: {
      type: 'text',
      text: plainTextMessage,
    },
  });

  const requestOptions = {
    method: 'post',
    contentType: 'application/json',
    headers: {
      Authorization: `Bearer ${accessToken}`,
    },
    payload: messagePayload,
    muteHttpExceptions: true,
  };

  // トークルーム（channels）宛てを優先試行し、404等の場合はユーザー個人（users）宛てにフォールバック
  const isLikelyUserAccount = secret.lwReminderTargetId.includes('@');
  const primaryUrl = isLikelyUserAccount
    ? `https://www.worksapis.com/v1.0/bots/${botId}/users/${targetId}/messages`
    : `https://www.worksapis.com/v1.0/bots/${botId}/channels/${targetId}/messages`;
  const fallbackUrl = isLikelyUserAccount
    ? `https://www.worksapis.com/v1.0/bots/${botId}/channels/${targetId}/messages`
    : `https://www.worksapis.com/v1.0/bots/${botId}/users/${targetId}/messages`;

  let res = UrlFetchApp.fetch(primaryUrl, requestOptions);
  let status = res.getResponseCode();

  if (status < 200 || status >= 300) {
    const fallbackRes = UrlFetchApp.fetch(fallbackUrl, requestOptions);
    if (fallbackRes.getResponseCode() >= 200 && fallbackRes.getResponseCode() < 300) {
      return { sent: true };
    }
    const errText = res.getContentText();
    let errorCode = 'UNKNOWN';
    try {
      const parsedErr = JSON.parse(errText);
      if (parsedErr && (parsedErr.code || parsedErr.error)) {
        errorCode = String(parsedErr.code || parsedErr.error);
      }
    } catch (_) {
      // 応答本文はSlackに送らない
    }
    notifySlackError(
      `LINE WORKS Bot送信エラー (HTTP ${status})`,
      `HTTP ${status} / code: ${errorCode}`,
      {
        httpStatus: String(status),
        errorCode: errorCode,
      },
      { includeStack: false }
    );
    throw new Error(`LINE WORKS Bot送信エラー (HTTP ${status}, code: ${errorCode})`);
  }

  return { sent: true };
}

/**
 * 未返書リストおよび第一報FAX未送信件数を抽出し、LINE WORKS Bot および Slack へリマインド通知を送信するメイン関数
 * @param {Date=} baseDate
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet=} ss
 * @return {{
 *   totalCount: number,
 *   outpatientExamCount: number,
 *   inpatientCount: number,
 *   over14DaysCount: number,
 *   over7DaysCount: number,
 *   unsentFaxCount: number,
 *   lineWorksSent: boolean,
 *   slackSent: boolean,
 *   messageText: string
 * }}
 */
function executeUnrepliedReminderNotification(baseDate, ss) {
  const spreadsheet = ss || SpreadsheetApp.getActiveSpreadsheet();
  const nowDate = baseDate || new Date();
  const reportData = extractUnrepliedReferrals(nowDate, spreadsheet);
  const messageText = buildUnrepliedReminderPlainText(reportData, nowDate);

  let lineWorksSent = false;
  try {
    const lwResult = sendLineWorksBotMessage(messageText);
    lineWorksSent = lwResult.sent;
  } catch (lwErr) {
    Logger.log(`LINE WORKS送信エラー: ${lwErr.message}`);
  }

  // Slack Webhook が設定されている場合は件数のみ通知（氏名・ID・施設名・医師名は一切送らない）
  const slackSummaryText =
    `返書未作成 ${reportData.totalCount}件（うち期限超過 ${reportData.over14DaysCount}件）。詳細はLINE WORKSを確認` +
    (reportData.unsentFaxCount > 0
      ? ` / 第一報FAX未送信 ${reportData.unsentFaxCount}件`
      : '');
  const slackSent = sendSlackNotification(
    '紹介患者 返書未作成リマインド',
    slackSummaryText,
    reportData.over14DaysCount > 0 || reportData.unsentFaxCount > 0 ? 'WARNING' : 'INFO',
    {
      未作成合計: `${reportData.totalCount}件`,
      '外来・検査（要優先）': `${reportData.outpatientExamCount}件`,
      '入院（経過フォロー）': `${reportData.inpatientCount}件`,
      '14日以上経過(🚨)': `${reportData.over14DaysCount}件`,
      '7〜13日経過(⚠️)': `${reportData.over7DaysCount}件`,
      '第一報FAX未送信(📠)': `${reportData.unsentFaxCount}件`,
    }
  );

  return {
    totalCount: reportData.totalCount,
    outpatientExamCount: reportData.outpatientExamCount,
    inpatientCount: reportData.inpatientCount,
    over14DaysCount: reportData.over14DaysCount,
    over7DaysCount: reportData.over7DaysCount,
    unsentFaxCount: reportData.unsentFaxCount,
    lineWorksSent: lineWorksSent,
    slackSent: slackSent,
    messageText: messageText,
  };
}

/**
 * 定期リマインド通知メイン関数のエイリアス
 * @param {Date=} baseDate
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet=} ss
 */
function sendUnrepliedReminders(baseDate, ss) {
  return executeUnrepliedReminderNotification(baseDate, ss);
}

/**
 * 定期実行トリガーから呼び出されるエントリポイント関数（毎週月・木 9:00）
 */
function runScheduledUnrepliedReminder() {
  try {
    if (typeof ensureDashboardMatchesCurrentFiscalYear === 'function') {
      ensureDashboardMatchesCurrentFiscalYear(SpreadsheetApp.getActiveSpreadsheet());
    }
    executeUnrepliedReminderNotification();
  } catch (err) {
    notifySlackError(
      '未返書定期リマインド実行エラー',
      err,
      { handler: REMINDER_TRIGGER_HANDLER },
      { includeStack: false }
    );
    throw err;
  }
}

/**
 * メニュー「📢 未返書リストを今すぐ通知（LINE WORKS / Slack）」から呼び出される手動実行関数
 */
function sendUnrepliedRemindersManual() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const result = executeUnrepliedReminderNotification();

  const channels = [];
  if (result.lineWorksSent) channels.push('LINE WORKS');
  if (result.slackSent) channels.push('Slack');

  const channelSummary =
    channels.length > 0
      ? `${channels.join(' / ')} へ通知しました`
      : '通知先プロパティ(LW_* / SLACK_WEBHOOK_URL)が未設定のためログ出力のみ完了しました';

  ss.toast(
    `未返書合計: ${result.totalCount}件（外来・検査: ${result.outpatientExamCount}件 / 入院: ${result.inpatientCount}件 / 14日以上: ${result.over14DaysCount}件 / FAX未送信: ${result.unsentFaxCount}件）を抽出し、${channelSummary}。`,
    '📢 未返書リマインド完了',
    8
  );
  Logger.log(
    `返書未作成 ${result.totalCount}件（外来・検査 ${result.outpatientExamCount}件 / 入院 ${result.inpatientCount}件 / 期限超過 ${result.over14DaysCount}件 / 7〜13日経過 ${result.over7DaysCount}件 / 第一報FAX未送信 ${result.unsentFaxCount}件）`
  );
}

/**
 * メニュー「⚙️ 初期設定・メンテナンス > ⏰ 未返書リマインド定期トリガー設定（毎週月・木 9:00）」用関数
 * 既存の同名トリガーを整理した上で、毎週月曜・木曜 午前9時台の定期実行トリガーを登録する
 */
function setupReminderScheduleTrigger() {
  const existingTriggers = ScriptApp.getProjectTriggers();
  existingTriggers.forEach((trigger) => {
    if (trigger.getHandlerFunction() === REMINDER_TRIGGER_HANDLER) {
      ScriptApp.deleteTrigger(trigger);
    }
  });

  // 毎週月曜日 9:00〜10:00
  ScriptApp.newTrigger(REMINDER_TRIGGER_HANDLER)
    .timeBased()
    .onWeekDay(ScriptApp.WeekDay.MONDAY)
    .atHour(9)
    .create();

  // 毎週木曜日 9:00〜10:00
  ScriptApp.newTrigger(REMINDER_TRIGGER_HANDLER)
    .timeBased()
    .onWeekDay(ScriptApp.WeekDay.THURSDAY)
    .atHour(9)
    .create();

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (ss) {
    ss.toast(
      '毎週月曜・木曜 9:00 に未返書リストを自動通知する定期トリガーを設定しました。',
      '⏰ 定期トリガー登録完了',
      6
    );
  }
}

// ============================================================================
// FILE: src/PastDataMigration.js
// ============================================================================
/**
 * @fileoverview 過去データ移行モジュール（全月タブ合体・返書ステータス4段階自動判定・BOM付UTF-8 CSV出力・kintone一括POST＆台帳反映）
 * サンテ溝上病院 地域連携・紹介返書管理＆第一報自動化システム (SANTE-BRIDGE)
 */

const PAST_MIGRATION_HEADERS = Object.freeze([
  '受診日',
  '患者ID',
  '患者氏名',
  '連携方向',
  '連携フェーズ',
  '受入・送出形態',
  '更新用キー',
  '連携先施設名_0',
  '連携先診療科',
  '紹介先診療科',
  '連携先医師名',
  '当院担当診療科',
  '担当医師',
  '返書日',
  '返書ステータス',
  '備考・連絡事項',
  '移行済レコードID',
]);

/**
 * 過去データ走査対象から除外すべきシート名かを判定する
 * @param {string} sheetName
 * @return {boolean}
 */
function isExcludedFromPastMigration(sheetName) {
  const name = String(sheetName || '').trim();
  if (!name) return true;

  const migrationSheetName =
    (SANTE_CONFIG.SHEETS && SANTE_CONFIG.SHEETS.PAST_MIGRATION) ||
    '【kintone一括登録用】紹介・逆紹介';

  if (
    name === migrationSheetName ||
    name === SANTE_CONFIG.SHEETS.INPUT ||
    name === SANTE_CONFIG.SHEETS.FACILITY_MASTER ||
    (SANTE_CONFIG.SHEETS.UNREPLIED_DASHBOARD && name === SANTE_CONFIG.SHEETS.UNREPLIED_DASHBOARD) ||
    name.endsWith(SANTE_CONFIG.SHEETS.LEDGER_SUFFIX)
  ) {
    return true;
  }

  if (/^(集計|設定|マスタ|テンプレート|readme|log)/i.test(name)) {
    return true;
  }

  return false;
}

/**
 * 過去データの1行から連携方向・連携フェーズおよび返書ステータス（4段階）を自動判定する純粋関数
 *
 * 優先順:
 * 1. row[12]（問い合わせ）に「逆紹介」または「送出」を含む → 後方（逆紹介・送出） / 対象外
 * 2. 上記以外で、返書日が非空 または row[10] === '済' → 前方（紹介・受入） / 作成・送付完了
 * 3. 上記以外で、row[12] または row[13] が /(書かない|返書なし|不要|記載不要|中止|キャンセル|死亡|終診|閉院)/ にマッチ → 前方（紹介・受入） / 返書不要（医師判断）
 * 4. 上記以外 → 前方（紹介・受入） / 未作成
 *
 * @param {string|Date} rawReplyDate row[9] 返書日
 * @param {string} rawDoneFlag row[10] 済/未
 * @param {string} rawInquiry row[12] 問い合わせ
 * @param {string} rawRemarks row[13] 備考
 * @return {{direction: string, phase: string, replyStatus: string, replyDate: string}}
 */
function classifyPastRecordReplyStatus(rawReplyDate, rawDoneFlag, rawInquiry, rawRemarks) {
  const replyDate = formatDateYMD(rawReplyDate);
  const doneFlag = String(rawDoneFlag || '').trim();
  const inquiry = String(rawInquiry || '').trim();
  const remarks = String(rawRemarks || '').trim();

  // 1. 逆紹介・送出 → 後方 / 対象外
  if (inquiry.includes('逆紹介') || inquiry.includes('送出')) {
    return {
      direction: SANTE_CONFIG.PHASES.BACKWARD,
      phase: SANTE_CONFIG.PHASES.BACKWARD,
      replyStatus: SANTE_CONFIG.REPLY_STATUS.NOT_APPLICABLE,
      replyDate: replyDate,
    };
  }

  const forward = SANTE_CONFIG.PHASES.FORWARD;

  // 2. 返書日が非空 または 済/未が「済」 → 作成・送付完了
  if (replyDate !== '' || doneFlag === '済') {
    return {
      direction: forward,
      phase: forward,
      replyStatus: SANTE_CONFIG.REPLY_STATUS.COMPLETED,
      replyDate: replyDate,
    };
  }

  // 3. 問い合わせ・備考が不要系キーワードにマッチ → 返書不要（医師判断）
  const combinedNotes = `${inquiry} ${remarks}`;
  if (/(書かない|返書なし|不要|記載不要|中止|キャンセル|死亡|終診|閉院)/.test(combinedNotes)) {
    return {
      direction: forward,
      phase: forward,
      replyStatus: SANTE_CONFIG.REPLY_STATUS.NOT_REQUIRED,
      replyDate: '',
    };
  }

  // 4. 上記以外 → 未作成
  return {
    direction: forward,
    phase: forward,
    replyStatus: SANTE_CONFIG.REPLY_STATUS.UNCREATED,
    replyDate: '',
  };
}

/**
 * 過去データのM列（row[12] 問い合わせ）に除外キーワード（報告 → 照会 → 教示）が含まれるか判定する
 * ※ 先に当たった1理由のみを返し、同じ行を二重カウントしない。「逆紹介」は「報告」を含まないため除外されない。
 *
 * @param {string} rawInquiry
 * @return {'報告'|'照会'|'教示'|''} スキップ理由（除外対象外の場合は ''）
 */
function detectPastRowSkipReason(rawInquiry) {
  const inquiry = String(rawInquiry || '').trim();
  if (!inquiry) return '';
  if (inquiry.includes('報告')) return '報告';
  if (inquiry.includes('照会')) return '照会';
  if (inquiry.includes('教示')) return '教示';
  return '';
}

/**
 * 移行シート（【kintone一括登録用】紹介・逆紹介）の17列目に「移行済レコードID」ヘッダが存在することを保証する
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @return {number} 移行済レコードID列の1-based列番号（17）
 */
function ensureMigratedRecordIdColumn(sheet) {
  const migratedIdColNum = PAST_MIGRATION_HEADERS.length; // 17
  if (!sheet) return migratedIdColNum;
  const migratedIdHeader = PAST_MIGRATION_HEADERS[migratedIdColNum - 1];
  const currentHeader = String(sheet.getRange(1, migratedIdColNum).getValue() || '').trim();
  if (currentHeader !== migratedIdHeader) {
    sheet
      .getRange(1, migratedIdColNum)
      .setValue(migratedIdHeader)
      .setBackground('#0F4C5C')
      .setFontColor('#FFFFFF')
      .setFontWeight('bold')
      .setHorizontalAlignment('center');
  }
  return migratedIdColNum;
}

/**
 * 過去月別タブの1行（0始まり row[0]〜row[13]）を移行シート用の17列データへ変換する純粋関数
 * @param {Array<*>} row
 * @param {Array<Object>} facilityMasterList
 * @return {{
 *   rowArray: Array<string>,
 *   replyStatus: string,
 *   phase: string
 * }|null}
 */
function transformPastSheetRow(row, facilityMasterList) {
  if (!row || !Array.isArray(row)) return null;

  const rawVisitDate = row[0];
  const visitDate = formatDateYMD(rawVisitDate);
  if (!visitDate || visitDate === '来院日' || !/^\d{4}-\d{2}-\d{2}$/.test(visitDate)) {
    return null;
  }

  const patientId = String(row[1] !== undefined && row[1] !== null ? row[1] : '').trim();
  const patientName = String(row[2] !== undefined && row[2] !== null ? row[2] : '').trim();
  if (!patientId && !patientName) {
    return null;
  }

  // row[12]: 問い合わせに「報告」「照会」「教示」が含まれる行は classifyPastRecordReplyStatus より前に除外
  const rawInquiry = String(row[12] || '').trim();
  if (detectPastRowSkipReason(rawInquiry)) {
    return null;
  }

  // row[3]: 紹介元病院名 → resolveFacility で名寄せ（完全一致／コア一致のみ更新用キーを採用）
  const rawFacilityName = String(row[3] || '').trim();
  const resolvedFacility = resolveFacility(rawFacilityName, facilityMasterList || []);
  const isConfirmedFacility =
    (resolvedFacility.matchType === 'exact' || resolvedFacility.matchType === 'core') &&
    Boolean(resolvedFacility.lookupKey);

  const lookupKey = isConfirmedFacility ? resolvedFacility.lookupKey : '';
  const facilityName0 = isConfirmedFacility
    ? resolvedFacility.officialName || rawFacilityName
    : rawFacilityName;

  // row[4]: 紹介元診療科 → 連携先診療科（自由記述）。過去Excelには独立した「紹介先診療科」列がないため空欄を維持
  const facilityDept = String(row[4] || '').trim();
  const referralDept = '';

  // row[5]: 紹介元医師名（空白除去）
  const facilityDoctor = String(row[5] || '')
    .replace(/[\s\u3000]+/g, '')
    .trim();

  // row[7], row[8]: 当院診療科・医師（現役13名〔常勤7名＋非常勤6名〕・5診療科正規化）
  const rawRemarks = String(row[13] || '').trim();
  const ourNormalized = normalizeOurDeptAndDoctor(row[7], row[8], rawInquiry, rawRemarks);

  // row[9]: 返書日, row[10]: 済/未, row[12]: 問い合わせ, row[13]: 備考 → 4段階自動判定
  const statusInfo = classifyPastRecordReplyStatus(row[9], row[10], rawInquiry, rawRemarks);

  // row[6]: 受入・送出形態（後方では「検査」を自動的に「外来」へ補正）
  const visitType = normalizeVisitTypeForPhase(row[6], statusInfo.phase);

  // 備考・連絡事項の組み立て（問い合わせ・備考・部分一致施設名退避・退職医/他科退避）
  const remarkParts = [];
  if (rawInquiry) remarkParts.push(rawInquiry);
  if (rawRemarks) remarkParts.push(rawRemarks);
  if (rawFacilityName && !isConfirmedFacility) {
    remarkParts.push(`施設名(マスタ未確定):${rawFacilityName}`);
  }
  if (ourNormalized.extraNote) {
    remarkParts.push(ourNormalized.extraNote);
  }
  const combinedRemarks = remarkParts.join(' / ');

  const rowArray = [
    visitDate,              // 0: 受診日
    patientId,              // 1: 患者ID
    patientName,            // 2: 患者氏名
    statusInfo.direction,   // 3: 連携方向
    statusInfo.phase,       // 4: 連携フェーズ
    visitType,              // 5: 受入・送出形態
    lookupKey,              // 6: 更新用キー
    facilityName0,          // 7: 連携先施設名_0
    facilityDept,           // 8: 連携先診療科
    referralDept,           // 9: 紹介先診療科
    facilityDoctor,         // 10: 連携先医師名
    ourNormalized.dept,     // 11: 当院担当診療科
    ourNormalized.doctor,   // 12: 担当医師
    statusInfo.replyDate,   // 13: 返書日
    statusInfo.replyStatus, // 14: 返書ステータス
    combinedRemarks,        // 15: 備考・連絡事項
    '',                     // 16: 移行済レコードID
  ];

  return {
    rowArray: rowArray,
    replyStatus: statusInfo.replyStatus,
    phase: statusInfo.phase,
  };
}

/**
 * 【タスク4-1】スプレッドシート内の過去月別タブ（「来院日」ヘッダーを持つシート）を走査・合体し、
 * 返書ステータス4段階自動判定と13名医師正規化を行った上で
 * 『【kintone一括登録用】紹介・逆紹介』シートを生成する
 *
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet=} ss
 * @return {{
 *   totalCount: number,
 *   countsByStatus: Object<string, number>,
 *   skippedByReason: Object<string, number>,
 *   skippedCount: number,
 *   processedSheets: Array<string>
 * }}
 */
function buildPastDataMigrationSheet(ss) {
  const spreadsheet = ss || SpreadsheetApp.getActiveSpreadsheet();
  const facilityMasterList = loadFacilityMasterList(spreadsheet);
  const allSheets = spreadsheet.getSheets ? spreadsheet.getSheets() : [];

  const outputRows = [];
  const processedSheets = [];
  const countsByStatus = {
    [SANTE_CONFIG.REPLY_STATUS.COMPLETED]: 0,
    [SANTE_CONFIG.REPLY_STATUS.NOT_REQUIRED]: 0,
    [SANTE_CONFIG.REPLY_STATUS.UNCREATED]: 0,
    [SANTE_CONFIG.REPLY_STATUS.NOT_APPLICABLE]: 0,
  };
  const skippedByReason = {
    報告: 0,
    照会: 0,
    教示: 0,
  };

  allSheets.forEach((sheet) => {
    const sheetName = sheet.getName();
    if (isExcludedFromPastMigration(sheetName)) {
      return;
    }

    const lastRow = sheet.getLastRow();
    const lastCol = sheet.getLastColumn();
    if (lastRow < 2 || lastCol < 4) {
      return;
    }

    const numCols = Math.max(lastCol, 14);
    const values = sheet.getRange(1, 1, lastRow, numCols).getValues();

    // 先頭5行以内に「来院日」ヘッダーがあるか探す
    let headerRowIdx = -1;
    const maxHeaderScan = Math.min(values.length, 5);
    for (let r = 0; r < maxHeaderScan; r++) {
      const firstCells = values[r].slice(0, 4).map((v) => String(v || '').trim());
      if (firstCells.includes('来院日')) {
        headerRowIdx = r;
        break;
      }
    }

    if (headerRowIdx === -1) {
      return;
    }

    processedSheets.push(sheetName);

    for (let r = headerRowIdx + 1; r < values.length; r++) {
      const row = values[r];
      if (!row || !Array.isArray(row)) continue;
      const visitDate = formatDateYMD(row[0]);
      if (!visitDate || visitDate === '来院日' || !/^\d{4}-\d{2}-\d{2}$/.test(visitDate)) {
        continue;
      }
      const patientId = String(row[1] !== undefined && row[1] !== null ? row[1] : '').trim();
      const patientName = String(row[2] !== undefined && row[2] !== null ? row[2] : '').trim();
      if (!patientId && !patientName) {
        continue;
      }

      // M列（row[12] 問い合わせ）の除外判定（報告 → 照会 → 教示 の順で先に当たった1理由のみカウント）
      const skipReason = detectPastRowSkipReason(row[12]);
      if (skipReason) {
        skippedByReason[skipReason]++;
        continue;
      }

      const transformed = transformPastSheetRow(row, facilityMasterList);
      if (!transformed) continue;

      outputRows.push(transformed.rowArray);
      if (countsByStatus[transformed.replyStatus] !== undefined) {
        countsByStatus[transformed.replyStatus]++;
      } else {
        countsByStatus[transformed.replyStatus] = 1;
      }
    }
  });

  const migrationSheetName =
    (SANTE_CONFIG.SHEETS && SANTE_CONFIG.SHEETS.PAST_MIGRATION) ||
    '【kintone一括登録用】紹介・逆紹介';

  let outSheet = spreadsheet.getSheetByName(migrationSheetName);
  if (!outSheet) {
    outSheet = spreadsheet.insertSheet(migrationSheetName);
  } else if (outSheet.clear) {
    outSheet.clear();
  }

  const headerRange = outSheet.getRange(1, 1, 1, PAST_MIGRATION_HEADERS.length);
  headerRange
    .setValues([Array.from(PAST_MIGRATION_HEADERS)])
    .setBackground('#0F4C5C')
    .setFontColor('#FFFFFF')
    .setFontWeight('bold')
    .setHorizontalAlignment('center');
  outSheet.setFrozenRows(1);

  if (outputRows.length > 0) {
    // 患者ID列（2列目）と受診日列（1列目）・返書日列（14列目）・移行済レコードID列（17列目）を文字列書式に維持
    outSheet.getRange(2, 1, outputRows.length, 2).setNumberFormat('@');
    outSheet.getRange(2, 14, outputRows.length, 1).setNumberFormat('@');
    outSheet.getRange(2, PAST_MIGRATION_HEADERS.length, outputRows.length, 1).setNumberFormat('@');
    outSheet
      .getRange(2, 1, outputRows.length, PAST_MIGRATION_HEADERS.length)
      .setValues(outputRows);
  }

  const summaryText = [
    `対象シート数: ${processedSheets.length}タブ`,
    `抽出合計: ${outputRows.length}件`,
    `・作成・送付完了: ${countsByStatus[SANTE_CONFIG.REPLY_STATUS.COMPLETED]}件`,
    `・返書不要（医師判断）: ${countsByStatus[SANTE_CONFIG.REPLY_STATUS.NOT_REQUIRED]}件`,
    `・未作成: ${countsByStatus[SANTE_CONFIG.REPLY_STATUS.UNCREATED]}件`,
    `・対象外（逆紹介等）: ${countsByStatus[SANTE_CONFIG.REPLY_STATUS.NOT_APPLICABLE]}件`,
    `・スキップ（報告）: ${skippedByReason['報告']}件`,
    `・スキップ（照会）: ${skippedByReason['照会']}件`,
    `・スキップ（教示）: ${skippedByReason['教示']}件`,
  ].join('\n');

  try {
    if (SpreadsheetApp.getUi) {
      SpreadsheetApp.getUi().alert(
        '✅ 過去データ移行シート作成完了',
        `シート「${migrationSheetName}」を作成しました。\n\n${summaryText}`,
        SpreadsheetApp.getUi().ButtonSet.OK
      );
    } else {
      spreadsheet.toast(summaryText.replace(/\n/g, ' / '), '✅ 過去データ整形完了', 8);
    }
  } catch (_) {
    spreadsheet.toast(summaryText.replace(/\n/g, ' / '), '✅ 過去データ整形完了', 8);
  }

  return {
    totalCount: outputRows.length,
    countsByStatus: countsByStatus,
    skippedByReason: skippedByReason,
    skippedCount:
      skippedByReason['報告'] + skippedByReason['照会'] + skippedByReason['教示'],
    processedSheets: processedSheets,
  };
}

/**
 * 2次元配列から BOM 付き UTF-8（先頭 \uFEFF）の CSV 文字列を生成する純粋関数
 * @param {Array<Array<*>>} matrix
 * @return {string}
 */
function buildMigrationCsvContent(matrix) {
  if (!matrix || matrix.length === 0) {
    return '\uFEFF';
  }

  const escapeCsvCell = (val) => {
    if (val === null || val === undefined) return '';
    const str = val instanceof Date ? formatDateYMD(val) : String(val);
    if (/[",\r\n]/.test(str)) {
      return `"${str.replace(/"/g, '""')}"`;
    }
    return str;
  };

  const lines = matrix.map((row) => row.map(escapeCsvCell).join(','));
  return '\uFEFF' + lines.join('\r\n');
}

/**
 * 【タスク4-2】『【kintone一括登録用】紹介・逆紹介』の内容を
 * BOM 付き UTF-8 の CSV として HtmlService モーダル経由でダウンロードする
 *
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet=} ss
 * @return {{csvContent: string, rowCount: number}}
 */
function downloadMigrationCsv(ss) {
  const spreadsheet = ss || SpreadsheetApp.getActiveSpreadsheet();
  const migrationSheetName =
    (SANTE_CONFIG.SHEETS && SANTE_CONFIG.SHEETS.PAST_MIGRATION) ||
    '【kintone一括登録用】紹介・逆紹介';
  const sheet = spreadsheet.getSheetByName(migrationSheetName);

  if (!sheet || sheet.getLastRow() < 2) {
    throw new Error(
      `シート「${migrationSheetName}」にデータがありません。先に「1️⃣ 全月タブ合体＆返書ステータス自動判定シート作成」を実行してください。`
    );
  }

  ensureMigratedRecordIdColumn(sheet);

  const lastRow = sheet.getLastRow();
  const matrix = sheet
    .getRange(1, 1, lastRow, PAST_MIGRATION_HEADERS.length)
    .getValues();
  const csvContent = buildMigrationCsvContent(matrix);
  const base64Csv = Utilities.base64Encode(csvContent, Utilities.Charset.UTF_8);
  const fileName = `sante_past_migration_${formatDateYMD(new Date())}.csv`;

  const htmlString = [
    '<!DOCTYPE html>',
    '<html><head><meta charset="utf-8"></head>',
    '<body style="font-family: sans-serif; padding: 16px; text-align: center;">',
    `<p>全 <b>${lastRow - 1}件</b> の移行用CSV（BOM付UTF-8）を準備しました。</p>`,
    `<a id="dlLink" href="data:text/csv;charset=utf-8;base64,${base64Csv}" download="${fileName}" `,
    'style="display:inline-block;padding:10px 20px;background:#0F4C5C;color:#fff;text-decoration:none;border-radius:4px;font-weight:bold;">',
    '📥 CSVファイルをダウンロード</a>',
    '<script>document.getElementById("dlLink").click();</script>',
    '</body></html>',
  ].join('');

  if (typeof HtmlService !== 'undefined' && SpreadsheetApp.getUi) {
    const htmlOutput = HtmlService.createHtmlOutput(htmlString)
      .setWidth(420)
      .setHeight(180);
    SpreadsheetApp.getUi().showModalDialog(htmlOutput, '📥 移行用CSVダウンロード（BOM付UTF-8）');
  }

  return {
    csvContent: csvContent,
    rowCount: lastRow - 1,
  };
}

/**
 * 移行シートの対象行（受診日・患者ID・患者氏名のいずれかがあるデータ行）の登録状況を検査する
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @return {{
 *   targetRowCount: number,
 *   migratedRowCount: number,
 *   unmigratedRowCount: number,
 *   lastRow: number
 * }}
 */
function inspectPastMigrationSheetRows(sheet) {
  if (!sheet || sheet.getLastRow() < 2) {
    return {
      targetRowCount: 0,
      migratedRowCount: 0,
      unmigratedRowCount: 0,
      lastRow: sheet ? sheet.getLastRow() : 0,
    };
  }

  const migratedIdColNum = ensureMigratedRecordIdColumn(sheet);
  const migratedIdColIdx = migratedIdColNum - 1; // 16
  const lastRow = sheet.getLastRow();
  const rows = sheet
    .getRange(2, 1, lastRow - 1, PAST_MIGRATION_HEADERS.length)
    .getValues();

  let targetRowCount = 0;
  let migratedRowCount = 0;
  let unmigratedRowCount = 0;

  rows.forEach((row) => {
    const rawVisitDate = String(row[0] !== undefined && row[0] !== null ? row[0] : '').trim();
    const visitDate = normalizeValidVisitDateYMD(row[0]) || rawVisitDate;
    const patientId = String(row[1] !== undefined && row[1] !== null ? row[1] : '').trim();
    const patientName = String(row[2] !== undefined && row[2] !== null ? row[2] : '').trim();
    if (!visitDate && !patientId && !patientName) return;

    targetRowCount++;
    const migratedId = String(row[migratedIdColIdx] || '').trim();
    if (migratedId !== '') {
      migratedRowCount++;
    } else {
      unmigratedRowCount++;
    }
  });

  return {
    targetRowCount: targetRowCount,
    migratedRowCount: migratedRowCount,
    unmigratedRowCount: unmigratedRowCount,
    lastRow: lastRow,
  };
}

/**
 * 移行シート（【kintone一括登録用】紹介・逆紹介）の1行目ヘッダと列の書式（文字列書式 @ 等）を残したまま、
 * 2行目以降のデータ行のみをクリアする共通関数（シート自体は削除しない）
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @return {number} クリアしたデータ行数
 */
function clearPastMigrationSheetDataRows(sheet) {
  if (!sheet) return 0;
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return 0;

  const numDataRows = lastRow - 1;
  const maxCols = Math.max(sheet.getLastColumn(), PAST_MIGRATION_HEADERS.length);
  const dataRange = sheet.getRange(2, 1, numDataRows, maxCols);
  dataRange.clearContent();
  dataRange.clearNote();

  // 受診日（1列目）・患者ID（2列目）・返書日（14列目）・移行済レコードID（17列目）の文字列書式 @ を維持
  sheet.getRange(2, 1, numDataRows, 2).setNumberFormat('@');
  sheet.getRange(2, 14, numDataRows, 1).setNumberFormat('@');
  sheet.getRange(2, PAST_MIGRATION_HEADERS.length, numDataRows, 1).setNumberFormat('@');

  return numDataRows;
}

/**
 * 【タスク4-3】『【kintone一括登録用】紹介・逆紹介』のデータを読み取り、
 * ルックアップ自動コピー先の「連携先施設名_0」や空の日付・空のドロップダウン項目を除外した上で、
 * 100件単位で kintone アプリBへ一括 POST し、発番された ids を「移行済レコードID」列へ記録するとともに年度別連携台帳へも同時反映する
 * （既に「移行済レコードID」列に値がある行はスキップし、二重登録を防止する。全対象行の登録完了時は確認のうえで展開データをクリアできる）
 *
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet=} ss
 * @return {{
 *   postedCount: number,
 *   ledgerAppendedCount: number,
 *   skippedCount: number,
 *   unmigratedCount: number,
 *   clearedAfterPost: boolean,
 *   ids: Array<string>
 * }}
 */
function sendPastDataToKintoneAppB(ss) {
  const spreadsheet = ss || SpreadsheetApp.getActiveSpreadsheet();
  const migrationSheetName =
    (SANTE_CONFIG.SHEETS && SANTE_CONFIG.SHEETS.PAST_MIGRATION) ||
    '【kintone一括登録用】紹介・逆紹介';
  const sheet = spreadsheet.getSheetByName(migrationSheetName);

  if (!sheet || sheet.getLastRow() < 2) {
    throw new Error(
      `シート「${migrationSheetName}」にデータがありません。先に「1️⃣ 全月タブ合体＆返書ステータス自動判定シート作成」を実行してください。`
    );
  }

  const migratedIdColNum = ensureMigratedRecordIdColumn(sheet);
  const migratedIdColIdx = migratedIdColNum - 1; // 16

  const lastRow = sheet.getLastRow();
  const rows = sheet
    .getRange(2, 1, lastRow - 1, PAST_MIGRATION_HEADERS.length)
    .getValues();

  const nowStr = formatDateTimeNow();
  const migrationRecords = [];
  let skippedCount = 0;

  rows.forEach((row, rowIdx) => {
    const sheetRowNumber = rowIdx + 2;
    const rawVisitDate = String(row[0] !== undefined && row[0] !== null ? row[0] : '').trim();
    const visitDate = normalizeValidVisitDateYMD(row[0]);
    const patientId = String(row[1] || '').trim();
    const patientName = String(row[2] || '').trim();
    if (!rawVisitDate && !visitDate && !patientId && !patientName) return;

    // 既に「移行済レコードID」が記録されている行は POST・台帳追記ともにスキップ
    const existingMigratedId = String(row[migratedIdColIdx] || '').trim();
    if (existingMigratedId !== '') {
      skippedCount++;
      return;
    }

    // 受診日が空または不正な対象行は送信せず未送信行として残す
    if (!visitDate) {
      return;
    }

    const phaseVal = String(row[4] || row[3] || SANTE_CONFIG.PHASES.FORWARD).trim();
    const rawVisitTypeVal = String(row[5] || '').trim();
    const visitTypeVal = rawVisitTypeVal
      ? normalizeVisitTypeForPhase(rawVisitTypeVal, phaseVal)
      : '';
    const lookupKeyVal = String(row[6] || '').trim();
    const displayFacilityName = String(row[7] || '').trim(); // 連携先施設名_0（台帳記録用）
    const facilityDeptVal = String(row[8] || '').trim();
    const referralDeptVal = normalizeReferralDeptOption(String(row[9] || '').trim(), phaseVal);
    const facilityDoctorVal = String(row[10] || '').trim();
    const ourDeptVal = String(row[11] || '').trim();
    const ourDoctorVal = String(row[12] || '').trim();
    const replyDateVal = normalizeValidVisitDateYMD(row[13]);
    const replyStatusVal = String(row[14] || '').trim();
    const remarksVal = String(row[15] || '').trim();

    migrationRecords.push({
      _sheetRowNumber: sheetRowNumber,
      registeredAt: nowStr,
      visitDate: visitDate,
      patientId: patientId,
      patientName: patientName,
      phase: phaseVal,
      visitType: visitTypeVal,
      lookupKey: lookupKeyVal,
      // 連携先施設名_0 はルックアップコピー先のため kintone POST ペイロードからは除外（空文字）
      facilityName: '',
      _ledgerFacilityName: displayFacilityName,
      facilityDept: facilityDeptVal,
      referralDept: referralDeptVal,
      facilityDoctor: facilityDoctorVal,
      ourDept: ourDeptVal,
      ourDoctor: ourDoctorVal,
      replyStatus: replyStatusVal,
      replyDate: replyDateVal,
      firstReportUrl: '',
      faxStatus: '', // 空のドロップダウン項目は送信しない
      remarks: remarksVal,
    });
  });

  if (migrationRecords.length === 0) {
    const currentStatus = inspectPastMigrationSheetRows(sheet);
    if (currentStatus.unmigratedRowCount > 0) {
      const unmigMsg = `未送信の行が ${currentStatus.unmigratedRowCount}件 残っているため、シートはクリアせず保持しました（受診日等を確認してください）。`;
      spreadsheet.toast(unmigMsg, '⚠️ 未送信データあり', 8);
      return {
        postedCount: 0,
        ledgerAppendedCount: 0,
        skippedCount: skippedCount,
        unmigratedCount: currentStatus.unmigratedRowCount,
        clearedAfterPost: false,
        ids: [],
      };
    }

    const skipMsg = `新規移行対象は 0件 です（移行済スキップ: ${skippedCount}件）。`;
    spreadsheet.toast(skipMsg, 'ℹ️ 過去データ一括移行', 8);
    return {
      postedCount: 0,
      ledgerAppendedCount: 0,
      skippedCount: skippedCount,
      unmigratedCount: 0,
      clearedAfterPost: false,
      ids: [],
    };
  }

  let postedCount = 0;
  let ledgerAppendedCount = 0;
  const allIssuedIds = [];

  try {
    // 100件チャンク成功ごとに移行シートの「移行済レコードID」列への書き込みと年度別台帳追記を確定する
    postRecordsToKintoneBatch(migrationRecords, {
      onChunkSuccess: (chunk, chunkIds) => {
        chunk.forEach((rec, idx) => {
          const recId = chunkIds[idx] || '';
          sheet.getRange(rec._sheetRowNumber, migratedIdColNum).setValue(recId);
        });

        const chunkLedgerRecords = chunk.map((rec, idx) => ({
          kintoneRecordId: chunkIds[idx] || '',
          registeredAt: rec.registeredAt,
          visitDate: rec.visitDate,
          patientId: rec.patientId,
          patientName: rec.patientName,
          phase: rec.phase,
          visitType: rec.visitType,
          lookupKey: rec.lookupKey,
          facilityName: rec._ledgerFacilityName,
          facilityDept: rec.facilityDept,
          referralDept: rec.referralDept,
          facilityDoctor: rec.facilityDoctor,
          ourDept: rec.ourDept,
          ourDoctor: rec.ourDoctor,
          replyStatus: rec.replyStatus,
          replyDate: rec.replyDate,
          firstReportUrl: '',
          faxStatus: SANTE_CONFIG.FAX_STATUS.NOT_REQUIRED,
          remarks: rec.remarks,
        }));

        const appendedMeta = appendRecordsToLedger(chunkLedgerRecords, spreadsheet);
        postedCount += chunk.length;
        ledgerAppendedCount += appendedMeta.length;
        chunkIds.forEach((id) => allIssuedIds.push(id));
      },
    });

    const postStatus = inspectPastMigrationSheetRows(sheet);
    let clearedAfterPost = false;

    if (
      postStatus.unmigratedRowCount > 0 ||
      ledgerAppendedCount < migrationRecords.length
    ) {
      const remainCount = Math.max(
        postStatus.unmigratedRowCount,
        migrationRecords.length - ledgerAppendedCount
      );
      const remainMsg = `過去データ ${postedCount}件 を登録しましたが、未送信・未完了の行が ${remainCount}件 残っているためシートのクリアは行いません。`;
      spreadsheet.toast(remainMsg, '⚠️ 未送信データあり', 8);
    } else if (postStatus.targetRowCount > 0 && postStatus.unmigratedRowCount === 0) {
      const doneMsg = `過去データ ${postedCount}件 を kintone アプリBへ一括登録し、年度別連携台帳へ ${ledgerAppendedCount}件 反映しました（移行済スキップ: ${skippedCount}件）。`;
      spreadsheet.toast(doneMsg, '🎉 過去データ一括移行完了', 8);

      if (typeof SpreadsheetApp !== 'undefined' && SpreadsheetApp.getUi) {
        const ui = SpreadsheetApp.getUi();
        const confirmPrompt =
          'kintone登録が完了しました。【kintone一括登録用】紹介・逆紹介 シートの展開データをクリアしますか？（CSVで控えを取っていない場合は先に②を実行してください）';
        const response = ui.alert(
          '🧹 移行用シートのクリア確認',
          confirmPrompt,
          ui.ButtonSet.YES_NO
        );
        if (response === ui.Button.YES) {
          clearPastMigrationSheetDataRows(sheet);
          clearedAfterPost = true;
          spreadsheet.toast(
            `【kintone一括登録用】紹介・逆紹介 シートの展開データ（${postStatus.targetRowCount}件）をクリアしました。`,
            '🧹 シートクリア完了',
            6
          );
        }
      }
    }

    return {
      postedCount: postedCount,
      ledgerAppendedCount: ledgerAppendedCount,
      skippedCount: skippedCount,
      unmigratedCount: postStatus.unmigratedRowCount,
      clearedAfterPost: clearedAfterPost,
      ids: allIssuedIds,
    };
  } catch (err) {
    notifySlackError(
      '過去データkintone一括移行 (sendPastDataToKintoneAppB) 異常終了',
      err,
      {
        targetRecordCount: String(migrationRecords.length),
        completedBeforeErrorCount: String(postedCount),
        skippedCount: String(skippedCount),
      },
      { includeStack: false }
    );
    spreadsheet.toast(`過去データ移行エラー: ${err.message}`, '🚨 移行中断', 10);
    throw err;
  }
}

/**
 * 【タスク1: メニュー④】『4️⃣ 移行用シートのリセット（登録済み確認後）』
 * すべての対象行に「移行済レコードID」が入っているときだけ、1行目ヘッダと書式を残してデータ行をクリアする。
 * 未送信行が1行でもある場合は拒否し、未送信件数を通知する（強制クリアは行わない）。
 *
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet=} ss
 * @return {{
 *   cleared: boolean,
 *   clearedRowCount: number,
 *   targetRowCount: number,
 *   unmigratedCount: number
 * }}
 */
function resetPastDataMigrationSheet(ss) {
  const spreadsheet = ss || SpreadsheetApp.getActiveSpreadsheet();
  const migrationSheetName =
    (SANTE_CONFIG.SHEETS && SANTE_CONFIG.SHEETS.PAST_MIGRATION) ||
    '【kintone一括登録用】紹介・逆紹介';
  const sheet = spreadsheet.getSheetByName(migrationSheetName);

  if (!sheet || sheet.getLastRow() < 2) {
    spreadsheet.toast(
      `シート「${migrationSheetName}」にクリア対象のデータ行がありません。`,
      'ℹ️ 移行用シートのリセット',
      6
    );
    return {
      cleared: false,
      clearedRowCount: 0,
      targetRowCount: 0,
      unmigratedCount: 0,
    };
  }

  const status = inspectPastMigrationSheetRows(sheet);
  if (status.targetRowCount === 0) {
    spreadsheet.toast(
      `シート「${migrationSheetName}」にクリア対象のデータ行がありません。`,
      'ℹ️ 移行用シートのリセット',
      6
    );
    return {
      cleared: false,
      clearedRowCount: 0,
      targetRowCount: 0,
      unmigratedCount: 0,
    };
  }

  // 未送信行が1行でも残っている場合は強制クリアせず拒否する
  if (status.unmigratedRowCount > 0) {
    const refuseMsg = `未送信の行が ${status.unmigratedRowCount}件 残っているため、移行用シートをリセットできません（対象全 ${status.targetRowCount}件）。先に「3️⃣ kintoneアプリBへ一括POST＋年度別台帳反映」を実行してください。`;
    if (typeof SpreadsheetApp !== 'undefined' && SpreadsheetApp.getUi) {
      const ui = SpreadsheetApp.getUi();
      ui.alert('⚠️ リセット不可（未送信データあり）', refuseMsg, ui.ButtonSet.OK);
    }
    spreadsheet.toast(refuseMsg, '⚠️ リセット不可', 8);
    return {
      cleared: false,
      clearedRowCount: 0,
      targetRowCount: status.targetRowCount,
      unmigratedCount: status.unmigratedRowCount,
    };
  }

  if (typeof SpreadsheetApp !== 'undefined' && SpreadsheetApp.getUi) {
    const ui = SpreadsheetApp.getUi();
    const confirmMsg = `全 ${status.targetRowCount}件 のkintone登録（移行済レコードID）が確認できました。\n「${migrationSheetName}」シートの展開データをクリアしますか？\n（※リセットは取り消せません。CSVで控えを取っていない場合は先に②を実行してください）`;
    const response = ui.alert(
      '🧹 移行用シートのリセット確認',
      confirmMsg,
      ui.ButtonSet.YES_NO
    );
    if (response !== ui.Button.YES) {
      spreadsheet.toast('移行用シートのリセットをキャンセルしました。', 'ℹ️ キャンセル', 5);
      return {
        cleared: false,
        clearedRowCount: 0,
        targetRowCount: status.targetRowCount,
        unmigratedCount: 0,
      };
    }
  }

  clearPastMigrationSheetDataRows(sheet);
  spreadsheet.toast(
    `「${migrationSheetName}」シートのデータ行（${status.targetRowCount}件）をリセットしました（ヘッダーと書式は保持されています）。`,
    '🧹 移行用シートのリセット完了',
    6
  );

  return {
    cleared: true,
    clearedRowCount: status.targetRowCount,
    targetRowCount: status.targetRowCount,
    unmigratedCount: 0,
  };
}

// ============================================================================
// FILE: src/Code.js
// ============================================================================
/**
 * @fileoverview SANTE-BRIDGE メインコントローラー・UIトリガー・一括処理オーケストレーター
 * サンテ溝上病院 地域連携・紹介返書管理＆第一報自動化システム
 */

/**
 * スプレッドシート起動時トリガー: カスタムメニューを構築する
 */
function onOpen() {
  const ui = SpreadsheetApp.getUi();
  const migrationSubMenu = ui
    .createMenu('🛠️ 返書管理・過去データ移行')
    .addItem('1️⃣ 全月タブ合体＆返書ステータス自動判定シート作成', 'buildPastDataMigrationSheet')
    .addItem('2️⃣ 移行用CSVダウンロード（BOM付UTF-8）', 'downloadMigrationCsv')
    .addItem('3️⃣ kintoneアプリBへ一括POST＋年度別台帳反映', 'sendPastDataToKintoneAppB')
    .addItem('4️⃣ 移行用シートのリセット（登録済み確認後）', 'resetPastDataMigrationSheet');

  const maintenanceSubMenu = ui
    .createMenu('⚙️ 初期設定・メンテナンス')
    .addItem('📝 第一報ドキュメントのみ先行生成', 'executeFirstReportGenerationOnly')
    .addItem('📌 消込先なしの返書列を処理済クリア', 'clearUnmatchedNoForwardReplyColumns')
    .addItem('🩺 システム稼働ヘルスチェック', 'runSystemHealthCheck')
    .addSeparator()
    .addItem('📋 3タブ初期構築・フォーマット整備', 'setupAllSheets')
    .addItem('📋 未返書・FAX未送信一覧シートを作成・更新', 'setupUnrepliedDashboardSheet')
    .addItem('↕️ 連携台帳を受診日昇順に並び替え', 'sortCurrentLedgerSheetManual')
    .addItem('🔄 施設マスターをkintoneから今すぐ同期', 'syncFacilityMasterFromKintoneManual')
    .addItem('⏰ 施設マスター自動同期トリガー設定（毎週月曜 3:00）', 'setupFacilityMasterSyncTrigger')
    .addItem('⏰ 未返書リマインド定期トリガー設定（毎週月・木 9:00）', 'setupReminderScheduleTrigger')
    .addItem('📢 未返書リストを今すぐ通知（LINE WORKS / Slack）', 'sendUnrepliedRemindersManual')
    .addSeparator()
    .addItem('🔄 入力シートの全リセット（未処理列も消去）', 'resetInputSheetAllColumns')
    .addItem('📄 第一報Googleドキュメント標準テンプレート生成', 'handleCreateDefaultTemplateMenu')
    .addItem('🔑 スクリプトプロパティ初期化', 'initScriptPropertiesTemplate')
    .addItem('🔔 Slack疎通テスト通知', 'testSlackWebhookConnection')
    .addSeparator()
    .addSubMenu(migrationSubMenu);

  ui.createMenu('🏥 SANTE-BRIDGE 連携メニュー')
    .addItem('🚀 一括実行（第一報生成・kintone連携・台帳反映）', 'executeBatchProcess')
    .addItem('🔍 全列の5重ロック再照合', 'reRunFiveLockMatchingForAllColumns')
    .addItem('🧹 送信完了・処理済列のクリア整理', 'clearCompletedColumns')
    .addSeparator()
    .addSubMenu(maintenanceSubMenu)
    .addToUi();
}

/**
 * セル編集時トリガー:
 * `紹介・逆紹介入力` シートの `C2:C3` にGemini抽出JSONがペーストされた際、
 * C列以降へ横展開し、施設マスター名寄せ＆年度別台帳との5重ロック自動照合を実行する
 *
 * @param {GoogleAppsScript.Events.SheetsOnEdit} e
 */
function onEdit(e) {
  if (!e || !e.range) return;

  const sheet = e.range.getSheet();
  if (sheet.getName() !== SANTE_CONFIG.SHEETS.INPUT) return;

  const row = e.range.getRow();
  const col = e.range.getColumn();
  const numRows = e.range.getNumRows();
  const numCols = e.range.getNumColumns();

  // C2:C3 (row 2〜3, col 3) との交差判定
  const intersectsPasteRow = row <= 3 && row + numRows - 1 >= 2;
  const intersectsPasteCol = col <= 3 && col + numCols - 1 >= 3;
  if (!intersectsPasteRow || !intersectsPasteCol) return;

  const pasteRange = sheet.getRange(SANTE_CONFIG.INPUT_LAYOUT.PASTE_RANGE);
  const pasteValues = pasteRange.getValues();
  const rawInput = String(pasteValues[0][0] || pasteValues[1][0] || '').trim();

  if (!rawInput) return;
  if (!rawInput.includes('{') && !rawInput.includes('[')) return;

  try {
    expandJsonAndMatchLedger(rawInput, sheet.getParent());
    pasteRange.clearContent();
  } catch (err) {
    Logger.log(`JSON展開エラー: ${err.message}`);
    notifySlackError(
      'C2セル JSON貼付・横展開エラー',
      err,
      {
        sheetName: SANTE_CONFIG.SHEETS.INPUT,
        pasteRange: SANTE_CONFIG.INPUT_LAYOUT.PASTE_RANGE,
      },
      { includeStack: false }
    );
    SpreadsheetApp.getActiveSpreadsheet().toast(
      `JSON解析エラー: ${err.message}`,
      '🚨 SANTE-BRIDGE エラー',
      10
    );
  }
}

/**
 * Gemini (Gem) が出力したJSON文字列を安全にパースし、患者データ配列として返す
 * Markdownのコードブロック (```json ... ```) や単一オブジェクト・ラッパーオブジェクトにも対応
 *
 * @param {string} rawText
 * @return {Array<Object>}
 */
function parseGeminiJsonInput(rawText) {
  let cleaned = String(rawText || '').trim();

  // ```json ... ``` のコードフェンスを除去
  cleaned = cleaned
    .replace(/^```(?:json)?\s*/i, '')
    .replace(/\s*```$/i, '')
    .trim();

  let parsed;
  try {
    parsed = JSON.parse(cleaned);
  } catch (parseErr) {
    throw new Error(`有効なJSON形式ではありません (${parseErr.message})`);
  }

  if (Array.isArray(parsed)) {
    return parsed;
  }

  if (parsed && typeof parsed === 'object') {
    const candidateKeys = ['records', 'patients', 'data', 'items', 'referrals'];
    for (let i = 0; i < candidateKeys.length; i++) {
      const k = candidateKeys[i];
      if (Array.isArray(parsed[k])) {
        return parsed[k];
      }
    }
    return [parsed];
  }

  throw new Error('JSONデータから患者レコードを抽出できませんでした。');
}

/**
 * 連携フェーズ文字列を6つの正規選択肢のいずれかに正規化する（未知値・空文字は '' を返す）
 * @param {string} rawPhase
 * @return {string}
 */
function normalizePhaseValue(rawPhase) {
  const s = String(rawPhase || '').trim();
  if (!s) return '';
  const phases = SANTE_CONFIG.PHASES;

  if (
    s === phases.FORWARD ||
    s === phases.BACKWARD ||
    s === phases.REPLY ||
    s === phases.REPORT_LETTER ||
    s === phases.INQUIRY ||
    s === phases.OTHER
  ) {
    return s;
  }
  if (s.includes('逆紹介') || s.includes('後方') || s.includes('送出')) {
    return phases.BACKWARD;
  }
  if (
    s.includes('報告書') ||
    s.includes('お手紙') ||
    s.includes('受診報告') ||
    s.includes('退院報告') ||
    s.includes('死亡報告')
  ) {
    return phases.REPORT_LETTER;
  }
  if (s.includes('返書') || s.includes('経過') || s.includes('結果報告')) {
    return phases.REPLY;
  }
  if (s.includes('教示') || s.includes('照会')) {
    return phases.INQUIRY;
  }
  if (s.includes('その他') || s.includes('介護') || s.includes('対診')) {
    return phases.OTHER;
  }
  if (s.includes('前方') || s.includes('紹介') || s.includes('受入')) {
    return phases.FORWARD;
  }
  return '';
}

/**
 * kintone新規登録・台帳追記・返書消込を行わず完了扱いとする連携フェーズかを判定する
 * （報告書・お手紙 / 教示依頼（照会） / その他（介護連携・対診））
 * @param {string} phase
 * @return {boolean}
 */
function isExcludedNoRegisterPhase(phase) {
  const p = String(phase || '').trim();
  return (
    p === SANTE_CONFIG.PHASES.REPORT_LETTER ||
    p === SANTE_CONFIG.PHASES.INQUIRY ||
    p === SANTE_CONFIG.PHASES.OTHER
  );
}

/**
 * 受入・送出形態を「外来」「入院」「検査」に正規化する
 * @param {string} rawType
 * @return {string}
 */
function normalizeVisitTypeValue(rawType) {
  const s = String(rawType || '').trim();
  if (s.includes('入院')) {
    return SANTE_CONFIG.VISIT_TYPES.INPATIENT;
  }
  if (s.includes('検査') && SANTE_CONFIG.VISIT_TYPES.EXAM) {
    return SANTE_CONFIG.VISIT_TYPES.EXAM;
  }
  return SANTE_CONFIG.VISIT_TYPES.OUTPATIENT;
}

/**
 * 連携フェーズに応じて受入・送出形態を正規化する
 * - 後方（逆紹介・送出）では「検査」を自動的に「外来」へ補正する（「入院」は維持）
 * - 前方等（後方以外）では「外来」「入院」「検査」を許可する
 *
 * @param {string} rawVisitType
 * @param {string} phase
 * @return {string}
 */
function normalizeVisitTypeForPhase(rawVisitType, phase) {
  const normalizedType = normalizeVisitTypeValue(rawVisitType);
  const phaseStr = String(phase || '').trim();
  const isBackward =
    phaseStr === SANTE_CONFIG.PHASES.BACKWARD || phaseStr.startsWith('後方');
  if (isBackward && normalizedType === SANTE_CONFIG.VISIT_TYPES.EXAM) {
    return SANTE_CONFIG.VISIT_TYPES.OUTPATIENT;
  }
  return normalizedType;
}

/**
 * 連携フェーズと備考・連絡事項から、新規登録時の初期「返書ステータス」を決定する
 * - 前方（紹介・受入）かつ備考が /(返書不要|書かない|返書なし|記載不要)/ にマッチ: 返書不要（医師判断）
 * - 前方（紹介・受入）で上記以外: 未作成
 * - それ以外（後方など）: 対象外
 *
 * @param {string} phase
 * @param {string=} remarks
 * @return {string}
 */
function decideInitialReplyStatus(phase, remarks) {
  const phaseStr = String(phase || '').trim();
  const isForward =
    phaseStr === SANTE_CONFIG.PHASES.FORWARD || phaseStr.startsWith('前方');
  if (!isForward) {
    return SANTE_CONFIG.REPLY_STATUS.NOT_APPLICABLE;
  }

  const remarksStr = String(remarks || '').trim();
  if (/(返書不要|書かない|返書なし|記載不要)/.test(remarksStr)) {
    return SANTE_CONFIG.REPLY_STATUS.NOT_REQUIRED;
  }

  return SANTE_CONFIG.REPLY_STATUS.UNCREATED;
}

/**
 * JSONオブジェクトの1要素から、キー揺れを吸収して正規化済みの患者オブジェクトを構築する
 * @param {Object} rawItem
 * @return {{
 *   visitDate: string,
 *   patientId: string,
 *   patientName: string,
 *   phase: string,
 *   visitType: string,
 *   facilityName: string,
 *   facilityDept: string,
 *   facilityDoctor: string,
 *   ourDept: string,
 *   ourDoctor: string,
 *   needFirstReport: boolean|null,
 *   remarks: string
 * }}
 */
function normalizeRawJsonRecord(rawItem) {
  const pick = (keys) => {
    for (let i = 0; i < keys.length; i++) {
      const val = rawItem[keys[i]];
      if (val !== undefined && val !== null && String(val).trim() !== '') {
        return String(val).trim();
      }
    }
    return '';
  };

  const visitDateRaw = pick(['受診日', 'visitDate', 'visit_date', 'date', '紹介日', '記入日', '日付']);
  const visitDate = normalizeValidVisitDateYMD(visitDateRaw);
  const patientId = pick(['患者ID', 'patientId', 'patient_id', 'id', '患者番号', 'カルテ番号']);
  const patientName = pick(['患者氏名', 'patientName', 'patient_name', 'name', '氏名']);
  const phase = normalizePhaseValue(
    pick(['連携フェーズ', 'phase', '区分', '種別', '紹介区分', 'フェーズ'])
  );
  const visitType = normalizeVisitTypeForPhase(
    pick(['受入・送出形態', '受入形態', '送出形態', '形態', 'visitType', 'visit_type', '入院外来区分']),
    phase
  );
  const facilityName = pick([
    '連携先施設名',
    '施設名',
    '医療機関名',
    '紹介元医療機関',
    '紹介先医療機関',
    'facilityName',
    'facility_name',
  ]);
  const facilityDept = pick([
    '連携先診療科',
    '相手先診療科',
    '紹介元診療科',
    '診療科',
    'facilityDepartment',
    'facility_dept',
  ]);
  const rawReferralDept = pick([
    '紹介先診療科',
    '紹介先診療科（宛先科）',
    '宛先診療科',
    '宛先科',
    'referralDept',
    'referral_dept',
  ]);
  const referralDept = normalizeReferralDeptOption(rawReferralDept, phase);
  const facilityDoctor = pick([
    '連携先医師名',
    '相手先医師名',
    '紹介元医師名',
    '紹介元医師',
    '紹介先医師名',
    '紹介先医師',
    '医師名',
    'facilityDoctor',
    'facility_doctor',
  ]);
  const ourDept = pick([
    '当院担当診療科',
    '当院診療科',
    '担当診療科',
    'ourDepartment',
    'our_dept',
  ]);
  const ourDoctor = pick([
    '担当医師',
    '当院担当医師',
    '当院担当医',
    '当院医師名',
    'ourDoctor',
    'our_doctor',
  ]);
  const remarks = pick(['備考・連絡事項', '備考', '連絡事項', 'remarks', 'notes', 'memo']);

  let needFirstReport = null;
  if (typeof rawItem['📝 第一報作成'] === 'boolean') {
    needFirstReport = rawItem['📝 第一報作成'];
  } else if (typeof rawItem.needFirstReport === 'boolean') {
    needFirstReport = rawItem.needFirstReport;
  }

  return {
    visitDate,
    patientId,
    patientName,
    phase,
    visitType,
    facilityName,
    facilityDept,
    referralDept,
    facilityDoctor,
    ourDept,
    ourDoctor,
    needFirstReport,
    remarks,
  };
}

/**
 * 紹介・逆紹介入力シート上で次に書き込み可能な空き開始列番号（C列=3以降）を取得する
 * @param {GoogleAppsScript.Spreadsheet.Sheet} inputSheet
 * @return {number} 1-based 列番号（3以上）
 */
function findNextAvailableColumn(inputSheet) {
  const startCol = SANTE_CONFIG.INPUT_LAYOUT.DATA_START_COL; // 3 (C列)
  const lastCol = inputSheet.getLastColumn();
  if (lastCol < startCol) {
    return startCol;
  }

  const rowStart = SANTE_CONFIG.INPUT_LAYOUT.ROW_START; // 5
  const rowCount = 10; // 5行目〜14行目（基本患者情報領域）で空き列を判定
  const matrix = inputSheet
    .getRange(rowStart, startCol, rowCount, lastCol - startCol + 1)
    .getValues();

  let rightmostUsedOffset = -1;
  for (let colOffset = 0; colOffset <= lastCol - startCol; colOffset++) {
    const hasData = matrix.some((row) => String(row[colOffset] || '').trim() !== '');
    if (hasData) {
      rightmostUsedOffset = colOffset;
    }
  }

  return startCol + rightmostUsedOffset + 1;
}

/**
 * 指定された列範囲（C列以降）に入力規則（プルダウン・チェックボックス）と書式を適用する
 * @param {GoogleAppsScript.Spreadsheet.Sheet} inputSheet
 * @param {number} startCol
 * @param {number} numCols
 */
function applyInputColumnValidations(inputSheet, startCol, numCols) {
  if (numCols <= 0) return;
  if (typeof ensureSheetMinColumns === 'function') {
    ensureSheetMinColumns(inputSheet, startCol + numCols - 1);
  }
  const rows = SANTE_CONFIG.INPUT_LAYOUT.ROWS;

  // 5行目（受診日）をテキスト書式（YYYY-MM-DD維持）に設定
  inputSheet.getRange(rows.VISIT_DATE, startCol, 1, numCols).setNumberFormat('@');
  // 6行目（患者ID）をテキスト書式（先頭ゼロ維持）に設定
  inputSheet.getRange(rows.PATIENT_ID, startCol, 1, numCols).setNumberFormat('@');

  // 8行目: 連携フェーズ プルダウン（入力シート上は6分類）
  const phaseRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(
      [
        SANTE_CONFIG.PHASES.FORWARD,
        SANTE_CONFIG.PHASES.BACKWARD,
        SANTE_CONFIG.PHASES.REPLY,
        SANTE_CONFIG.PHASES.REPORT_LETTER,
        SANTE_CONFIG.PHASES.INQUIRY,
        SANTE_CONFIG.PHASES.OTHER,
      ],
      true
    )
    .setAllowInvalid(true)
    .build();
  inputSheet.getRange(rows.PHASE, startCol, 1, numCols).setDataValidation(phaseRule);

  // 9行目: 受入・送出形態 プルダウン（3択）
  const visitTypeOptions = [
    SANTE_CONFIG.VISIT_TYPES.OUTPATIENT,
    SANTE_CONFIG.VISIT_TYPES.INPATIENT,
  ];
  if (SANTE_CONFIG.VISIT_TYPES.EXAM) {
    visitTypeOptions.push(SANTE_CONFIG.VISIT_TYPES.EXAM);
  }
  const visitTypeRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(visitTypeOptions, true)
    .setAllowInvalid(true)
    .build();
  inputSheet.getRange(rows.VISIT_TYPE, startCol, 1, numCols).setDataValidation(visitTypeRule);

  // 13行目: 当院担当診療科 プルダウン（5択）
  const ourDeptRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(SANTE_CONFIG.KINTONE.OUR_DEPT_OPTIONS, true)
    .setAllowInvalid(true)
    .build();
  inputSheet.getRange(rows.OUR_DEPT, startCol, 1, numCols).setDataValidation(ourDeptRule);

  // 14行目: 担当医師 プルダウン（13名、未登録医師の警告フローを妨げないよう setAllowInvalid(true)）
  const ourDoctorRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(SANTE_CONFIG.KINTONE.OUR_DOCTOR_OPTIONS, true)
    .setAllowInvalid(true)
    .build();
  inputSheet.getRange(rows.OUR_DOCTOR, startCol, 1, numCols).setDataValidation(ourDoctorRule);

  // 15行目: 📝 第一報作成 チェックボックス
  inputSheet.getRange(rows.NEED_FIRST_REPORT, startCol, 1, numCols).insertCheckboxes();

  // 17行目: ✅ FAX送信完了 チェックボックス
  inputSheet.getRange(rows.FAX_SENT, startCol, 1, numCols).insertCheckboxes();

  // 20行目: 紹介先診療科（宛先科）プルダウン（7択）
  const referralDeptRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(
      SANTE_CONFIG.KINTONE.REFERRAL_DEPT_OPTIONS || [
        '脳神経内科外科',
        '整形外科',
        '内科',
        '血管外科',
        'リハビリテーション科',
        '放射線科・検査',
        '指定なし（担当医・救急等）',
      ],
      true
    )
    .setAllowInvalid(true)
    .build();
  inputSheet.getRange(rows.REFERRAL_DEPT, startCol, 1, numCols).setDataValidation(referralDeptRule);

  // 罫線・列幅の整備
  const dataBlock = inputSheet.getRange(
    SANTE_CONFIG.INPUT_LAYOUT.STATUS_ROW,
    startCol,
    SANTE_CONFIG.INPUT_LAYOUT.ROW_END - SANTE_CONFIG.INPUT_LAYOUT.STATUS_ROW + 1,
    numCols
  );
  dataBlock.setBorder(true, true, true, true, true, true, '#d9d9d9', SpreadsheetApp.BorderStyle.SOLID);
}

const FACILITY_UNMATCHED_NOTE =
  '⚠ 施設マスター未一致（手動確認要）。正式名称を入力するかマスター別名へ登録してください';

const REPLY_NO_FORWARD_NOTE =
  '該当患者の未返書前方レコードが台帳（当年度・前年度）に見つかりませんでした（単独報告／過去分）。';

/**
 * 返書照合でロック1・4のみ一致した部分候補（施設名または医師名不一致）の18行目案内メモを生成する
 * @param {Array<{
 *   kintoneRecordId: string,
 *   ledgerRowNumber: number,
 *   visitDate: string,
 *   facilityName: string,
 *   facilityDoctor: string,
 *   lock2Matched: boolean,
 *   lock3Matched: boolean
 * }>} partialCandidates
 * @return {string}
 */
function formatPartialReplyCandidateNote(partialCandidates) {
  if (!partialCandidates || partialCandidates.length === 0) {
    return '5重ロック照合: 該当する未返書の前方紹介レコードが見つかりませんでした。';
  }
  const lines = ['⚠ 自動消込不可（施設/医師名要確認）: 以下の未返書前方候補を確認してください'];
  partialCandidates.slice(0, 5).forEach((cand) => {
    const reasons = [];
    if (!cand.lock2Matched) reasons.push('施設名不一致');
    if (!cand.lock3Matched) reasons.push('医師名不一致/空欄');
    const reasonText = reasons.length > 0 ? ` [${reasons.join('・')}]` : '';
    lines.push(
      `・受診日:${cand.visitDate || '日付不明'} / 施設名:${cand.facilityName || '未設定'} / 医師名:${cand.facilityDoctor || '未設定'} (kintone#${cand.kintoneRecordId || '未発番'} / 台帳#${cand.ledgerRowNumber})${reasonText}`
    );
  });
  if (partialCandidates.length > 5) {
    lines.push(`…ほか ${partialCandidates.length - 5}件`);
  }
  return lines.join('\n');
}

/**
 * 入力シート4行目ステータス文言に応じた背景色を返す
 * @param {string} syncStatus
 * @return {string}
 */
function getInputStatusCellBackground(syncStatus) {
  const st = String(syncStatus || '').trim();
  const S = SANTE_CONFIG.COLUMN_SYNC_STATUS;
  if (st === S.SYNCED || st === S.EXCLUDED_DONE) {
    return '#d9ead3';
  }
  if (st.startsWith(S.DUPLICATE_PREFIX)) {
    return '#f4cccc';
  }
  if (st === S.EXCLUDED_PENDING || st.startsWith('📌 消込先なし')) {
    return '#e8eaed';
  }
  return '#fff2cc';
}

/**
 * 施設マスター照合結果を入力シート10行目セルへ反映する（部分一致・未一致の警告付与、一致時のクリア・正式名称反映）
 * @param {GoogleAppsScript.Spreadsheet.Range} facilityCell
 * @param {{facilityName: string}} colData
 * @param {{matchType: string, officialName: string, candidates: Array<{officialName: string}>}} resolved
 * @return {string} 反映後の施設名
 */
function applyFacilityResolutionToCell(facilityCell, colData, resolved) {
  const officialFacilityName =
    resolved.matchType === 'partial'
      ? colData.facilityName
      : resolved.officialName || colData.facilityName;

  if (resolved.matchType === 'partial') {
    const candidateNames = resolved.candidates.map((c) => c.officialName).join('／');
    facilityCell.setNote(
      `施設名が部分一致のみ: 候補 ${candidateNames}。マスター別名に登録するか正式名称を入力してください`
    );
  } else if (resolved.matchType === 'none') {
    facilityCell.setNote(FACILITY_UNMATCHED_NOTE);
  } else {
    if (resolved.matchType === 'exact' || resolved.matchType === 'core') {
      facilityCell.clearNote();
    }
    if (officialFacilityName && officialFacilityName !== colData.facilityName) {
      facilityCell.setValue(officialFacilityName);
      colData.facilityName = officialFacilityName;
    }
  }

  return officialFacilityName;
}

const UNREGISTERED_OUR_DOCTOR_WARNING_BG = '#FFF2CC';

/**
 * 入力シート14行目（担当医師）が OUR_DOCTOR_OPTIONS に未登録かを判定し、
 * 未登録時のみ事前警告メモを返す純粋ヘルパー
 * @param {string} rawOurDept
 * @param {string} rawOurDoctor
 * @return {{isUnregistered: boolean, normalizedDept: string, normalizedDoctor: string, warningNote: string}}
 */
function evaluateOurDoctorInputWarning(rawOurDept, rawOurDoctor) {
  const trimmedDoc = String(rawOurDoctor || '').trim();
  if (!trimmedDoc) {
    return {
      isUnregistered: false,
      normalizedDept: String(rawOurDept || '').trim(),
      normalizedDoctor: '',
      warningNote: '',
    };
  }
  const normalized = normalizeOurDeptAndDoctor(rawOurDept, trimmedDoc);
  if (!normalized.doctor) {
    return {
      isUnregistered: true,
      normalizedDept: normalized.dept,
      normalizedDoctor: '',
      warningNote: `⚠ 登録外の担当医師名（${trimmedDoc}）です。このまま一括実行すると kintone・台帳の担当医師は空欄となり、備考欄へ退避されます。正規の担当医を追加する場合は kintone（App 195）とシステム設定を更新してください。`,
    };
  }
  return {
    isUnregistered: false,
    normalizedDept: normalized.dept,
    normalizedDoctor: normalized.doctor,
    warningNote: '',
  };
}

/**
 * 入力シート14行目（担当医師）セルへ未登録医師の警告メモ・薄黄色背景色を付与し、
 * 正規医師（または空欄）へ修正された際はメモと背景色を自動解除する
 * @param {GoogleAppsScript.Spreadsheet.Range} doctorCell
 * @param {string} rawOurDept
 * @param {string} rawOurDoctor
 * @return {{isUnregistered: boolean, normalizedDept: string, normalizedDoctor: string, warningNote: string}}
 */
function applyOurDoctorValidationToCell(doctorCell, rawOurDept, rawOurDoctor) {
  const check = evaluateOurDoctorInputWarning(rawOurDept, rawOurDoctor);
  if (check.isUnregistered) {
    doctorCell.setNote(check.warningNote);
    doctorCell.setBackground(UNREGISTERED_OUR_DOCTOR_WARNING_BG);
  } else {
    doctorCell.clearNote();
    doctorCell.setBackground(null);
  }
  return check;
}

/**
 * 【要件A】JSON文字列をパースしてC列以降に横展開し、
 * 施設マスター名寄せ＆年度別台帳との5重ロック自動照合を一括実行する
 *
 * @param {string} rawJsonText
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet=} ss
 * @return {{expandedCount: number, matchedCount: number, startCol: number}}
 */
function expandJsonAndMatchLedger(rawJsonText, ss) {
  const spreadsheet = ss || SpreadsheetApp.getActiveSpreadsheet();
  const inputSheet = spreadsheet.getSheetByName(SANTE_CONFIG.SHEETS.INPUT);
  if (!inputSheet) {
    throw new Error(`シート「${SANTE_CONFIG.SHEETS.INPUT}」が存在しません。初期設定を実行してください。`);
  }

  const rawRecords = parseGeminiJsonInput(rawJsonText);
  if (rawRecords.length === 0) {
    return { expandedCount: 0, matchedCount: 0, startCol: 3 };
  }

  const facilityMasterList = loadFacilityMasterList(spreadsheet);
  const startCol = findNextAvailableColumn(inputSheet);
  const numCols = rawRecords.length;

  // 4行目（ステータス行）＋ 5〜20行目（16行分）の列マトリクスを構築
  const statusRowValues = [];
  const rowCount = SANTE_CONFIG.INPUT_LAYOUT.ROW_END - SANTE_CONFIG.INPUT_LAYOUT.ROW_START + 1; // 16
  const columnMatrix = Array.from({ length: rowCount }, () => new Array(numCols).fill(''));
  const targetNotes = new Array(numCols).fill('');
  const facilityNotes = new Array(numCols).fill('');
  const ourDoctorNotes = new Array(numCols).fill('');
  const ourDoctorWarningFlags = new Array(numCols).fill(false);

  let matchedCount = 0;

  rawRecords.forEach((rawItem, colIdx) => {
    const rec = normalizeRawJsonRecord(rawItem);

    // 14行目（担当医師）が未登録（OUR_DOCTOR_OPTIONS外）の場合は展開時点で事前警告を付与
    const doctorCheck = evaluateOurDoctorInputWarning(rec.ourDept, rec.ourDoctor);
    if (doctorCheck.isUnregistered) {
      ourDoctorNotes[colIdx] = doctorCheck.warningNote;
      ourDoctorWarningFlags[colIdx] = true;
    }

    // 施設マスターによる名寄せ（正式名称・更新用キー・FAX番号の取得）
    const resolvedFacility = resolveFacility(rec.facilityName, facilityMasterList);
    const officialFacilityName =
      resolvedFacility.matchType === 'partial'
        ? rec.facilityName
        : resolvedFacility.officialName || rec.facilityName;
    if (resolvedFacility.matchType === 'partial') {
      const candidateNames = resolvedFacility.candidates.map((c) => c.officialName).join('／');
      facilityNotes[colIdx] = `施設名が部分一致のみ: 候補 ${candidateNames}。マスター別名に登録するか正式名称を入力してください`;
    } else if (resolvedFacility.matchType === 'none') {
      facilityNotes[colIdx] = FACILITY_UNMATCHED_NOTE;
    }

    // 15行目: 前方 かつ 入院 かつ 受診日が確定している場合は初期値 TRUE、外来・未確定等は FALSE（手動チェック可）
    const defaultNeedReport =
      rec.phase === SANTE_CONFIG.PHASES.FORWARD &&
      Boolean(rec.visitDate) &&
      rec.visitType === SANTE_CONFIG.VISIT_TYPES.INPATIENT;
    const needFirstReport =
      rec.needFirstReport !== null ? rec.needFirstReport : defaultNeedReport;

    // 18行目: 連携フェーズが「返書」または「後方」の場合、5重ロック自動照合を実行（受診日が空なら照合スキップ）
    let targetRecordInfo = '';
    let matchResult = null;
    const isReplyOrBackward =
      rec.phase === SANTE_CONFIG.PHASES.REPLY || rec.phase === SANTE_CONFIG.PHASES.BACKWARD;

    if (isReplyOrBackward) {
      if (!rec.visitDate) {
        targetRecordInfo = '';
        targetNotes[colIdx] = '受診日が空のため照合できません';
      } else {
        matchResult = findFiveLockTarget(
          {
            visitDate: rec.visitDate,
            patientId: rec.patientId,
            patientName: rec.patientName,
            phase: rec.phase,
            facilityName: officialFacilityName,
            facilityDoctor: rec.facilityDoctor,
            lookupKey: resolvedFacility.lookupKey,
          },
          facilityMasterList,
          spreadsheet
        );

        if (matchResult.matched) {
          targetRecordInfo = matchResult.formattedTargetInfo;
          matchedCount++;
          targetNotes[colIdx] = `5重ロック照合一致: ${matchResult.ledgerSheetName} 行#${matchResult.ledgerRowNumber}`;
        } else if (matchResult.unmatchedReason === 'candidate_mismatch') {
          targetRecordInfo = '';
          targetNotes[colIdx] = formatPartialReplyCandidateNote(matchResult.partialCandidates);
        } else if (rec.phase === SANTE_CONFIG.PHASES.REPLY) {
          targetRecordInfo = '';
          targetNotes[colIdx] = REPLY_NO_FORWARD_NOTE;
        } else {
          targetRecordInfo = '';
          targetNotes[colIdx] = '5重ロック照合: 該当する未返書の前方紹介レコードが見つかりませんでした。';
        }
      }
    }

    let initialColStatus = SANTE_CONFIG.COLUMN_SYNC_STATUS.PENDING;
    if (!rec.phase) {
      initialColStatus = SANTE_CONFIG.COLUMN_SYNC_STATUS.PHASE_UNRESOLVED;
    } else if (isExcludedNoRegisterPhase(rec.phase)) {
      initialColStatus = SANTE_CONFIG.COLUMN_SYNC_STATUS.EXCLUDED_PENDING;
    } else if (!rec.visitDate) {
      initialColStatus = SANTE_CONFIG.COLUMN_SYNC_STATUS.VISIT_DATE_UNRESOLVED;
    } else if (rec.phase === SANTE_CONFIG.PHASES.REPLY && matchResult && !matchResult.matched) {
      if (matchResult.unmatchedReason === 'candidate_mismatch') {
        initialColStatus = SANTE_CONFIG.COLUMN_SYNC_STATUS.REPLY_CANDIDATE_REVIEW;
      } else {
        initialColStatus = SANTE_CONFIG.COLUMN_SYNC_STATUS.REPLY_NO_FORWARD;
      }
    }
    statusRowValues.push(initialColStatus);

    // 5行目〜20行目（index 0〜15）へのマッピング
    columnMatrix[0][colIdx] = rec.visitDate;           // 5行目: 受診日
    columnMatrix[1][colIdx] = rec.patientId;           // 6行目: 患者ID
    columnMatrix[2][colIdx] = rec.patientName;         // 7行目: 患者氏名
    columnMatrix[3][colIdx] = rec.phase;               // 8行目: 連携フェーズ
    columnMatrix[4][colIdx] = rec.visitType;           // 9行目: 受入・送出形態
    columnMatrix[5][colIdx] = officialFacilityName;    // 10行目: 連携先施設名（名寄せ後正式名称）
    columnMatrix[6][colIdx] = rec.facilityDept;        // 11行目: 連携先診療科
    columnMatrix[7][colIdx] = rec.facilityDoctor;      // 12行目: 連携先医師名
    columnMatrix[8][colIdx] = rec.ourDept;             // 13行目: 当院担当診療科
    columnMatrix[9][colIdx] = rec.ourDoctor;           // 14行目: 担当医師
    columnMatrix[10][colIdx] = needFirstReport;        // 15行目: 📝 第一報作成
    columnMatrix[11][colIdx] = '';                     // 16行目: 🔗 報告書ドキュメント
    columnMatrix[12][colIdx] = false;                  // 17行目: ✅ FAX送信完了
    columnMatrix[13][colIdx] = targetRecordInfo;       // 18行目: 🎯 返書消込ターゲットID
    columnMatrix[14][colIdx] = rec.remarks;            // 19行目: 備考・連絡事項
    columnMatrix[15][colIdx] = rec.referralDept;       // 20行目: 紹介先診療科（宛先科）
  });

  // 入力規則とチェックボックスを設定した上で値を一括書き込み
  applyInputColumnValidations(inputSheet, startCol, numCols);

  const statusRowRange = inputSheet.getRange(
    SANTE_CONFIG.INPUT_LAYOUT.STATUS_ROW,
    startCol,
    1,
    numCols
  );
  statusRowRange
    .setValues([statusRowValues])
    .setHorizontalAlignment('center')
    .setFontWeight('bold');
  for (let cIdx = 0; cIdx < numCols; cIdx++) {
    inputSheet
      .getRange(SANTE_CONFIG.INPUT_LAYOUT.STATUS_ROW, startCol + cIdx)
      .setBackground(getInputStatusCellBackground(statusRowValues[cIdx]));
  }

  inputSheet
    .getRange(SANTE_CONFIG.INPUT_LAYOUT.ROW_START, startCol, rowCount, numCols)
    .setValues(columnMatrix);

  // 10行目に部分一致・未一致の警告メモを付与（一致時は空文字でクリア）
  inputSheet
    .getRange(SANTE_CONFIG.INPUT_LAYOUT.ROWS.FACILITY_NAME, startCol, 1, numCols)
    .setNotes([facilityNotes]);

  // 14行目（担当医師）に未登録医師の警告メモ・薄黄色背景色を付与（正規医師・空欄時はクリア）
  inputSheet
    .getRange(SANTE_CONFIG.INPUT_LAYOUT.ROWS.OUR_DOCTOR, startCol, 1, numCols)
    .setNotes([ourDoctorNotes]);
  for (let cIdx = 0; cIdx < numCols; cIdx++) {
    inputSheet
      .getRange(SANTE_CONFIG.INPUT_LAYOUT.ROWS.OUR_DOCTOR, startCol + cIdx)
      .setBackground(ourDoctorWarningFlags[cIdx] ? UNREGISTERED_OUR_DOCTOR_WARNING_BG : null);
  }

  // 18行目に照合結果の補足メモを付与
  inputSheet
    .getRange(SANTE_CONFIG.INPUT_LAYOUT.ROWS.TARGET_RECORD_INFO, startCol, 1, numCols)
    .setNotes([targetNotes]);

  // ダッシュボードが存在する場合、年度切替や前年度台帳有無のズレがあれば自動再構築（例外隔離）
  if (typeof ensureDashboardMatchesCurrentFiscalYear === 'function') {
    ensureDashboardMatchesCurrentFiscalYear(spreadsheet);
  }

  spreadsheet.toast(
    `${numCols}件の患者データを横展開しました（5重ロック自動照合ヒット: ${matchedCount}件）`,
    '✅ SANTE-BRIDGE 展開完了',
    6
  );

  return {
    expandedCount: numCols,
    matchedCount: matchedCount,
    startCol: startCol,
  };
}

/**
 * 紹介・逆紹介入力シートのC列以降の全有効列データを読み取る
 * @param {GoogleAppsScript.Spreadsheet.Sheet} inputSheet
 * @return {Array<{
 *   colNumber: number,
 *   syncStatus: string,
 *   visitDate: string,
 *   patientId: string,
 *   patientName: string,
 *   phase: string,
 *   visitType: string,
 *   facilityName: string,
 *   facilityDept: string,
 *   facilityDoctor: string,
 *   ourDept: string,
 *   ourDoctor: string,
 *   needFirstReport: boolean,
 *   reportDocUrl: string,
 *   faxSent: boolean,
 *   targetRecordInfo: string,
 *   remarks: string
 * }>}
 */
function readAllInputColumns(inputSheet) {
  const startCol = SANTE_CONFIG.INPUT_LAYOUT.DATA_START_COL;
  const lastCol = inputSheet.getLastColumn();
  if (lastCol < startCol) return [];

  const numCols = lastCol - startCol + 1;
  const statusRow = SANTE_CONFIG.INPUT_LAYOUT.STATUS_ROW;
  const totalRows = SANTE_CONFIG.INPUT_LAYOUT.ROW_END - statusRow + 1; // 4行目〜20行目 (17行)

  const values = inputSheet.getRange(statusRow, startCol, totalRows, numCols).getValues();
  const columns = [];

  for (let c = 0; c < numCols; c++) {
    const rawVisitDateCell = String(
      values[1][c] !== undefined && values[1][c] !== null ? values[1][c] : ''
    ).trim();
    const visitDate = normalizeValidVisitDateYMD(values[1][c]);
    const patientId = String(values[2][c] || '').trim();
    const patientName = String(values[3][c] || '').trim();
    const phase = String(values[4][c] || '').trim();
    const facilityName = String(values[6][c] || '').trim();

    // 完全に空の列はスキップ
    if (!rawVisitDateCell && !visitDate && !patientId && !patientName && !phase && !facilityName) {
      continue;
    }

    const normalizedPhase = normalizePhaseValue(phase);
    columns.push({
      colNumber: startCol + c,
      syncStatus: String(values[0][c] || '').trim(),
      visitDate: visitDate,
      patientId: patientId,
      patientName: patientName,
      phase: normalizedPhase,
      visitType: normalizeVisitTypeForPhase(values[5][c], normalizedPhase),
      facilityName: facilityName,
      facilityDept: String(values[7][c] || '').trim(),
      facilityDoctor: String(values[8][c] || '').trim(),
      ourDept: String(values[9][c] || '').trim(),
      ourDoctor: String(values[10][c] || '').trim(),
      needFirstReport: values[11][c] === true || String(values[11][c]).toUpperCase() === 'TRUE',
      reportDocUrl: String(values[12][c] || '').trim(),
      faxSent: values[13][c] === true || String(values[13][c]).toUpperCase() === 'TRUE',
      targetRecordInfo: String(values[14][c] || '').trim(),
      remarks: String(values[15][c] || '').trim(),
      referralDept: normalizeReferralDeptOption(values[16][c], normalizedPhase),
    });
  }

  return columns;
}

/**
 * 【要件B: 実行ボタンによる一括処理】
 * 1. 第一報（受診・入院報告書）Googleドキュメント生成
 * 2. kintone（アプリB / ID: 195）への一括POST（新規登録）と年度別台帳追記
 * 3. kintone（アプリB）への一括PUT（返書日消込）と年度別台帳更新
 *
 * @return {{
 *   docsGenerated: number,
 *   kintonePosted: number,
 *   kintonePutUpdated: number,
 *   ledgerUpdated: number,
 *   autoClearedCount?: number
 * }}
 */
function executeBatchProcess() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) {
    SpreadsheetApp.getActiveSpreadsheet().toast(
      '現在別のプロセスが一括処理を実行中です。しばらく待ってから再実行してください。',
      '⏳ 処理中',
      5
    );
    return { docsGenerated: 0, kintonePosted: 0, kintonePutUpdated: 0, ledgerUpdated: 0 };
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const inputSheet = ss.getSheetByName(SANTE_CONFIG.SHEETS.INPUT);
  if (!inputSheet) {
    lock.releaseLock();
    throw new Error(`シート「${SANTE_CONFIG.SHEETS.INPUT}」が見つかりません。`);
  }

  const rows = SANTE_CONFIG.INPUT_LAYOUT.ROWS;
  const statusRow = SANTE_CONFIG.INPUT_LAYOUT.STATUS_ROW;
  const facilityMasterList = loadFacilityMasterList(ss);
  const columns = readAllInputColumns(inputSheet);

  if (columns.length === 0) {
    lock.releaseLock();
    ss.toast('処理対象となる患者データ列がありません。', 'ℹ️ SANTE-BRIDGE', 5);
    return { docsGenerated: 0, kintonePosted: 0, kintonePutUpdated: 0, ledgerUpdated: 0 };
  }

  let docsGenerated = 0;
  let kintonePosted = 0;
  let kintonePutUpdated = 0;
  let ledgerUpdated = 0;
  const syncedColNumbersSet = new Set();

  try {
    // =========================================================================
    // Step 0: 未分類（空）保留・登録対象外3分類・受診日未確定保留・重複登録ガードの振り分け
    // =========================================================================
    columns.forEach((colData) => {
      if (!colData.phase) {
        inputSheet
          .getRange(statusRow, colData.colNumber)
          .setValue(SANTE_CONFIG.COLUMN_SYNC_STATUS.PHASE_UNRESOLVED)
          .setBackground(getInputStatusCellBackground(SANTE_CONFIG.COLUMN_SYNC_STATUS.PHASE_UNRESOLVED));
        colData.syncStatus = SANTE_CONFIG.COLUMN_SYNC_STATUS.PHASE_UNRESOLVED;
        return;
      }

      if (isExcludedNoRegisterPhase(colData.phase)) {
        if (colData.targetRecordInfo) {
          inputSheet
            .getRange(rows.TARGET_RECORD_INFO, colData.colNumber)
            .setNote('登録対象外のため返書消込は行いません');
        }
        inputSheet
          .getRange(statusRow, colData.colNumber)
          .setValue(SANTE_CONFIG.COLUMN_SYNC_STATUS.EXCLUDED_DONE)
          .setBackground(getInputStatusCellBackground(SANTE_CONFIG.COLUMN_SYNC_STATUS.EXCLUDED_DONE));
        colData.syncStatus = SANTE_CONFIG.COLUMN_SYNC_STATUS.EXCLUDED_DONE;
        syncedColNumbersSet.add(colData.colNumber);
        return;
      }

      if (!colData.visitDate) {
        inputSheet
          .getRange(statusRow, colData.colNumber)
          .setValue(SANTE_CONFIG.COLUMN_SYNC_STATUS.VISIT_DATE_UNRESOLVED)
          .setBackground(getInputStatusCellBackground(SANTE_CONFIG.COLUMN_SYNC_STATUS.VISIT_DATE_UNRESOLVED));
        colData.syncStatus = SANTE_CONFIG.COLUMN_SYNC_STATUS.VISIT_DATE_UNRESOLVED;
        return;
      }

      // 連携フェーズ・受診日・対象外区分・重複状態が修正されて再実行された場合は保留ステータスを未連携へ戻す
      if (
        colData.syncStatus === SANTE_CONFIG.COLUMN_SYNC_STATUS.PHASE_UNRESOLVED ||
        colData.syncStatus === SANTE_CONFIG.COLUMN_SYNC_STATUS.VISIT_DATE_UNRESOLVED ||
        colData.syncStatus === SANTE_CONFIG.COLUMN_SYNC_STATUS.EXCLUDED_PENDING ||
        colData.syncStatus.startsWith(SANTE_CONFIG.COLUMN_SYNC_STATUS.DUPLICATE_PREFIX)
      ) {
        inputSheet
          .getRange(statusRow, colData.colNumber)
          .setValue(SANTE_CONFIG.COLUMN_SYNC_STATUS.PENDING)
          .setBackground(getInputStatusCellBackground(SANTE_CONFIG.COLUMN_SYNC_STATUS.PENDING));
        colData.syncStatus = SANTE_CONFIG.COLUMN_SYNC_STATUS.PENDING;
      }

      // 重複登録ガード: 新規登録対象（前方・後方）の未連携列について、既存台帳（当年度＋前年度）との重複をチェック
      const isNewRegisterPhase =
        colData.phase === SANTE_CONFIG.PHASES.FORWARD ||
        colData.phase === SANTE_CONFIG.PHASES.BACKWARD;
      if (
        isNewRegisterPhase &&
        colData.syncStatus !== SANTE_CONFIG.COLUMN_SYNC_STATUS.SYNCED
      ) {
        const dup = findDuplicateLedgerRecord(
          {
            visitDate: colData.visitDate,
            patientId: colData.patientId,
            patientName: colData.patientName,
            phase: colData.phase,
            facilityName: colData.facilityName,
          },
          facilityMasterList,
          ss
        );
        if (dup.isDuplicate) {
          const dupStatus = `${SANTE_CONFIG.COLUMN_SYNC_STATUS.DUPLICATE_PREFIX}（既存: kintone#${dup.kintoneRecordId || 'ID不明'}）`;
          inputSheet
            .getRange(statusRow, colData.colNumber)
            .setValue(dupStatus)
            .setBackground(getInputStatusCellBackground(dupStatus));
          colData.syncStatus = dupStatus;
          colData._isDuplicateBlocked = true;
        }
      }
    });

    // =========================================================================
    // Step 1: 第一報（受診・入院報告書）Googleドキュメント生成
    // （15行目 `📝 第一報作成` が TRUE かつ 16行目が空欄の列。未分類・登録対象外・受診日未確定・重複ブロック列は除外）
    // =========================================================================
    columns.forEach((colData) => {
      if (
        !colData.phase ||
        isExcludedNoRegisterPhase(colData.phase) ||
        !colData.visitDate ||
        colData._isDuplicateBlocked
      ) {
        return;
      }
      if (colData.needFirstReport && !colData.reportDocUrl) {
        const docResult = generateFirstReportDoc(colData, facilityMasterList);
        colData.reportDocUrl = docResult.docUrl;

        inputSheet.getRange(rows.REPORT_DOC_URL, colData.colNumber).setValue(docResult.docUrl);
        if (colData.syncStatus !== SANTE_CONFIG.COLUMN_SYNC_STATUS.SYNCED) {
          inputSheet
            .getRange(statusRow, colData.colNumber)
            .setValue(SANTE_CONFIG.COLUMN_SYNC_STATUS.DOC_READY);
        }
        docsGenerated++;
      }
    });

    // =========================================================================
    // Step 2: kintone（アプリB / ID: 195）への一括POST（新規登録）と台帳追記
    // （連携フェーズが「前方」または「後方」かつ受診日が確定している未連携列のみ。「返書」および登録対象外3分類・未分類・受診日未確定・重複列はPOSTしない）
    // =========================================================================
    const postCandidateCols = columns.filter((colData) => {
      if (
        colData._isDuplicateBlocked ||
        colData.syncStatus === SANTE_CONFIG.COLUMN_SYNC_STATUS.SYNCED ||
        colData.syncStatus === SANTE_CONFIG.COLUMN_SYNC_STATUS.EXCLUDED_DONE ||
        colData.syncStatus === SANTE_CONFIG.COLUMN_SYNC_STATUS.PHASE_UNRESOLVED ||
        colData.syncStatus === SANTE_CONFIG.COLUMN_SYNC_STATUS.VISIT_DATE_UNRESOLVED ||
        colData.syncStatus.startsWith(SANTE_CONFIG.COLUMN_SYNC_STATUS.DUPLICATE_PREFIX) ||
        !colData.visitDate
      ) {
        return false;
      }
      return (
        colData.phase === SANTE_CONFIG.PHASES.FORWARD ||
        colData.phase === SANTE_CONFIG.PHASES.BACKWARD
      );
    });

    if (postCandidateCols.length > 0) {
      const nowStr = formatDateTimeNow();
      const postRecordsPayload = postCandidateCols.map((colData) => {
        const resolved = resolveFacility(colData.facilityName, facilityMasterList);
        // 施設マスター名寄せ結果で入力シート10行目も最新化（partial / none の警告付与、exact / core でクリア）
        const facilityCell = inputSheet.getRange(rows.FACILITY_NAME, colData.colNumber);
        const officialFacilityName = applyFacilityResolutionToCell(facilityCell, colData, resolved);

        const replyStatus = decideInitialReplyStatus(colData.phase, colData.remarks);
        const normalizedOur = normalizeOurDeptAndDoctor(
          colData.ourDept,
          colData.ourDoctor,
          '',
          colData.remarks
        );
        const mergedRemarks = mergeExtraNoteIntoRemarks(colData.remarks, normalizedOur.extraNote);

        let faxStatus = SANTE_CONFIG.FAX_STATUS.NOT_REQUIRED;
        if (colData.faxSent) {
          faxStatus = SANTE_CONFIG.FAX_STATUS.SENT;
        } else if (colData.needFirstReport) {
          faxStatus = SANTE_CONFIG.FAX_STATUS.UNSENT;
        }

        const normalizedVisitType = normalizeVisitTypeForPhase(colData.visitType, colData.phase);
        if (normalizedVisitType !== colData.visitType) {
          colData.visitType = normalizedVisitType;
          inputSheet.getRange(rows.VISIT_TYPE, colData.colNumber).setValue(normalizedVisitType);
        }
        const normalizedReferralDept = normalizeReferralDeptOption(
          colData.referralDept,
          colData.phase
        );

        return {
          _colData: colData,
          _matchType: resolved.matchType,
          registeredAt: nowStr,
          visitDate: colData.visitDate,
          patientId: colData.patientId,
          patientName: colData.patientName,
          phase: colData.phase,
          visitType: normalizedVisitType,
          lookupKey: resolved.lookupKey,
          facilityName: officialFacilityName,
          facilityDept: colData.facilityDept,
          referralDept: normalizedReferralDept,
          facilityDoctor: colData.facilityDoctor,
          ourDept: normalizedOur.dept,
          ourDoctor: normalizedOur.doctor,
          replyStatus: replyStatus,
          replyDate: '',
          firstReportUrl: colData.reportDocUrl,
          faxStatus: faxStatus,
          remarks: mergedRemarks,
        };
      });

      // kintone `/k/v1/records.json` (POST) 一括登録
      const postResponse = postRecordsToKintoneBatch(postRecordsPayload);
      const issuedIds = postResponse.ids;

      // 発番された kintoneレコードID を付与して年度別台帳の最下行へ一括追記
      const ledgerRowsToAppend = postRecordsPayload.map((item, idx) => ({
        ...item,
        kintoneRecordId: issuedIds[idx] || '',
      }));

      appendRecordsToLedger(ledgerRowsToAppend, ss);
      kintonePosted = ledgerRowsToAppend.length;

      // 入力シートのステータスを「✅ kintone反映済」に更新（部分一致保留以外の列は自動クリア対象に追加）
      postRecordsPayload.forEach((item, idx) => {
        const colNum = item._colData.colNumber;
        const recId = issuedIds[idx] || '';
        inputSheet
          .getRange(statusRow, colNum)
          .setValue(SANTE_CONFIG.COLUMN_SYNC_STATUS.SYNCED)
          .setBackground('#d9ead3');
        inputSheet
          .getRange(rows.VISIT_DATE, colNum)
          .setNote(`kintone登録済: レコードID #${recId} (${nowStr})`);
        item._colData.syncStatus = SANTE_CONFIG.COLUMN_SYNC_STATUS.SYNCED;
        if (item._matchType !== 'partial') {
          syncedColNumbersSet.add(colNum);
        }
      });
    }

    // =========================================================================
    // Step 3: kintone（アプリB）への一括PUT（返書日消込）と年度別台帳更新
    // （連携フェーズが「返書」または「後方」で、18行目に `kintone#<レコードID>` が入っている列）
    // ※ 登録対象外3分類・未分類・重複ブロック列は18行目にIDがあってもPUTしない
    // =========================================================================
    const putCandidateItems = [];
    columns.forEach((colData) => {
      if (colData._isDuplicateBlocked) return;
      if (
        colData.phase !== SANTE_CONFIG.PHASES.REPLY &&
        colData.phase !== SANTE_CONFIG.PHASES.BACKWARD
      ) {
        return;
      }
      if (!colData.visitDate) return;

      // 返書列についても10行目の施設名警告メモ（partial / none / 一致時クリア）を最新化
      if (colData.phase === SANTE_CONFIG.PHASES.REPLY) {
        const replyResolved = resolveFacility(colData.facilityName, facilityMasterList);
        applyFacilityResolutionToCell(
          inputSheet.getRange(rows.FACILITY_NAME, colData.colNumber),
          colData,
          replyResolved
        );
      }

      if (!colData.targetRecordInfo) return;

      // 既に返書消込が完了している純粋返書列は二重PUTしない
      const targetCellNote = inputSheet
        .getRange(rows.TARGET_RECORD_INFO, colData.colNumber)
        .getNote();
      if (targetCellNote && targetCellNote.includes('[消込完了]')) {
        return;
      }

      const parsedTarget = parseTargetRecordInfo(colData.targetRecordInfo);
      if (!parsedTarget || !parsedTarget.kintoneRecordId) return;

      const replyDate = colData.visitDate;
      putCandidateItems.push({
        colData: colData,
        kintoneRecordId: parsedTarget.kintoneRecordId,
        ledgerRowNumber: parsedTarget.ledgerRowNumber,
        fiscalYear: parsedTarget.fiscalYear,
        replyDate: replyDate,
      });
    });

    if (putCandidateItems.length > 0) {
      // kintone `/k/v1/records.json` (PUT) で返書日・返書ステータスを一括更新
      const putResult = putReplyDatesToKintoneBatch(
        putCandidateItems.map((item) => ({
          kintoneRecordId: item.kintoneRecordId,
          replyDate: item.replyDate,
          replyStatus: SANTE_CONFIG.REPLY_STATUS.COMPLETED,
        }))
      );
      kintonePutUpdated = putResult.updatedIds.length;

      // 年度別台帳タブの該当行の返書ステータスを "作成・送付完了"、返書日を今回の日付に更新
      ledgerUpdated = updateLedgerReplyRecords(putCandidateItems, ss);

      // 入力シート18行目のメモと4行目ステータスを更新
      const nowStr = formatDateTimeNow();
      putCandidateItems.forEach((item) => {
        const colNum = item.colData.colNumber;
        const targetCell = inputSheet.getRange(rows.TARGET_RECORD_INFO, colNum);
        const prevNote = targetCell.getNote();
        targetCell.setNote(
          `${prevNote ? prevNote + '\n' : ''}[消込完了] kintone#${item.kintoneRecordId} / 返書日:${item.replyDate} (${nowStr})`
        );

        inputSheet
          .getRange(statusRow, colNum)
          .setValue(SANTE_CONFIG.COLUMN_SYNC_STATUS.SYNCED)
          .setBackground('#d9ead3');

        const resolvedFacility = resolveFacility(item.colData.facilityName, facilityMasterList);
        if (resolvedFacility.matchType !== 'partial') {
          syncedColNumbersSet.add(colNum);
        }
      });
    }

    // Step 4: 今回の一括実行で完了した列（同期成功列および登録対象外列）と C2:C3 を自動クリアし、未処理列を左詰め整理
    let autoClearedCount = 0;
    if (syncedColNumbersSet.size > 0) {
      const clearRes = clearSyncedInputColumnsAfterBatch(
        inputSheet,
        Array.from(syncedColNumbersSet)
      );
      autoClearedCount = clearRes.clearedCount;
    }

    // ダッシュボードが存在する場合、年度切替や台帳新設によるズレがあれば自動再構築（例外隔離）
    if (typeof ensureDashboardMatchesCurrentFiscalYear === 'function') {
      ensureDashboardMatchesCurrentFiscalYear(ss);
    }

    // 完了通知（トースト ＆ Slack通知）
    const summaryMsg = `第一報生成: ${docsGenerated}件 / kintone新規POST: ${kintonePosted}件 / 返書消込PUT: ${kintonePutUpdated}件 (台帳消込: ${ledgerUpdated}件)。生成した第一報URLや登録内容は年度別連携台帳タブに記録され、入力シートの完了列をクリアしました（${autoClearedCount}列）。`;
    ss.toast(summaryMsg, '🎉 SANTE-BRIDGE 一括処理完了', 8);

    if (docsGenerated > 0 || kintonePosted > 0 || kintonePutUpdated > 0) {
      notifySlackMilestone('地域連携バッチ処理完了', summaryMsg, {
        '第一報ドキュメント生成': `${docsGenerated}件`,
        'kintone新規登録(POST)': `${kintonePosted}件`,
        'kintone返書消込(PUT)': `${kintonePutUpdated}件`,
        '台帳ステータス更新': `${ledgerUpdated}件`,
      });
    }

    return {
      docsGenerated,
      kintonePosted,
      kintonePutUpdated,
      ledgerUpdated,
      autoClearedCount,
    };
  } catch (err) {
    notifySlackError(
      '一括処理 (executeBatchProcess) 異常終了',
      err,
      {
        totalColumns: String(columns.length),
        docsGenerated: String(docsGenerated),
        kintonePosted: String(kintonePosted),
        kintonePutUpdated: String(kintonePutUpdated),
        ledgerUpdated: String(ledgerUpdated),
      },
      { includeStack: false }
    );
    ss.toast(`エラーが発生しました: ${err.message}`, '🚨 処理中断', 10);
    throw err;
  } finally {
    lock.releaseLock();
  }
}

/**
 * メニュー用補助関数: 第一報ドキュメントのみ先行生成する
 */
function executeFirstReportGenerationOnly() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const inputSheet = ss.getSheetByName(SANTE_CONFIG.SHEETS.INPUT);
  if (!inputSheet) return;

  const facilityMasterList = loadFacilityMasterList(ss);
  const columns = readAllInputColumns(inputSheet);
  const rows = SANTE_CONFIG.INPUT_LAYOUT.ROWS;
  let count = 0;

  columns.forEach((colData) => {
    if (
      !colData.phase ||
      isExcludedNoRegisterPhase(colData.phase) ||
      !colData.visitDate ||
      colData.syncStatus.startsWith(SANTE_CONFIG.COLUMN_SYNC_STATUS.DUPLICATE_PREFIX)
    ) {
      return;
    }
    if (colData.needFirstReport && !colData.reportDocUrl) {
      const res = generateFirstReportDoc(colData, facilityMasterList);
      inputSheet.getRange(rows.REPORT_DOC_URL, colData.colNumber).setValue(res.docUrl);
      count++;
    }
  });

  ss.toast(`第一報Googleドキュメントを ${count}件 生成しました。`, '📝 第一報生成完了', 6);
}

/**
 * メニュー用補助関数: 現在入力シートに展開されている全列に対して5重ロック照合を再実行する
 */
function reRunFiveLockMatchingForAllColumns() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const inputSheet = ss.getSheetByName(SANTE_CONFIG.SHEETS.INPUT);
  if (!inputSheet) return;

  const facilityMasterList = loadFacilityMasterList(ss);
  const columns = readAllInputColumns(inputSheet);
  const rows = SANTE_CONFIG.INPUT_LAYOUT.ROWS;
  const statusRow = SANTE_CONFIG.INPUT_LAYOUT.STATUS_ROW;
  let matchedCount = 0;

  columns.forEach((colData) => {
    const resolved = resolveFacility(colData.facilityName, facilityMasterList);
    const facilityCell = inputSheet.getRange(rows.FACILITY_NAME, colData.colNumber);
    applyFacilityResolutionToCell(facilityCell, colData, resolved);

    // 14行目（担当医師）の未登録警告メモ・背景色を最新化（正規医師へ修正された場合は自動解除）
    const doctorCell = inputSheet.getRange(rows.OUR_DOCTOR, colData.colNumber);
    applyOurDoctorValidationToCell(doctorCell, colData.ourDept, colData.ourDoctor);

    const isReplyOrBackward =
      colData.phase === SANTE_CONFIG.PHASES.REPLY ||
      colData.phase === SANTE_CONFIG.PHASES.BACKWARD;

    if (isReplyOrBackward) {
      const targetCell = inputSheet.getRange(rows.TARGET_RECORD_INFO, colData.colNumber);
      if (!colData.visitDate) {
        targetCell.setNote('受診日が空のため照合できません');
        return;
      }

      const prevTargetNote = targetCell.getNote();
      const isAlreadyReplied =
        colData.syncStatus === SANTE_CONFIG.COLUMN_SYNC_STATUS.SYNCED ||
        (prevTargetNote && prevTargetNote.includes('[消込完了]'));

      const matchResult = findFiveLockTarget(
        {
          visitDate: colData.visitDate,
          patientId: colData.patientId,
          patientName: colData.patientName,
          phase: colData.phase,
          facilityName: colData.facilityName,
          facilityDoctor: colData.facilityDoctor,
          lookupKey: resolved.lookupKey,
        },
        facilityMasterList,
        ss
      );

      if (matchResult.matched) {
        targetCell.setValue(matchResult.formattedTargetInfo);
        targetCell.setNote(
          `5重ロック再照合一致: ${matchResult.ledgerSheetName} 行#${matchResult.ledgerRowNumber}`
        );
        if (!isAlreadyReplied && colData.phase === SANTE_CONFIG.PHASES.REPLY) {
          inputSheet
            .getRange(statusRow, colData.colNumber)
            .setValue(SANTE_CONFIG.COLUMN_SYNC_STATUS.PENDING)
            .setBackground(getInputStatusCellBackground(SANTE_CONFIG.COLUMN_SYNC_STATUS.PENDING));
        }
        matchedCount++;
      } else if (!isAlreadyReplied && colData.phase === SANTE_CONFIG.PHASES.REPLY) {
        targetCell.setValue('');
        if (matchResult.unmatchedReason === 'candidate_mismatch') {
          const st = SANTE_CONFIG.COLUMN_SYNC_STATUS.REPLY_CANDIDATE_REVIEW;
          inputSheet
            .getRange(statusRow, colData.colNumber)
            .setValue(st)
            .setBackground(getInputStatusCellBackground(st));
          targetCell.setNote(formatPartialReplyCandidateNote(matchResult.partialCandidates));
        } else {
          const st = SANTE_CONFIG.COLUMN_SYNC_STATUS.REPLY_NO_FORWARD;
          inputSheet
            .getRange(statusRow, colData.colNumber)
            .setValue(st)
            .setBackground(getInputStatusCellBackground(st));
          targetCell.setNote(REPLY_NO_FORWARD_NOTE);
        }
      } else if (!isAlreadyReplied && colData.phase === SANTE_CONFIG.PHASES.BACKWARD) {
        if (matchResult.unmatchedReason === 'candidate_mismatch') {
          targetCell.setNote(formatPartialReplyCandidateNote(matchResult.partialCandidates));
        } else {
          targetCell.setNote('5重ロック照合: 該当する未返書の前方紹介レコードが見つかりませんでした。');
        }
      }
    }
  });

  ss.toast(`全列の再照合が完了しました（ヒット: ${matchedCount}件）`, '🔍 5重ロック再照合完了', 6);
}

/**
 * 入力シートの指定列範囲（4〜20行目）を値・メモ・入力規則（チェックボックス含む）・背景色・罫線・表示形式まで
 * 完全に白紙化する（空列への生テキスト FALSE 書き戻しは一切行わない）
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} inputSheet
 * @param {number} startCol 1-based 開始列
 * @param {number} numCols 列数
 */
function clearInputColumnRangeCompletely(inputSheet, startCol, numCols) {
  if (!inputSheet || numCols <= 0) return;
  const statusRow = SANTE_CONFIG.INPUT_LAYOUT.STATUS_ROW;
  const totalRows = SANTE_CONFIG.INPUT_LAYOUT.ROW_END - statusRow + 1; // 4〜20行目 (17行)
  const maxCols =
    typeof inputSheet.getMaxColumns === 'function'
      ? inputSheet.getMaxColumns()
      : startCol + numCols - 1;
  const safeNumCols = Math.min(numCols, Math.max(0, maxCols - startCol + 1));
  if (safeNumCols <= 0) return;

  const clearRange = inputSheet.getRange(statusRow, startCol, totalRows, safeNumCols);
  clearRange.clearContent();
  clearRange.clearNote();
  clearRange.clearDataValidations();
  clearRange.setBackground(null);
  clearRange.setBorder(false, false, false, false, false, false);
  clearRange.setNumberFormat('');
  if (typeof clearRange.setFontColor === 'function') clearRange.setFontColor(null);
  if (typeof clearRange.setFontWeight === 'function') clearRange.setFontWeight('normal');
  if (typeof clearRange.setHorizontalAlignment === 'function') clearRange.setHorizontalAlignment(null);
  if (typeof clearRange.setVerticalAlignment === 'function') clearRange.setVerticalAlignment(null);
}

/**
 * 標準入力範囲（C〜L列）内の空き列を、即座に手入力できるクリーンなテンプレート状態に整備する
 * - 4〜14・16・18〜20行目の値・警告背景・メモは空
 * - 8/9/13/14/20行目にプルダウン（setAllowInvalid(true)）、5/6行目に '@' 書式、標準罫線を適用
 * - 15/17行目に実チェックボックス（insertCheckboxes()）を設定したうえで値 false をセット
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} inputSheet
 * @param {number} startCol 1-based 開始列
 * @param {number} numCols 列数
 * @return {number} 実際に適用した列数
 */
function applyCleanStandardInputColumns(inputSheet, startCol, numCols) {
  if (!inputSheet || numCols <= 0) return 0;
  const maxCols =
    typeof inputSheet.getMaxColumns === 'function'
      ? inputSheet.getMaxColumns()
      : startCol + numCols - 1;
  const safeNumCols = Math.min(numCols, Math.max(0, maxCols - startCol + 1));
  if (safeNumCols <= 0) return 0;

  clearInputColumnRangeCompletely(inputSheet, startCol, safeNumCols);
  applyInputColumnValidations(inputSheet, startCol, safeNumCols);

  const rows = SANTE_CONFIG.INPUT_LAYOUT.ROWS;
  const falseRow = [new Array(safeNumCols).fill(false)];
  inputSheet.getRange(rows.NEED_FIRST_REPORT, startCol, 1, safeNumCols).setValues(falseRow);
  inputSheet.getRange(rows.FAX_SENT, startCol, 1, safeNumCols).setValues(falseRow);
  return safeNumCols;
}

/**
 * 入力シートの C列以降（4〜20行目）を全行走査し、
 * クリア対象列（excludedColNumbers）以外で、有効な入力値（15・17行目の未チェック false は除く）
 * または非空のメモ（Note）が1つ以上ある列番号（1-based 昇順）を漏れなく抽出する。
 * ※主要5項目が空でも備考（19行目）や担当医師（14行目）のみ入力された列を左詰めで誤消去しないための専用ヘルパー
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} inputSheet
 * @param {Array<number>|Set<number>} excludedColNumbers クリア対象として除外する1-based列番号
 * @param {number=} numColsToScan C列から走査する列数
 * @return {Array<number>} 残存させる1-based列番号配列（昇順）
 */
function collectNonEmptyRemainingColumnIndices(inputSheet, excludedColNumbers, numColsToScan) {
  if (!inputSheet) return [];
  const startCol = SANTE_CONFIG.INPUT_LAYOUT.DATA_START_COL;
  const statusRow = SANTE_CONFIG.INPUT_LAYOUT.STATUS_ROW;
  const totalRows = SANTE_CONFIG.INPUT_LAYOUT.ROW_END - statusRow + 1; // 4〜20行目 (17行)
  const rows = SANTE_CONFIG.INPUT_LAYOUT.ROWS;
  const needReportOffset = rows.NEED_FIRST_REPORT - statusRow;
  const faxSentOffset = rows.FAX_SENT - statusRow;

  const excludedSet =
    excludedColNumbers instanceof Set
      ? excludedColNumbers
      : new Set((excludedColNumbers || []).map((n) => Number(n)));

  const lastCol = inputSheet.getLastColumn();
  const maxCols =
    typeof inputSheet.getMaxColumns === 'function'
      ? inputSheet.getMaxColumns()
      : Math.max(lastCol, startCol + DEFAULT_INPUT_VALIDATION_COLS - 1);
  const existingCols = lastCol >= startCol ? lastCol - startCol + 1 : 0;
  const requestedSpan = Math.max(
    Number(numColsToScan) || 0,
    existingCols,
    DEFAULT_INPUT_VALIDATION_COLS
  );
  const safeSpan = Math.min(requestedSpan, Math.max(0, maxCols - startCol + 1));
  if (safeSpan <= 0) return [];

  const scanRange = inputSheet.getRange(statusRow, startCol, totalRows, safeSpan);
  const allValues = scanRange.getValues();
  const allNotes = scanRange.getNotes();

  const keepCols = [];
  for (let c = 0; c < safeSpan; c++) {
    const colNum = startCol + c;
    if (excludedSet.has(colNum)) continue;

    let hasMeaningfulContent = false;
    for (let r = 0; r < totalRows; r++) {
      const note = String(allNotes[r][c] || '').trim();
      if (note !== '') {
        hasMeaningfulContent = true;
        break;
      }
      const val = allValues[r][c];
      if (r === needReportOffset || r === faxSentOffset) {
        if (val === true || String(val).toUpperCase() === 'TRUE') {
          hasMeaningfulContent = true;
          break;
        }
      } else if (String(val !== undefined && val !== null ? val : '').trim() !== '') {
        hasMeaningfulContent = true;
        break;
      }
    }
    if (hasMeaningfulContent) {
      keepCols.push(colNum);
    }
  }

  return keepCols;
}

/**
 * 入力シート上で残存させる列（keepColNumbers）について、
 * 4〜20行目の値・メモ・背景色・表示形式・データ検証・文字色・太さ・水平/垂直配置を2D配列バッチ読み取りで一括スナップショット化する
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} inputSheet
 * @param {Array<number>} keepColNumbers 残存させる1-based列番号配列（昇順）
 * @param {number} numColsToScan C列から走査する列数
 * @return {{
 *   count: number,
 *   sourceSpanCols: number,
 *   values: Array<Array<*>>,
 *   notes: Array<Array<string>>,
 *   backgrounds: Array<Array<string|null>>,
 *   numberFormats: Array<Array<string>>,
 *   dataValidations: Array<Array<*>>,
 *   fontColors: Array<Array<string|null>>,
 *   fontWeights: Array<Array<string|null>>,
 *   horizontalAlignments: Array<Array<string|null>>,
 *   verticalAlignments: Array<Array<string|null>>
 * }}
 */
function buildRemainingColumns2DSnapshot(inputSheet, keepColNumbers, numColsToScan) {
  const startCol = SANTE_CONFIG.INPUT_LAYOUT.DATA_START_COL;
  const statusRow = SANTE_CONFIG.INPUT_LAYOUT.STATUS_ROW;
  const totalRows = SANTE_CONFIG.INPUT_LAYOUT.ROW_END - statusRow + 1; // 4〜20行目 (17行)
  const rows = SANTE_CONFIG.INPUT_LAYOUT.ROWS;

  if (!keepColNumbers || keepColNumbers.length === 0) {
    return {
      count: 0,
      sourceSpanCols: Math.max(0, Number(numColsToScan) || 0),
      values: [],
      notes: [],
      backgrounds: [],
      numberFormats: [],
      dataValidations: [],
      fontColors: [],
      fontWeights: [],
      horizontalAlignments: [],
      verticalAlignments: [],
    };
  }

  const maxKeepCol = Math.max(...keepColNumbers);
  const spanCols = Math.max(Number(numColsToScan) || 0, maxKeepCol - startCol + 1);
  const fullRange = inputSheet.getRange(statusRow, startCol, totalRows, spanCols);

  const allValues = fullRange.getValues();
  const allNotes = fullRange.getNotes();
  const allBackgrounds =
    typeof fullRange.getBackgrounds === 'function'
      ? fullRange.getBackgrounds()
      : Array.from({ length: totalRows }, () => new Array(spanCols).fill(''));
  const allNumberFormats =
    typeof fullRange.getNumberFormats === 'function'
      ? fullRange.getNumberFormats()
      : Array.from({ length: totalRows }, () => new Array(spanCols).fill(''));
  const allDataValidations =
    typeof fullRange.getDataValidations === 'function'
      ? fullRange.getDataValidations()
      : Array.from({ length: totalRows }, () => new Array(spanCols).fill(null));
  const allFontColors =
    typeof fullRange.getFontColors === 'function'
      ? fullRange.getFontColors()
      : Array.from({ length: totalRows }, () => new Array(spanCols).fill(null));
  const allFontWeights =
    typeof fullRange.getFontWeights === 'function'
      ? fullRange.getFontWeights()
      : Array.from({ length: totalRows }, () => new Array(spanCols).fill(null));
  const allHorizontalAlignments =
    typeof fullRange.getHorizontalAlignments === 'function'
      ? fullRange.getHorizontalAlignments()
      : Array.from({ length: totalRows }, () => new Array(spanCols).fill(null));
  const allVerticalAlignments =
    typeof fullRange.getVerticalAlignments === 'function'
      ? fullRange.getVerticalAlignments()
      : Array.from({ length: totalRows }, () => new Array(spanCols).fill(null));

  const remCount = keepColNumbers.length;
  const values = Array.from({ length: totalRows }, () => new Array(remCount).fill(''));
  const notes = Array.from({ length: totalRows }, () => new Array(remCount).fill(''));
  const backgrounds = Array.from({ length: totalRows }, () => new Array(remCount).fill(null));
  const numberFormats = Array.from({ length: totalRows }, () => new Array(remCount).fill(''));
  const dataValidations = Array.from({ length: totalRows }, () => new Array(remCount).fill(null));
  const fontColors = Array.from({ length: totalRows }, () => new Array(remCount).fill(null));
  const fontWeights = Array.from({ length: totalRows }, () => new Array(remCount).fill(null));
  const horizontalAlignments = Array.from({ length: totalRows }, () => new Array(remCount).fill(null));
  const verticalAlignments = Array.from({ length: totalRows }, () => new Array(remCount).fill(null));

  const needReportOffset = rows.NEED_FIRST_REPORT - statusRow;
  const faxSentOffset = rows.FAX_SENT - statusRow;
  const visitDateOffset = rows.VISIT_DATE - statusRow;
  const patientIdOffset = rows.PATIENT_ID - statusRow;
  const ourDeptOffset = rows.OUR_DEPT - statusRow;
  const ourDoctorOffset = rows.OUR_DOCTOR - statusRow;

  keepColNumbers.forEach((colNum, dstIdx) => {
    const srcIdx = colNum - startCol;
    const syncStatus = String(allValues[0][srcIdx] || '').trim();
    const docWarn = evaluateOurDoctorInputWarning(
      allValues[ourDeptOffset][srcIdx],
      allValues[ourDoctorOffset][srcIdx]
    );

    for (let r = 0; r < totalRows; r++) {
      let cellVal = allValues[r][srcIdx];
      if (r === needReportOffset || r === faxSentOffset) {
        cellVal = cellVal === true || String(cellVal).toUpperCase() === 'TRUE';
      }
      values[r][dstIdx] = cellVal;
      notes[r][dstIdx] = allNotes[r][srcIdx] || '';

      const rawBg = String(allBackgrounds[r][srcIdx] || '').trim();
      const hasCustomBg = Boolean(rawBg) && rawBg.toLowerCase() !== '#ffffff';
      if (r === 0) {
        backgrounds[r][dstIdx] = hasCustomBg
          ? rawBg
          : syncStatus
            ? getInputStatusCellBackground(syncStatus)
            : null;
      } else if (r === ourDoctorOffset && !hasCustomBg && docWarn.isUnregistered) {
        backgrounds[r][dstIdx] = UNREGISTERED_OUR_DOCTOR_WARNING_BG;
      } else {
        backgrounds[r][dstIdx] = hasCustomBg ? rawBg : null;
      }

      const rawFmt = allNumberFormats[r][srcIdx];
      if ((r === visitDateOffset || r === patientIdOffset) && !rawFmt) {
        numberFormats[r][dstIdx] = '@';
      } else {
        numberFormats[r][dstIdx] = rawFmt || '';
      }

      dataValidations[r][dstIdx] = allDataValidations[r][srcIdx] || null;

      const rawFontColor = String(allFontColors[r][srcIdx] || '').trim();
      fontColors[r][dstIdx] = rawFontColor || null;

      const rawFontWeight = String(allFontWeights[r][srcIdx] || '').trim();
      fontWeights[r][dstIdx] = rawFontWeight || (r === 0 && syncStatus ? 'bold' : null);

      const rawHAlign = String(allHorizontalAlignments[r][srcIdx] || '').trim();
      horizontalAlignments[r][dstIdx] = rawHAlign || (r === 0 && syncStatus ? 'center' : null);

      const rawVAlign = String(allVerticalAlignments[r][srcIdx] || '').trim();
      verticalAlignments[r][dstIdx] = rawVAlign || null;
    }
  });

  return {
    count: remCount,
    sourceSpanCols: spanCols,
    values: values,
    notes: notes,
    backgrounds: backgrounds,
    numberFormats: numberFormats,
    dataValidations: dataValidations,
    fontColors: fontColors,
    fontWeights: fontWeights,
    horizontalAlignments: horizontalAlignments,
    verticalAlignments: verticalAlignments,
  };
}

/**
 * 残存する未処理列の2Dスナップショットを C列（startCol=3）から左詰めで一括バッチ再配置し、
 * 10行目（施設名警告）・14行目（担当医師警告）・18行目（ターゲット）を含む全行の
 * 値・メモ・背景色・表示形式・入力規則・チェックボックス・文字色・太さ・水平/垂直配置を忠実に復元し、
 * 残データ列へ標準枠線を再適用する共通ヘルパー。
 * 空いた列は2ゾーンで整備する：
 * - 標準入力範囲（C〜L列）: プルダウン＋15・17行目の実チェックボックス(false)＋標準枠線を維持（他行値/警告背景/メモは空）
 * - 拡張列（M列以降）: 値・FALSE・背景色・罫線・入力規則・メモまで完全白紙化
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} inputSheet
 * @param {Object|Array} snapshotOrLegacy buildRemainingColumns2DSnapshot の戻り値（または旧配列形式）
 * @param {number} numColsToClear C列からクリア対象とする列幅
 */
function rewriteRemainingInputColumnsLeft(inputSheet, snapshotOrLegacy, numColsToClear) {
  const startCol = SANTE_CONFIG.INPUT_LAYOUT.DATA_START_COL;
  const statusRow = SANTE_CONFIG.INPUT_LAYOUT.STATUS_ROW;
  const rowEnd = SANTE_CONFIG.INPUT_LAYOUT.ROW_END;
  const totalRows = rowEnd - statusRow + 1; // 4〜20行目 (17行)
  const rows = SANTE_CONFIG.INPUT_LAYOUT.ROWS;

  // 旧配列形式での直接呼び出しにも後方互換で対応
  let snapshot;
  if (Array.isArray(snapshotOrLegacy)) {
    const remCount = snapshotOrLegacy.length;
    const values = Array.from({ length: totalRows }, () => new Array(remCount).fill(''));
    const notes = Array.from({ length: totalRows }, () => new Array(remCount).fill(''));
    const backgrounds = Array.from({ length: totalRows }, () => new Array(remCount).fill(null));
    const numberFormats = Array.from({ length: totalRows }, () => new Array(remCount).fill(''));
    const dataValidations = Array.from({ length: totalRows }, () => new Array(remCount).fill(null));
    const fontColors = Array.from({ length: totalRows }, () => new Array(remCount).fill(null));
    const fontWeights = Array.from({ length: totalRows }, () => new Array(remCount).fill(null));
    const horizontalAlignments = Array.from({ length: totalRows }, () => new Array(remCount).fill(null));
    const verticalAlignments = Array.from({ length: totalRows }, () => new Array(remCount).fill(null));
    const needReportOffset = rows.NEED_FIRST_REPORT - statusRow;
    const faxSentOffset = rows.FAX_SENT - statusRow;
    const visitDateOffset = rows.VISIT_DATE - statusRow;
    const patientIdOffset = rows.PATIENT_ID - statusRow;
    const ourDeptOffset = rows.OUR_DEPT - statusRow;
    const ourDoctorOffset = rows.OUR_DOCTOR - statusRow;

    snapshotOrLegacy.forEach((colObj, cIdx) => {
      const docWarn = evaluateOurDoctorInputWarning(
        colObj.values[ourDeptOffset][0],
        colObj.values[ourDoctorOffset][0]
      );
      for (let r = 0; r < totalRows; r++) {
        let cellVal = colObj.values[r][0];
        if (r === needReportOffset || r === faxSentOffset) {
          cellVal = cellVal === true || String(cellVal).toUpperCase() === 'TRUE';
        }
        values[r][cIdx] = cellVal;
        notes[r][cIdx] = colObj.notes[r][0] || '';
        if (r === 0) {
          backgrounds[r][cIdx] = colObj.syncStatus
            ? getInputStatusCellBackground(colObj.syncStatus)
            : null;
          if (colObj.syncStatus) {
            fontWeights[r][cIdx] = 'bold';
            horizontalAlignments[r][cIdx] = 'center';
          }
        } else if (r === ourDoctorOffset && docWarn.isUnregistered) {
          backgrounds[r][cIdx] = UNREGISTERED_OUR_DOCTOR_WARNING_BG;
        }
        if (r === visitDateOffset || r === patientIdOffset) {
          numberFormats[r][cIdx] = '@';
        }
      }
    });
    snapshot = {
      count: remCount,
      sourceSpanCols: remCount,
      values: values,
      notes: notes,
      backgrounds: backgrounds,
      numberFormats: numberFormats,
      dataValidations: dataValidations,
      fontColors: fontColors,
      fontWeights: fontWeights,
      horizontalAlignments: horizontalAlignments,
      verticalAlignments: verticalAlignments,
    };
  } else {
    snapshot = snapshotOrLegacy || {
      count: 0,
      sourceSpanCols: 0,
      values: [],
      notes: [],
      backgrounds: [],
      numberFormats: [],
      dataValidations: [],
      fontColors: [],
      fontWeights: [],
      horizontalAlignments: [],
      verticalAlignments: [],
    };
  }

  // 1. まずクリア対象全域（C〜L列＋M列以降の使用済み拡張列すべて）を完全白紙化
  const colsToBlank = Math.max(
    numColsToClear || 0,
    snapshot.sourceSpanCols || 0,
    DEFAULT_INPUT_VALIDATION_COLS
  );
  clearInputColumnRangeCompletely(inputSheet, startCol, colsToBlank);

  // 2. 残存列を C列から2D配列バッチで忠実に復元
  const remCount = snapshot.count || 0;
  if (remCount > 0) {
    applyInputColumnValidations(inputSheet, startCol, remCount);

    const targetRange = inputSheet.getRange(statusRow, startCol, totalRows, remCount);
    const needReportOffset = rows.NEED_FIRST_REPORT - statusRow;
    const faxSentOffset = rows.FAX_SENT - statusRow;

    const defaultValidations =
      typeof targetRange.getDataValidations === 'function'
        ? targetRange.getDataValidations()
        : null;
    if (defaultValidations && typeof targetRange.setDataValidations === 'function') {
      const mergedValidations = snapshot.dataValidations.map((rowArr, r) =>
        rowArr.map((rule, c) => {
          if (r === needReportOffset || r === faxSentOffset) {
            return defaultValidations[r][c] || rule || null;
          }
          return rule || defaultValidations[r][c] || null;
        })
      );
      targetRange.setDataValidations(mergedValidations);
    }

    if (typeof targetRange.setNumberFormats === 'function') {
      targetRange.setNumberFormats(snapshot.numberFormats);
    }
    targetRange.setValues(snapshot.values);
    targetRange.setNotes(snapshot.notes);

    if (typeof targetRange.setBackgrounds === 'function') {
      targetRange.setBackgrounds(snapshot.backgrounds);
    }
    if (snapshot.fontColors && typeof targetRange.setFontColors === 'function') {
      targetRange.setFontColors(snapshot.fontColors);
    }
    if (snapshot.fontWeights && typeof targetRange.setFontWeights === 'function') {
      targetRange.setFontWeights(snapshot.fontWeights);
    }
    if (snapshot.horizontalAlignments && typeof targetRange.setHorizontalAlignments === 'function') {
      targetRange.setHorizontalAlignments(snapshot.horizontalAlignments);
    }
    if (snapshot.verticalAlignments && typeof targetRange.setVerticalAlignments === 'function') {
      targetRange.setVerticalAlignments(snapshot.verticalAlignments);
    }
    // GAS Range API に getBorder() は存在しないため、残データ列（4〜20行目）へ標準枠線を明示再適用する
    targetRange.setBorder(true, true, true, true, true, true, '#d9d9d9', SpreadsheetApp.BorderStyle.SOLID);
  }

  // 3. 空いた列のうち標準入力範囲（C〜L列: col 3〜12）は即手入力できるクリーンテンプレートへ整える
  //    ※拡張列（M列以降: col 13〜）は手順1の完全白紙化のまま維持（FALSE残骸・罫線・入力規則ゼロ）
  const standardEndCol = startCol + DEFAULT_INPUT_VALIDATION_COLS - 1; // 12 (L列)
  const emptyStdStartCol = startCol + remCount;
  if (emptyStdStartCol <= standardEndCol) {
    const emptyStdCount = standardEndCol - emptyStdStartCol + 1;
    applyCleanStandardInputColumns(inputSheet, emptyStdStartCol, emptyStdCount);
  }
}

/**
 * 一括実行（executeBatchProcess）で kintone 送信および年度別連携台帳への反映が成功した列（または登録対象外完了列）について、
 * 一部の行だけ入力がある列も含めて残存列を2D配列バッチ処理で C列開始へ左詰め復元し、
 * C〜L列の空き列はクリーンな入力テンプレート維持・M列以降の空き列は完全白紙化する
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet=} inputSheet
 * @param {Array<number>} syncedColNumbers 今回完了した1-based列番号配列
 * @return {{clearedCount: number, clearedColumns: Array<number>, remainingCount: number, pasteRangeCleared: boolean}}
 */
function clearSyncedInputColumnsAfterBatch(inputSheet, syncedColNumbers) {
  const sheet =
    inputSheet ||
    SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SANTE_CONFIG.SHEETS.INPUT);
  if (!sheet) {
    return { clearedCount: 0, clearedColumns: [], remainingCount: 0, pasteRangeCleared: false };
  }

  const pasteRange = sheet.getRange(SANTE_CONFIG.INPUT_LAYOUT.PASTE_RANGE);
  pasteRange.clearContent();

  const uniqueCols = Array.from(
    new Set((syncedColNumbers || []).map((n) => Number(n)).filter((n) => n >= 3))
  );
  if (uniqueCols.length === 0) {
    return { clearedCount: 0, clearedColumns: [], remainingCount: 0, pasteRangeCleared: true };
  }

  const startCol = SANTE_CONFIG.INPUT_LAYOUT.DATA_START_COL;
  const maxCol = Math.max(sheet.getLastColumn(), ...uniqueCols);
  const numColsToClear = maxCol >= startCol ? maxCol - startCol + 1 : 0;

  // 備考のみ・担当医師のみ・メモのみの列も誤消去しないよう4〜20行目全行走査で残存列を抽出
  const keepColNumbers = collectNonEmptyRemainingColumnIndices(sheet, uniqueCols, numColsToClear);
  const snapshot = buildRemainingColumns2DSnapshot(sheet, keepColNumbers, numColsToClear);
  rewriteRemainingInputColumnsLeft(sheet, snapshot, numColsToClear);

  return {
    clearedCount: uniqueCols.length,
    clearedColumns: uniqueCols,
    remainingCount: keepColNumbers.length,
    pasteRangeCleared: true,
  };
}

/**
 * 【要件B-4: 送信完了列のクリア機能】
 * 17行目 `✅ FAX送信完了` がチェックされた列、または
 * 15行目 `📝 第一報作成` が FALSE かつ kintone反映が完了した列（および登録対象外列）を安全にクリアし、
 * 未完了の列（一部行のみ入力・メモあり列を含む）を2D配列バッチ処理で左詰め整理する。
 * 空いたC〜L列は入力テンプレート維持、M列以降は完全白紙化する。
 *
 * @return {{clearedCount: number, remainingCount: number}}
 */
function clearCompletedColumns() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const inputSheet = ss.getSheetByName(SANTE_CONFIG.SHEETS.INPUT);
  if (!inputSheet) return { clearedCount: 0, remainingCount: 0 };

  const startCol = SANTE_CONFIG.INPUT_LAYOUT.DATA_START_COL;
  const lastCol = inputSheet.getLastColumn();
  if (lastCol < startCol) {
    ss.toast('クリア対象の列はありません。', '🧹 列整理', 4);
    return { clearedCount: 0, remainingCount: 0 };
  }

  const columns = readAllInputColumns(inputSheet);
  const clearedColNumbers = [];

  columns.forEach((colData) => {
    const isSynced =
      colData.syncStatus === SANTE_CONFIG.COLUMN_SYNC_STATUS.SYNCED ||
      colData.syncStatus === SANTE_CONFIG.COLUMN_SYNC_STATUS.EXCLUDED_DONE;
    // FAX送信完了チェック済（かつkintone連携済、または登録対象外）または（第一報不要 かつ 完了済）
    const canClear =
      (colData.faxSent && isSynced) ||
      (colData.faxSent && isExcludedNoRegisterPhase(colData.phase)) ||
      (!colData.needFirstReport && isSynced);

    if (canClear) {
      clearedColNumbers.push(colData.colNumber);
    }
  });

  if (clearedColNumbers.length === 0) {
    ss.toast(
      'クリア条件（kintone反映済 かつ FAX送信完了 または 第一報不要）を満たす列がありません。',
      'ℹ️ 列整理',
      6
    );
    return { clearedCount: 0, remainingCount: columns.length };
  }

  const numExistingCols = lastCol - startCol + 1;
  const keepColNumbers = collectNonEmptyRemainingColumnIndices(
    inputSheet,
    clearedColNumbers,
    numExistingCols
  );
  const snapshot = buildRemainingColumns2DSnapshot(inputSheet, keepColNumbers, numExistingCols);
  rewriteRemainingInputColumnsLeft(inputSheet, snapshot, numExistingCols);

  ss.toast(
    `完了済みの ${clearedColNumbers.length}列 をクリアし、未完了 ${keepColNumbers.length}列 を左詰め整理しました。`,
    '🧹 列クリア完了',
    6
  );

  return {
    clearedCount: clearedColNumbers.length,
    remainingCount: keepColNumbers.length,
  };
}

/**
 * メニュー『📌 消込先なしの返書列を処理済クリア』:
 * 4行目が「📌 消込先なし」で始まる列のみを対象に確認ダイアログを表示し、
 * YES の場合のみ2D配列バッチ処理で残りの未処理列（一部行のみ入力・メモあり列を含む）を左詰め整理する
 * （kintone への POST/PUT・台帳追記は一切行わない）。
 *
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet=} ss
 * @return {{cleared: boolean, clearedCount: number, remainingCount: number}}
 */
function clearUnmatchedNoForwardReplyColumns(ss) {
  const spreadsheet = ss || SpreadsheetApp.getActiveSpreadsheet();
  const inputSheet = spreadsheet.getSheetByName(SANTE_CONFIG.SHEETS.INPUT);
  if (!inputSheet) {
    return { cleared: false, clearedCount: 0, remainingCount: 0 };
  }

  const startCol = SANTE_CONFIG.INPUT_LAYOUT.DATA_START_COL;
  const lastCol = inputSheet.getLastColumn();
  if (lastCol < startCol) {
    spreadsheet.toast('消込先なしの返書列（📌 消込先なし）はありません。', '📌 返書列クリア', 5);
    return { cleared: false, clearedCount: 0, remainingCount: 0 };
  }

  const columns = readAllInputColumns(inputSheet);
  const targetColNumbers = [];

  columns.forEach((colData) => {
    if (String(colData.syncStatus || '').trim().startsWith('📌 消込先なし')) {
      targetColNumbers.push(colData.colNumber);
    }
  });

  if (targetColNumbers.length === 0) {
    spreadsheet.toast('消込先なしの返書列（📌 消込先なし）はありません。', '📌 返書列クリア', 5);
    return { cleared: false, clearedCount: 0, remainingCount: columns.length };
  }

  const numExistingCols = lastCol - startCol + 1;
  const keepColNumbers = collectNonEmptyRemainingColumnIndices(
    inputSheet,
    targetColNumbers,
    numExistingCols
  );

  if (typeof SpreadsheetApp !== 'undefined' && SpreadsheetApp.getUi) {
    const ui = SpreadsheetApp.getUi();
    const promptText = [
      `4行目が「📌 消込先なし」となっている返書列 ${targetColNumbers.length}列 をシートからクリアしますか？`,
      `（残りの未処理列 ${keepColNumbers.length}列 はそのまま左詰め整理されます）`,
      '（※kintone への登録・更新および年度別連携台帳への追記は一切行いません）',
    ].join('\n');
    const response = ui.alert(
      '📌 消込先なし返書列のクリア確認',
      promptText,
      ui.ButtonSet.YES_NO
    );
    if (response !== ui.Button.YES) {
      spreadsheet.toast('消込先なし返書列のクリアをキャンセルしました。', 'ℹ️ キャンセル', 5);
      return { cleared: false, clearedCount: 0, remainingCount: columns.length };
    }
  }

  const snapshot = buildRemainingColumns2DSnapshot(inputSheet, keepColNumbers, numExistingCols);
  rewriteRemainingInputColumnsLeft(inputSheet, snapshot, numExistingCols);

  spreadsheet.toast(
    `消込先なしの返書列 ${targetColNumbers.length}列 をクリアし、残り ${keepColNumbers.length}列 を左詰め整理しました。`,
    '📌 クリア完了',
    6
  );

  return {
    cleared: true,
    clearedCount: targetColNumbers.length,
    remainingCount: keepColNumbers.length,
  };
}

/**
 * 入力シートの標準入力規則適用列数（C列〜L列の10列）
 */
const DEFAULT_INPUT_VALIDATION_COLS = 10;

/**
 * 【タスク2: 入力シートの手動フルリセット】
 * メニュー『🔄 入力シートの全リセット（未処理列も消去）』
 * 実行前に YES_NO 確認ダイアログ（残っているデータ列・未処理列の件数を表示）を出し、
 * YES のときのみ C2:C3 および全データ列を消去したうえで2ゾーン整理する：
 * - 標準入力範囲（C〜L列）: プルダウン（8/9/13/14/20行目）＋実チェックボックス（15・17行目 false）＋標準枠線を維持
 * - 拡張列（M列以降）: 値・FALSE・背景色・罫線・入力規則・Note を完全白紙化
 * （kintone および年度別連携台帳には一切触れない）
 *
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet=} ss
 * @return {{
 *   reset: boolean,
 *   clearedColumnCount: number,
 *   unprocessedColumnCount: number,
 *   validatedColumnCount: number
 * }}
 */
function resetInputSheetAllColumns(ss) {
  const spreadsheet = ss || SpreadsheetApp.getActiveSpreadsheet();
  const inputSheet = spreadsheet.getSheetByName(SANTE_CONFIG.SHEETS.INPUT);
  if (!inputSheet) {
    return {
      reset: false,
      clearedColumnCount: 0,
      unprocessedColumnCount: 0,
      validatedColumnCount: 0,
    };
  }

  const startCol = SANTE_CONFIG.INPUT_LAYOUT.DATA_START_COL; // 3 (C列)
  const lastCol = inputSheet.getLastColumn();
  const existingCols = lastCol >= startCol ? lastCol - startCol + 1 : 0;
  const statusRow = SANTE_CONFIG.INPUT_LAYOUT.STATUS_ROW;
  const rowEnd = SANTE_CONFIG.INPUT_LAYOUT.ROW_END;
  const totalRows = rowEnd - statusRow + 1; // 4〜20行目 (17行)

  const activeColNumbers = collectNonEmptyRemainingColumnIndices(inputSheet, [], existingCols);
  const totalDataColCount = activeColNumbers.length;
  let unprocessedColCount = 0;

  if (totalDataColCount > 0) {
    const spanCols = Math.max(existingCols, Math.max(...activeColNumbers) - startCol + 1);
    const statusRowVals = inputSheet.getRange(statusRow, startCol, 1, spanCols).getValues()[0];
    activeColNumbers.forEach((colNum) => {
      const st = String(statusRowVals[colNum - startCol] || '').trim();
      const isDone =
        st === SANTE_CONFIG.COLUMN_SYNC_STATUS.SYNCED ||
        st === SANTE_CONFIG.COLUMN_SYNC_STATUS.EXCLUDED_DONE;
      if (!isDone) {
        unprocessedColCount++;
      }
    });
  }

  if (typeof SpreadsheetApp !== 'undefined' && SpreadsheetApp.getUi) {
    const ui = SpreadsheetApp.getUi();
    const promptText = [
      `シート「${SANTE_CONFIG.SHEETS.INPUT}」を全リセットしますか？`,
      `現在シートに残っているデータ列: ${totalDataColCount}列（うち未処理・保留列: ${unprocessedColCount}列）がすべて消去されます。`,
      '（※リセットは取り消せません。Apps Scriptの版管理ではシート上のデータは戻らないため、必要な場合は実行前にシートタブのコピー等で控えを取ってください）',
    ].join('\n');
    const response = ui.alert(
      '🔄 入力シートの全リセット確認',
      promptText,
      ui.ButtonSet.YES_NO
    );
    if (response !== ui.Button.YES) {
      spreadsheet.toast('入力シートの全リセットをキャンセルしました。', 'ℹ️ キャンセル', 5);
      return {
        reset: false,
        clearedColumnCount: 0,
        unprocessedColumnCount: unprocessedColCount,
        validatedColumnCount: 0,
      };
    }
  }

  // 1. C2:C3 をクリア
  const pasteRange = inputSheet.getRange(SANTE_CONFIG.INPUT_LAYOUT.PASTE_RANGE);
  pasteRange.clearContent();
  pasteRange.clearNote();

  // 2. C列以降の全使用範囲（C〜L列＋M列以降の拡張列）をまず完全白紙化
  const maxActiveCol = totalDataColCount > 0 ? Math.max(...activeColNumbers) : startCol - 1;
  const colsToReset = Math.max(
    existingCols,
    maxActiveCol >= startCol ? maxActiveCol - startCol + 1 : 0,
    DEFAULT_INPUT_VALIDATION_COLS
  );
  clearInputColumnRangeCompletely(inputSheet, startCol, colsToReset);

  // 3. 標準入力範囲（C〜L列の10列）のみ即手入力できるクリーンテンプレート（プルダウン＋実チェックボックスfalse）を再設定
  //    ※拡張列（M列以降）は手順2の完全白紙化のまま維持
  const validatedCols = applyCleanStandardInputColumns(
    inputSheet,
    startCol,
    DEFAULT_INPUT_VALIDATION_COLS
  );

  spreadsheet.toast(
    `入力シートを全リセットしました（消去データ列: ${totalDataColCount}列 / うち未処理列: ${unprocessedColCount}列）。`,
    '🔄 全リセット完了',
    6
  );

  return {
    reset: true,
    clearedColumnCount: totalDataColCount,
    unprocessedColumnCount: unprocessedColCount,
    validatedColumnCount: validatedCols,
  };
}

/**
 * 3タブ構成（①紹介・逆紹介入力、②当年度_連携台帳、③施設マスター）を初期構築・フォーマット整備する
 */
function setupAllSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  // 1. タブ①: 紹介・逆紹介入力
  let inputSheet = ss.getSheetByName(SANTE_CONFIG.SHEETS.INPUT);
  if (!inputSheet) {
    inputSheet = ss.insertSheet(SANTE_CONFIG.SHEETS.INPUT, 0);
  }

  // B2:B3 ラベルと C2:C3 JSONペースト領域の設定
  inputSheet.getRange('B2').setValue('📥 Gemini JSON貼付セル').setFontWeight('bold');
  inputSheet.getRange('B3').setValue('（C2に貼付で自動展開）').setFontColor('#666666').setFontSize(9);

  const pasteRange = inputSheet.getRange(SANTE_CONFIG.INPUT_LAYOUT.PASTE_RANGE);
  pasteRange
    .setBackground('#e8f0fe')
    .setBorder(true, true, true, true, false, false, '#1a73e8', SpreadsheetApp.BorderStyle.SOLID_MEDIUM);

  // B4: ステータスラベル
  inputSheet
    .getRange(SANTE_CONFIG.INPUT_LAYOUT.STATUS_ROW, SANTE_CONFIG.INPUT_LAYOUT.LABEL_COL)
    .setValue('🔄 連携ステータス')
    .setBackground('#1f4e78')
    .setFontColor('#ffffff')
    .setFontWeight('bold');

  // B5:B19 項目ラベルの設定
  const labels = SANTE_CONFIG.INPUT_LAYOUT.LABELS.map((l) => [l]);
  const labelRange = inputSheet.getRange(
    SANTE_CONFIG.INPUT_LAYOUT.ROW_START,
    SANTE_CONFIG.INPUT_LAYOUT.LABEL_COL,
    labels.length,
    1
  );
  labelRange
    .setValues(labels)
    .setBackground('#d9e1f2')
    .setFontWeight('bold')
    .setBorder(true, true, true, true, true, true, '#8ea9db', SpreadsheetApp.BorderStyle.SOLID);

  inputSheet.setColumnWidth(1, 25);  // A列（余白）
  inputSheet.setColumnWidth(2, 210); // B列（項目ラベル）
  inputSheet.setFrozenColumns(2);    // A〜B列（項目ラベル列）を固定
  inputSheet.setFrozenRows(4);       // 1〜4行目（JSON貼付枠 C2:C3 ＆ ステータス行）を上部に常時固定

  // 既存列の値・Note・チェック状態は消さずに、C列〜使用済み最終列（または予備を含む標準10列）の8行目プルダウン等を6択へ更新
  const startCol = SANTE_CONFIG.INPUT_LAYOUT.DATA_START_COL;
  const lastCol = inputSheet.getLastColumn();
  const existingCols = lastCol >= startCol ? lastCol - startCol + 1 : 0;
  const colsToValidate = Math.max(existingCols, DEFAULT_INPUT_VALIDATION_COLS);
  applyInputColumnValidations(inputSheet, startCol, colsToValidate);

  // 2. タブ②: 当年度_連携台帳（例: 2026年度_連携台帳）の生成・UI固定・条件付き書式適用
  const currentFy = getFiscalYear();
  getOrCreateLedgerSheet(currentFy, ss, true);
  const prevLedger = ss.getSheetByName(getLedgerSheetName(currentFy - 1));
  if (prevLedger) {
    applyLedgerSheetFormatting(prevLedger);
  }

  // 3. タブ③: 施設マスター
  let masterSheet = ss.getSheetByName(SANTE_CONFIG.SHEETS.FACILITY_MASTER);
  if (!masterSheet) {
    masterSheet = ss.insertSheet(SANTE_CONFIG.SHEETS.FACILITY_MASTER);
    const masterHeaders = SANTE_CONFIG.FACILITY_MASTER_COLUMNS.HEADERS;
    const headerRange = masterSheet.getRange(1, 1, 1, masterHeaders.length);
    headerRange
      .setValues([masterHeaders])
      .setBackground('#274e13')
      .setFontColor('#ffffff')
      .setFontWeight('bold')
      .setHorizontalAlignment('center');
    masterSheet.setFrozenRows(1);
  }

  // 4. タブ④: 📋 未返書・FAX未送信一覧 ダッシュボード
  setupUnrepliedDashboardSheet(ss);

  ss.toast(
    '全タブ（紹介・逆紹介入力 / 年度別連携台帳 / 施設マスター / 未返書・FAX未送信一覧）の整備が完了しました。',
    '📋 初期構築完了',
    6
  );
}

/**
 * メニュー「⚙️ 初期設定・メンテナンス > ↕️ 連携台帳を受診日昇順に並び替え」用関数
 * 現在年度の連携台帳シートのデータ行を C列（受診日）昇順 → A列（kintoneレコードID）昇順で並び替える
 *
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet=} ss
 * @return {boolean}
 */
function sortCurrentLedgerSheetManual(ss) {
  const spreadsheet = ss || SpreadsheetApp.getActiveSpreadsheet();
  const ledgerSheetName = getLedgerSheetName();
  const ledgerSheet = spreadsheet.getSheetByName(ledgerSheetName);
  if (!ledgerSheet) {
    spreadsheet.toast(
      `現在年度の連携台帳シート「${ledgerSheetName}」が見つかりません。`,
      '⚠️ 並び替え不可',
      6
    );
    return false;
  }

  const sorted = sortLedgerSheetByVisitDate(ledgerSheet);
  if (sorted) {
    spreadsheet.toast(
      `「${ledgerSheetName}」を受診日昇順（同日はkintoneレコードID昇順）に並び替えました。`,
      '↕️ 台帳並び替え完了',
      6
    );
  } else {
    spreadsheet.toast(
      `「${ledgerSheetName}」のデータ行が2件未満のため並び替えをスキップしました。`,
      'ℹ️ 台帳並び替え',
      5
    );
  }
  return sorted;
}

/**
 * メニュー用: 第一報テンプレートGoogleドキュメントを自動作成しURLを通知する
 */
function handleCreateDefaultTemplateMenu() {
  const res = createDefaultReportTemplateDoc();
  SpreadsheetApp.getActiveSpreadsheet().toast(
    `テンプレートを作成しました: ${res.docUrl}`,
    '📄 第一報テンプレート作成完了',
    8
  );
}

/**
 * メニュー用: Slack Webhookの疎通テストを実行する
 */
function testSlackWebhookConnection() {
  const ok = sendSlackNotification(
    'Slack連携 疎通テスト',
    'SANTE-BRIDGE (サンテ溝上病院 地域連携システム) からのWebhook通知テストが正常に完了しました。',
    'SUCCESS',
    {
      実行者: Session.getActiveUser().getEmail() || '地域連携室スタッフ',
      対象年度台帳: getLedgerSheetName(),
    }
  );
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (ok) {
    ss.toast('Slackチャンネルへテスト通知を送信しました。', '🔔 Slackテスト成功', 5);
  } else {
    ss.toast(
      'Slack通知に失敗しました。スクリプトプロパティ「SLACK_WEBHOOK_URL」を確認してください。',
      '⚠️ Slackテスト未送信',
      8
    );
  }
}

const FACILITY_MASTER_SYNC_TRIGGER_HANDLER = 'runScheduledFacilityMasterSync';

/**
 * 定期実行トリガーから呼び出される施設マスター自動同期エントリポイント（毎週月曜 3:00）
 */
function runScheduledFacilityMasterSync() {
  if (typeof ensureDashboardMatchesCurrentFiscalYear === 'function') {
    ensureDashboardMatchesCurrentFiscalYear(SpreadsheetApp.getActiveSpreadsheet());
  }
  return syncFacilityMasterFromKintone({ isManual: false });
}

/**
 * スクリプトプロパティの値がテンプレート初期値（your-subdomain.cybozu.com）かを厳密判定する
 * 正当なドメイン・ID・トークン等への誤検知を防ぐため、初期化処理が入れる仮値との完全一致のみを対象とする
 * ※値自体は一切ログ・診断出力へ出さない
 * @param {string} rawVal
 * @return {boolean}
 */
function isPlaceholderSecretValue(rawVal) {
  return String(rawVal || '').trim().toLowerCase() === 'your-subdomain.cybozu.com';
}

/**
 * メニュー「⚙️ 初期設定・メンテナンス > 🩺 システム稼働ヘルスチェック」
 * 秘匿値（APIトークン・Webhook URL・ドメイン・フォルダID等）および患者PHIを一切出力せず、
 * 1. 必須スクリプトプロパティの設定有無（テンプレート仮値 your-subdomain.cybozu.com 完全一致検知含む）
 * 2. 定期トリガー登録件数（runScheduledFacilityMasterSync: ちょうど1件 / runScheduledUnrepliedReminder: ちょうど2件・重複警告あり）
 *    ※GAS Trigger API 仕様上、登録済トリガーの曜日自体は取得不可のため件数整合のみを判定
 * 3. 必須シートの存在・ヘッダー列数整合・ダッシュボード基準年度整合
 * を診断してダイアログ表示し、構造化診断結果オブジェクトを返却する。
 *
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet=} ss
 * @param {Date=} baseDate テスト用基準日
 * @return {{
 *   ok: boolean,
 *   fiscalYear: number,
 *   properties: Array<{key: string, configured: boolean, isPlaceholder: boolean, required: boolean, hasDefault: boolean, status: string}>,
 *   triggers: {
 *     facilityMasterSync: {registered: boolean, count: number, status: string},
 *     unrepliedReminder: {registered: boolean, count: number, status: string}
 *   },
 *   sheets: {
 *     input: {name: string, exists: boolean, row5LabelMatched: boolean, row20LabelMatched: boolean, status: string},
 *     currentLedger: {name: string, exists: boolean, expectedHeaders: number, actualHeaders: number, headerMatched: boolean, status: string},
 *     prevLedger: {name: string, exists: boolean, status: string},
 *     facilityMaster: {name: string, exists: boolean, expectedHeaders: number, actualHeaders: number, headerMatched: boolean, status: string},
 *     dashboard: {name: string, exists: boolean, fiscalYearMatched: boolean, status: string}
 *   },
 *   reportText: string
 * }}
 */
function runSystemHealthCheck(ss, baseDate) {
  const spreadsheet = ss || SpreadsheetApp.getActiveSpreadsheet();
  const refDate = baseDate || new Date();
  const currentFy = getFiscalYear(refDate);

  // 1. スクリプトプロパティの設定有無・仮値チェックのみを判定（値は絶対に読取出力しない）
  const props = PropertiesService.getScriptProperties();
  const propKeysObj = SANTE_CONFIG.PROPERTY_KEYS;
  const defaultBackedKeys = new Set([
    propKeysObj.KINTONE_APP_ID,
    propKeysObj.KINTONE_MASTER_APP_ID,
  ]);
  const properties = Object.keys(propKeysObj).map((k) => {
    const keyName = propKeysObj[k];
    const rawVal = String(props.getProperty(keyName) || '').trim();
    const isSet = rawVal !== '';
    const isPlaceholder = isSet && isPlaceholderSecretValue(rawVal);
    const hasDefault = defaultBackedKeys.has(keyName);
    let status;
    if (!isSet) {
      status = hasDefault ? '未設定（既定値使用）' : '未設定';
    } else if (isPlaceholder) {
      status = '未設定（仮値）';
    } else {
      status = '設定済';
    }
    return {
      key: keyName,
      configured: isSet && !isPlaceholder,
      isPlaceholder: isPlaceholder,
      required: !hasDefault,
      hasDefault: hasDefault,
      status: status,
    };
  });

  // 2. 定期トリガー登録件数（重複登録も警告検知。曜日自体はGAS仕様上取得不可）
  let triggerHandlers = [];
  try {
    if (typeof ScriptApp !== 'undefined' && ScriptApp.getProjectTriggers) {
      triggerHandlers = ScriptApp.getProjectTriggers().map((t) => t.getHandlerFunction());
    }
  } catch (err) {
    triggerHandlers = [];
  }
  const masterSyncCount = triggerHandlers.filter(
    (h) => h === FACILITY_MASTER_SYNC_TRIGGER_HANDLER
  ).length;
  const reminderCount = triggerHandlers.filter(
    (h) => h === 'runScheduledUnrepliedReminder'
  ).length;

  const hasMasterSyncTriggerOk = masterSyncCount === 1;
  let masterSyncTriggerStatus;
  if (masterSyncCount === 0) {
    masterSyncTriggerStatus = '未登録';
  } else if (masterSyncCount === 1) {
    masterSyncTriggerStatus = '登録済（1件）';
  } else {
    masterSyncTriggerStatus = `要確認（重複の可能性・${masterSyncCount}件）`;
  }

  const hasReminderTriggersOk = reminderCount === 2;
  let reminderTriggerStatus;
  if (reminderCount === 0) {
    reminderTriggerStatus = '未登録';
  } else if (reminderCount === 1) {
    reminderTriggerStatus = '要確認（1件のみ・2本不足）';
  } else if (reminderCount === 2) {
    reminderTriggerStatus = '登録済（2件 ※曜日はGAS仕様上取得不可のためトリガー画面で月・木を確認）';
  } else {
    reminderTriggerStatus = `要確認（重複の可能性・${reminderCount}件）`;
  }

  const triggers = {
    facilityMasterSync: {
      registered: hasMasterSyncTriggerOk,
      count: masterSyncCount,
      status: masterSyncTriggerStatus,
    },
    unrepliedReminder: {
      registered: hasReminderTriggersOk,
      count: reminderCount,
      status: reminderTriggerStatus,
    },
  };

  // 3. 必須シートの存在・ヘッダー列数整合・ダッシュボード基準年度整合（患者データ行は一切読み取らない）
  const countNonEmptyRow1Headers = (sheet, minColsToCheck) => {
    if (!sheet) return 0;
    const maxCols =
      typeof sheet.getMaxColumns === 'function' ? sheet.getMaxColumns() : minColsToCheck;
    const scanCols = Math.min(Math.max(sheet.getLastColumn(), minColsToCheck), maxCols);
    if (scanCols <= 0) return 0;
    const row1 = sheet.getRange(1, 1, 1, scanCols).getValues()[0];
    return row1.filter((v) => String(v !== undefined && v !== null ? v : '').trim() !== '').length;
  };

  const inputName = SANTE_CONFIG.SHEETS.INPUT;
  const inputSheet = spreadsheet ? spreadsheet.getSheetByName(inputName) : null;
  const expectedRow5Label = SANTE_CONFIG.INPUT_ROW_LABELS[0];
  const expectedRow20Label = SANTE_CONFIG.INPUT_ROW_LABELS[SANTE_CONFIG.INPUT_ROW_LABELS.length - 1];
  const row5LabelMatched = Boolean(
    inputSheet && String(inputSheet.getRange(5, 2).getValue() || '').trim() === expectedRow5Label
  );
  const row20LabelMatched = Boolean(
    inputSheet && String(inputSheet.getRange(20, 2).getValue() || '').trim() === expectedRow20Label
  );
  const inputOk = Boolean(inputSheet && row5LabelMatched && row20LabelMatched);

  const currentLedgerName = getLedgerSheetName(currentFy);
  const currentLedgerSheet = spreadsheet ? spreadsheet.getSheetByName(currentLedgerName) : null;
  const expectedLedgerHeaders = SANTE_CONFIG.LEDGER_COLUMNS.HEADERS.length;
  const actualLedgerHeaders = countNonEmptyRow1Headers(currentLedgerSheet, expectedLedgerHeaders);
  const currentLedgerHeaderMatched = Boolean(
    currentLedgerSheet && actualLedgerHeaders === expectedLedgerHeaders
  );

  const prevLedgerName = getLedgerSheetName(currentFy - 1);
  const prevLedgerSheet = spreadsheet ? spreadsheet.getSheetByName(prevLedgerName) : null;

  const masterName = SANTE_CONFIG.SHEETS.FACILITY_MASTER;
  const masterSheet = spreadsheet ? spreadsheet.getSheetByName(masterName) : null;
  const expectedMasterHeaders = SANTE_CONFIG.FACILITY_MASTER_COLUMNS.HEADERS.length;
  const actualMasterHeaders = countNonEmptyRow1Headers(masterSheet, expectedMasterHeaders);
  const masterHeaderMatched = Boolean(
    masterSheet && actualMasterHeaders >= expectedMasterHeaders
  );

  const dashboardName =
    (SANTE_CONFIG.SHEETS && SANTE_CONFIG.SHEETS.UNREPLIED_DASHBOARD) ||
    '📋 未返書・FAX未送信一覧';
  const dashboardSheet = spreadsheet ? spreadsheet.getSheetByName(dashboardName) : null;
  const expectedDashMeta =
    typeof buildDashboardFiscalMetaText === 'function'
      ? buildDashboardFiscalMetaText(
          currentFy,
          currentLedgerName,
          prevLedgerName,
          Boolean(prevLedgerSheet)
        )
      : `基準年度: ${currentFy}年度`;
  const actualDashMeta = dashboardSheet
    ? String(dashboardSheet.getRange(9, 3).getValue() || '').trim()
    : '';
  const dashboardFiscalMatched = Boolean(dashboardSheet && actualDashMeta === expectedDashMeta);

  const sheets = {
    input: {
      name: inputName,
      exists: Boolean(inputSheet),
      row5LabelMatched: row5LabelMatched,
      row20LabelMatched: row20LabelMatched,
      status: !inputSheet ? '未作成' : inputOk ? '一致' : '不一致',
    },
    currentLedger: {
      name: currentLedgerName,
      exists: Boolean(currentLedgerSheet),
      expectedHeaders: expectedLedgerHeaders,
      actualHeaders: actualLedgerHeaders,
      headerMatched: currentLedgerHeaderMatched,
      status: !currentLedgerSheet
        ? '未作成'
        : currentLedgerHeaderMatched
          ? '一致'
          : '不一致',
    },
    prevLedger: {
      name: prevLedgerName,
      exists: Boolean(prevLedgerSheet),
      status: prevLedgerSheet ? '存在' : '未作成（任意）',
    },
    facilityMaster: {
      name: masterName,
      exists: Boolean(masterSheet),
      expectedHeaders: expectedMasterHeaders,
      actualHeaders: actualMasterHeaders,
      headerMatched: masterHeaderMatched,
      status: !masterSheet ? '未作成' : masterHeaderMatched ? '一致' : '不一致',
    },
    dashboard: {
      name: dashboardName,
      exists: Boolean(dashboardSheet),
      fiscalYearMatched: dashboardFiscalMatched,
      status: !dashboardSheet
        ? '未作成'
        : dashboardFiscalMatched
          ? '一致'
          : '不一致',
    },
  };

  const allRequiredPropsOk = properties.every((p) =>
    p.required ? p.configured : !p.isPlaceholder
  );
  const allTriggersOk = hasMasterSyncTriggerOk && hasReminderTriggersOk;
  const allSheetsOk =
    inputOk && currentLedgerHeaderMatched && masterHeaderMatched && dashboardFiscalMatched;
  const ok = allRequiredPropsOk && allTriggersOk && allSheetsOk;

  const lines = [
    `【総合判定】${ok ? '✅ 正常（全項目クリア）' : '⚠ 要確認項目あり'}（対象会計年度: ${currentFy}年度）`,
    '',
    '■ 1. スクリプトプロパティ設定有無（秘匿値は非表示・初期仮値検知あり）',
    ...properties.map((p) => `  ・${p.key}: ${p.status}`),
    '',
    '■ 2. 定期トリガー登録件数（曜日はGAS仕様上取得不可のため件数のみ判定）',
    `  ・施設マスター自動同期 (${FACILITY_MASTER_SYNC_TRIGGER_HANDLER}): ${triggers.facilityMasterSync.status}`,
    `  ・未返書定期リマインド (runScheduledUnrepliedReminder): ${triggers.unrepliedReminder.status}`,
    '',
    '■ 3. 必須シート・ヘッダー列数・ダッシュボード年度整合',
    `  ・${inputName}: ${sheets.input.exists ? '存在' : '未作成'} / 5・20行目ラベル ${sheets.input.status}`,
    `  ・${currentLedgerName}: ${sheets.currentLedger.exists ? '存在' : '未作成'} / ヘッダー列数 ${actualLedgerHeaders}/${expectedLedgerHeaders} (${sheets.currentLedger.status})`,
    `  ・${prevLedgerName}: ${sheets.prevLedger.status}`,
    `  ・${masterName}: ${sheets.facilityMaster.exists ? '存在' : '未作成'} / ヘッダー列数 ${actualMasterHeaders}/${expectedMasterHeaders} (${sheets.facilityMaster.status})`,
    `  ・${dashboardName}: ${sheets.dashboard.exists ? '存在' : '未作成'} / 基準年度整合 ${sheets.dashboard.status}`,
  ];
  const reportText = lines.join('\n');

  try {
    if (typeof SpreadsheetApp !== 'undefined' && SpreadsheetApp.getUi) {
      const ui = SpreadsheetApp.getUi();
      ui.alert('🩺 SANTE-BRIDGE システム稼働ヘルスチェック', reportText, ui.ButtonSet.OK);
    }
  } catch (uiErr) {
    // 非UIコンテキスト（トリガー実行・テスト等）ではダイアログ表示をスキップ
  }

  return {
    ok: ok,
    fiscalYear: currentFy,
    properties: properties,
    triggers: triggers,
    sheets: sheets,
    reportText: reportText,
  };
}

/**
 * メニュー「⚙️ 初期設定・メンテナンス > 🔄 施設マスターをkintoneから今すぐ同期」用関数
 */
function syncFacilityMasterFromKintoneManual() {
  return syncFacilityMasterFromKintone({ isManual: true });
}

/**
 * メニュー「⚙️ 初期設定・メンテナンス > ⏰ 施設マスター自動同期トリガー設定（毎週月曜 3:00）」用関数
 * 既存の同名トリガーを整理した上で、毎週月曜午前3時台の定期実行トリガーを登録する
 */
function setupFacilityMasterSyncTrigger() {
  const existingTriggers = ScriptApp.getProjectTriggers();
  existingTriggers.forEach((trigger) => {
    if (trigger.getHandlerFunction() === FACILITY_MASTER_SYNC_TRIGGER_HANDLER) {
      ScriptApp.deleteTrigger(trigger);
    }
  });

  ScriptApp.newTrigger(FACILITY_MASTER_SYNC_TRIGGER_HANDLER)
    .timeBased()
    .everyWeeks(1)
    .onWeekDay(ScriptApp.WeekDay.MONDAY)
    .atHour(3)
    .create();

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (ss) {
    ss.toast(
      '毎週月曜 3:00 に kintone（施設マスター）から自動同期する定期トリガーを設定しました。',
      '⏰ 定期トリガー登録完了',
      6
    );
  }
}
