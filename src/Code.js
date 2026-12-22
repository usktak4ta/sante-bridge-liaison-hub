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
