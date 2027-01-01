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

  const ledgerSyncSubMenu = ui
    .createMenu('🔄 台帳→kintone同期')
    .addItem('🔍 kintone項目定義チェック（読み取り専用）', 'checkKintoneFormFieldsManual')
    .addItem('👀 台帳→kintone差分プレビュー（書き込みなし）', 'previewLedgerSyncManual')
    .addItem('📌 同期の基準を作成（一致した行のみ）', 'createLedgerSyncBaselineManual')
    .addItem('🔄 台帳の修正をkintoneへ同期（担当医・返書ステータス・備考）', 'runLedgerSyncManual')
    .addItem('🌙 夜間自動同期をON（毎日1時台）', 'enableLedgerSyncNightlyTriggerMenu')
    .addItem('🌙 夜間自動同期をOFF', 'disableLedgerSyncNightlyTriggerMenu');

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
    .addItem('📖 使い方マニュアルを作成・表示', 'openOrCreateManualSheetMenu')
    .addItem('📖 使い方マニュアルを最新版で再作成', 'recreateManualSheetMenu')
    .addSubMenu(ledgerSyncSubMenu)
    .addSubMenu(migrationSubMenu);

  ui.createMenu('🏥 SANTE-BRIDGE 連携メニュー')
    .addItem('🚀 一括実行（第一報生成・kintone連携・台帳反映）', 'executeBatchProcess')
    .addItem('🔍 全列の5重ロック再照合', 'reRunFiveLockMatchingForAllColumns')
    .addItem('🧹 送信完了・処理済列のクリア整理', 'clearCompletedColumns')
    .addSeparator()
    .addItem('📥 大量JSONを読み込む（月次チェック・100件超対応）', 'loadBulkJsonFromSheet')
    .addItem('🧹 重複・既消込済・対象外を一括除外（漏れ分のみ残す）', 'excludeMonthlyNonMissingColumns')
    .addItem('🔓 選択列の重複ガードを解除（登録許可）', 'unlockDuplicateGuardForSelectedColumns')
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
    const safeMsg = err && err.message ? String(err.message) : 'JSON解析に失敗しました。';
    Logger.log(`JSON展開エラー: ${safeMsg}`);
    notifySlackError(
      'C2セル JSON貼付・横展開エラー',
      safeMsg,
      {
        sheetName: SANTE_CONFIG.SHEETS.INPUT,
        pasteRange: SANTE_CONFIG.INPUT_LAYOUT.PASTE_RANGE,
      },
      { includeStack: false }
    );
    SpreadsheetApp.getActiveSpreadsheet().toast(
      `JSON解析エラー: ${safeMsg}（件数が多い場合や複数出力の貼り付けには、「${SANTE_CONFIG.SHEETS.BULK_JSON_INPUT}」シートとメニュー「📥 大量JSONを読み込む（月次チェック・100件超対応）」をご利用ください）`,
      '🚨 SANTE-BRIDGE エラー',
      12
    );
  }
}

/**
 * 連続した複数JSONテキスト（複数回の ```json [...] ``` / [...] / {...} の連結）から、
 * 文字列 "..." とエスケープ \" を厳密に判別しながら、文字列外側の [ ] / { } の対応を数えて
 * トップレベルのJSONブロックを1つずつ切り出す。
 * ※正規表現で角括弧を分割しないため、備考内の「[ID要確認]」等では絶対に切断されない。
 * ※エラーメッセージにはJSON中身や患者情報を一切含めない。
 *
 * @param {string} rawText
 * @return {Array<{index: number, text: string}>}
 */
function extractJsonBlocksFromText(rawText) {
  const text = String(rawText || '').trim();
  if (!text) {
    throw new Error('JSONテキストが空です。入力シートには展開していません。');
  }

  const blocks = [];
  const bracketStack = [];
  let inString = false;
  let escaped = false;
  let blockStart = -1;

  for (let i = 0; i < text.length; i++) {
    const ch = text[i];

    if (bracketStack.length === 0) {
      // ブロック外: 空白とMarkdownコードフェンス（``` / ```json）のみ許可
      if (/\s/.test(ch)) {
        continue;
      }
      if (text.startsWith('```', i)) {
        i += 2;
        // 直後に "json"（大文字小文字不問）が続き、その次が終端・空白・括弧開始のときのみ言語タグとして読み飛ばす
        if (text.slice(i + 1, i + 5).toLowerCase() === 'json') {
          const afterTag = text[i + 5];
          if (
            afterTag === undefined ||
            /\s/.test(afterTag) ||
            afterTag === '[' ||
            afterTag === '{'
          ) {
            i += 4;
          }
        }
        continue;
      }
      if (ch === '[' || ch === '{') {
        blockStart = i;
        bracketStack.push(ch);
        continue;
      }
      if (ch === ']' || ch === '}') {
        throw new Error(
          `${blocks.length + 1}番目のJSONブロックを読み取れませんでした（余分な閉じ括弧があります）。入力シートには展開していません。`
        );
      }
      throw new Error(
        `${blocks.length + 1}番目のJSONブロックを読み取れませんでした（JSONブロックの外側に読み取れない内容があります）。入力シートには展開していません。`
      );
    }

    // ブロック内: 文字列リテラル内側・エスケープ・括弧対応を文字単位で追跡
    if (inString) {
      if (escaped) {
        escaped = false;
      } else if (ch === '\\') {
        escaped = true;
      } else if (ch === '"') {
        inString = false;
      }
      continue;
    }

    if (ch === '"') {
      inString = true;
    } else if (ch === '[' || ch === '{') {
      bracketStack.push(ch);
    } else if (ch === ']' || ch === '}') {
      const expectedOpen = ch === ']' ? '[' : '{';
      const top = bracketStack[bracketStack.length - 1];
      if (top !== expectedOpen) {
        throw new Error(
          `${blocks.length + 1}番目のJSONブロックを読み取れませんでした（括弧の対応が不正です）。入力シートには展開していません。`
        );
      }
      bracketStack.pop();
      if (bracketStack.length === 0) {
        blocks.push({
          index: blocks.length + 1,
          text: text.slice(blockStart, i + 1),
        });
        blockStart = -1;
      }
    }
  }

  if (inString || bracketStack.length > 0) {
    throw new Error(
      `${blocks.length + 1}番目のJSONブロックが途中で切れています（閉じ括弧または引用符が不足しています）。入力シートには展開していません。`
    );
  }

  if (blocks.length === 0) {
    throw new Error('有効なJSONブロックが見つかりませんでした。入力シートには展開していません。');
  }

  return blocks;
}

/**
 * Gemini (Gem) が出力した単一または複数連結のJSON文字列を安全にパースし、1つの患者データ配列として返す。
 * - 複数ブロックの連続貼付（```json [...] ``` や [...] の連結）に対応
 * - 単一オブジェクトや records / patients / data / items / referrals ラッパー形式も従来どおり対応
 * - 1ブロックでも解析不能な場合は何番目のブロックかを通知して例外送出（JSON中身・PHIは一切出力しない）
 *
 * @param {string} rawText
 * @return {Array<Object>}
 */
function parseGeminiJsonInput(rawText) {
  const blocks = extractJsonBlocksFromText(rawText);
  const candidateKeys = ['records', 'patients', 'data', 'items', 'referrals'];
  const allRecords = [];

  for (let bIdx = 0; bIdx < blocks.length; bIdx++) {
    const block = blocks[bIdx];
    let parsed;
    try {
      parsed = JSON.parse(block.text);
    } catch (_) {
      throw new Error(
        `${block.index}番目のJSONブロックを解析できませんでした（JSON構文エラー）。入力シートには展開していません。`
      );
    }

    if (Array.isArray(parsed)) {
      for (let j = 0; j < parsed.length; j++) {
        if (!parsed[j] || typeof parsed[j] !== 'object' || Array.isArray(parsed[j])) {
          throw new Error(
            `${block.index}番目のJSONブロック内にオブジェクト以外の要素が含まれています。入力シートには展開していません。`
          );
        }
        allRecords.push(parsed[j]);
      }
      continue;
    }

    if (parsed && typeof parsed === 'object') {
      let extractedFromWrapper = false;
      for (let kIdx = 0; kIdx < candidateKeys.length; kIdx++) {
        const k = candidateKeys[kIdx];
        if (Array.isArray(parsed[k])) {
          const arr = parsed[k];
          for (let j = 0; j < arr.length; j++) {
            if (!arr[j] || typeof arr[j] !== 'object' || Array.isArray(arr[j])) {
              throw new Error(
                `${block.index}番目のJSONブロック内にオブジェクト以外の要素が含まれています。入力シートには展開していません。`
              );
            }
            allRecords.push(arr[j]);
          }
          extractedFromWrapper = true;
          break;
        }
      }
      if (!extractedFromWrapper) {
        allRecords.push(parsed);
      }
      continue;
    }

    throw new Error(
      `${block.index}番目のJSONブロックから患者レコードを抽出できませんでした。入力シートには展開していません。`
    );
  }

  return allRecords;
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
 * （4〜20行目全行の値およびメモを走査し、一部行のみ入力された未処理列を上書きしない）
 * @param {GoogleAppsScript.Spreadsheet.Sheet} inputSheet
 * @return {number} 1-based 列番号（3以上）
 */
function findNextAvailableColumn(inputSheet) {
  const startCol = SANTE_CONFIG.INPUT_LAYOUT.DATA_START_COL; // 3 (C列)
  const lastCol = inputSheet.getLastColumn();
  if (lastCol < startCol) {
    return startCol;
  }

  const existingSpan = lastCol - startCol + 1;
  const activeCols = collectNonEmptyRemainingColumnIndices(inputSheet, [], existingSpan);
  if (activeCols.length === 0) {
    return startCol;
  }
  return Math.max(...activeCols) + 1;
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

const PARTIAL_BLANK_REVIEW_MARKER = '[要確認:片方空欄]';
const UNLOCK_HASH_NOTE_PREFIX = '[UNLOCK_HASH:';
const TARGET_WARNING_BG = '#FFF2CC';

/**
 * 1-based列番号をスプレッドシートの列記号（例: 3→"C", 27→"AA"）へ変換する
 * @param {number} colNum
 * @return {string}
 */
function columnNumberToLetter(colNum) {
  let n = Math.floor(Number(colNum) || 0);
  if (n <= 0) return '';
  let letters = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    letters = String.fromCharCode(65 + rem) + letters;
    n = Math.floor((n - 1) / 26);
  }
  return letters;
}

/**
 * 純JS実装のSHA-256ダイジェスト（UTF-8対応・GAS V8／Node.js共通で動作）
 * 重複ガード解除時の改変検知ハッシュ生成専用（患者情報を平文で残さないため）
 * @param {string} str
 * @return {string} 64文字の小文字16進ハッシュ
 */
function computeSha256Hex(str) {
  const input = String(str !== undefined && str !== null ? str : '');
  // UTF-8 バイト配列へ変換
  const bytes = [];
  for (let i = 0; i < input.length; i++) {
    let code = input.charCodeAt(i);
    if (code >= 0xd800 && code <= 0xdbff && i + 1 < input.length) {
      const next = input.charCodeAt(i + 1);
      if (next >= 0xdc00 && next <= 0xdfff) {
        code = ((code - 0xd800) << 10) + (next - 0xdc00) + 0x10000;
        i++;
      }
    }
    if (code < 0x80) {
      bytes.push(code);
    } else if (code < 0x800) {
      bytes.push(0xc0 | (code >> 6), 0x80 | (code & 0x3f));
    } else if (code < 0x10000) {
      bytes.push(0xe0 | (code >> 12), 0x80 | ((code >> 6) & 0x3f), 0x80 | (code & 0x3f));
    } else {
      bytes.push(
        0xf0 | (code >> 18),
        0x80 | ((code >> 12) & 0x3f),
        0x80 | ((code >> 6) & 0x3f),
        0x80 | (code & 0x3f)
      );
    }
  }

  const K = [
    0x428a2f98, 0x71374491, 0xb5c0fbcf, 0xe9b5dba5, 0x3956c25b, 0x59f111f1, 0x923f82a4, 0xab1c5ed5,
    0xd807aa98, 0x12835b01, 0x243185be, 0x550c7dc3, 0x72be5d74, 0x80deb1fe, 0x9bdc06a7, 0xc19bf174,
    0xe49b69c1, 0xefbe4786, 0x0fc19dc6, 0x240ca1cc, 0x2de92c6f, 0x4a7484aa, 0x5cb0a9dc, 0x76f988da,
    0x983e5152, 0xa831c66d, 0xb00327c8, 0xbf597fc7, 0xc6e00bf3, 0xd5a79147, 0x06ca6351, 0x14292967,
    0x27b70a85, 0x2e1b2138, 0x4d2c6dfc, 0x53380d13, 0x650a7354, 0x766a0abb, 0x81c2c92e, 0x92722c85,
    0xa2bfe8a1, 0xa81a664b, 0xc24b8b70, 0xc76c51a3, 0xd192e819, 0xd6990624, 0xf40e3585, 0x106aa070,
    0x19a4c116, 0x1e376c08, 0x2748774c, 0x34b0bcb5, 0x391c0cb3, 0x4ed8aa4a, 0x5b9cca4f, 0x682e6ff3,
    0x748f82ee, 0x78a5636f, 0x84c87814, 0x8cc70208, 0x90befffa, 0xa4506ceb, 0xbef9a3f7, 0xc67178f2,
  ];
  const H = [
    0x6a09e667, 0xbb67ae85, 0x3c6ef372, 0xa54ff53a,
    0x510e527f, 0x9b05688c, 0x1f83d9ab, 0x5be0cd19,
  ];

  const bitLen = bytes.length * 8;
  bytes.push(0x80);
  while (bytes.length % 64 !== 56) {
    bytes.push(0);
  }
  const hiLen = Math.floor(bitLen / 0x100000000);
  const loLen = bitLen >>> 0;
  bytes.push(
    (hiLen >>> 24) & 0xff, (hiLen >>> 16) & 0xff, (hiLen >>> 8) & 0xff, hiLen & 0xff,
    (loLen >>> 24) & 0xff, (loLen >>> 16) & 0xff, (loLen >>> 8) & 0xff, loLen & 0xff
  );

  const rotr = (v, n) => (v >>> n) | (v << (32 - n));
  const w = new Array(64);

  for (let offset = 0; offset < bytes.length; offset += 64) {
    for (let i = 0; i < 16; i++) {
      const idx = offset + i * 4;
      w[i] =
        ((bytes[idx] << 24) |
          (bytes[idx + 1] << 16) |
          (bytes[idx + 2] << 8) |
          bytes[idx + 3]) >>> 0;
    }
    for (let i = 16; i < 64; i++) {
      const s0 = (rotr(w[i - 15], 7) ^ rotr(w[i - 15], 18) ^ (w[i - 15] >>> 3)) >>> 0;
      const s1 = (rotr(w[i - 2], 17) ^ rotr(w[i - 2], 19) ^ (w[i - 2] >>> 10)) >>> 0;
      w[i] = (w[i - 16] + s0 + w[i - 7] + s1) >>> 0;
    }

    let [a, b, c, d, e, f, g, h] = H;
    for (let i = 0; i < 64; i++) {
      const S1 = (rotr(e, 6) ^ rotr(e, 11) ^ rotr(e, 25)) >>> 0;
      const ch = ((e & f) ^ (~e & g)) >>> 0;
      const temp1 = (h + S1 + ch + K[i] + w[i]) >>> 0;
      const S0 = (rotr(a, 2) ^ rotr(a, 13) ^ rotr(a, 22)) >>> 0;
      const maj = ((a & b) ^ (a & c) ^ (b & c)) >>> 0;
      const temp2 = (S0 + maj) >>> 0;

      h = g;
      g = f;
      f = e;
      e = (d + temp1) >>> 0;
      d = c;
      c = b;
      b = a;
      a = (temp1 + temp2) >>> 0;
    }
    H[0] = (H[0] + a) >>> 0;
    H[1] = (H[1] + b) >>> 0;
    H[2] = (H[2] + c) >>> 0;
    H[3] = (H[3] + d) >>> 0;
    H[4] = (H[4] + e) >>> 0;
    H[5] = (H[5] + f) >>> 0;
    H[6] = (H[6] + g) >>> 0;
    H[7] = (H[7] + h) >>> 0;
  }

  return H.map((v) => v.toString(16).padStart(8, '0')).join('');
}

/**
 * 入力列の重複判定に関わる内容を不可逆ハッシュ化（24文字hex）する
 * （重複ガード解除後に内容が編集されたかを判定するため。患者情報を平文で保持しない）
 * @param {Object} colData
 * @return {string}
 */
function computeColumnDuplicateFingerprint(colData) {
  if (!colData) return '';
  const phase = String(colData.phase || '').trim();
  const payload = [
    normalizeValidVisitDateYMD(colData.visitDate),
    normalizePatientIdForIndex(colData.patientId),
    normalizeCompactString(colData.patientName),
    phase,
    normalizeVisitTypeForPhase(colData.visitType, phase),
    normalizeFacilityName(colData.facilityName),
    normalizeFacilityDeptForCompare(colData.facilityDept),
    splitAndNormalizeDoctors(colData.facilityDoctor).join(','),
    normalizeOurDeptForCompare(colData.ourDept),
    normalizeCompactString(colData.ourDoctor),
    normalizeReferralDeptOption(colData.referralDept, phase),
    normalizeCompactString(colData.remarks),
  ].join('\u001f');
  return computeSha256Hex(payload).slice(0, 24);
}

/**
 * 4行目メモから重複ガード解除時のハッシュ値を抽出する
 * @param {string} note
 * @return {string}
 */
function extractUnlockHashFromNote(note) {
  const m = String(note || '').match(/\[UNLOCK_HASH:([0-9a-f]{16,64})\]/i);
  return m ? m[1].toLowerCase() : '';
}

/**
 * 4行目メモに書き込む重複ガード解除メモを生成する（PHI非含有）
 * @param {string} hash
 * @return {string}
 */
function buildUnlockNote(hash) {
  return `重複確認済（登録許可）: 内容を修正すると解除は自動的に無効化され、再度重複チェックが行われます。\n${UNLOCK_HASH_NOTE_PREFIX}${hash}]`;
}

/**
 * 複数候補（5重ロック条件をすべて満たす未返書前方が2件以上）の18行目案内メモを生成する
 * @param {Array<Object>} matchedCandidates
 * @return {string}
 */
function formatMultipleReplyCandidateNote(matchedCandidates) {
  if (!matchedCandidates || matchedCandidates.length === 0) {
    return '5重ロック照合: 該当する未返書の前方紹介レコードが見つかりませんでした。';
  }
  const lines = [
    `⚠ 自動消込停止（未返書の前方候補が ${matchedCandidates.length}件 あります）:`,
    '誤消込を防ぐため18行目へ自動入力していません。候補を確認し、対象となる「kintone#<ID> (<受診日>受診分)」を18行目へ手入力してください。',
  ];
  matchedCandidates.slice(0, 8).forEach((cand, idx) => {
    const label = idx === 0 ? '候補1(優先)' : `候補${idx + 1}`;
    lines.push(
      `・${label}: ${cand.formattedTargetInfo} / 施設名:${cand.facilityName || '未設定'} / 医師名:${cand.facilityDoctor || '未設定'} [${cand.ledgerSheetName} 行#${cand.ledgerRowNumber}]`
    );
  });
  if (matchedCandidates.length > 8) {
    lines.push(`…ほか ${matchedCandidates.length - 8}件`);
  }
  return lines.join('\n');
}

/**
 * 既消込／返書不要の前方記録があるが厳格な自動除外条件を満たさない場合の18行目案内メモを生成する
 * @param {Array<Object>} closedMatches
 * @param {string} reviewReason
 * @return {string}
 */
function formatClosedForwardReviewNote(closedMatches, reviewReason) {
  const lines = [
    '⚠ 既消込／返書不要の前方記録があるため要確認（月次一括除外の対象外）:',
    `理由: ${reviewReason || '自動除外条件を満たしません'}`,
  ];
  (closedMatches || []).slice(0, 5).forEach((cand) => {
    lines.push(
      `・kintone#${cand.kintoneRecordId || '未発番'} / 前方受診日:${cand.visitDate || '不明'} / 返書ステータス:${cand.replyStatus || '不明'} / 返書日:${cand.replyDate || '空欄'} [${cand.ledgerSheetName} 行#${cand.ledgerRowNumber}]`
    );
  });
  if ((closedMatches || []).length > 5) {
    lines.push(`…ほか ${closedMatches.length - 5}件`);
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
  if (
    st === S.SYNCED ||
    st === S.EXCLUDED_DONE ||
    st.startsWith(S.ALREADY_REPLIED_PREFIX)
  ) {
    return '#d9ead3';
  }
  if (st === S.DUPLICATE_UNLOCKED) {
    return '#cfe2f3';
  }
  if (
    st.startsWith(S.DUPLICATE_PREFIX) ||
    st.startsWith(S.BATCH_DUPLICATE_PREFIX) ||
    st.startsWith(S.TARGET_ID_CONFLICT_PREFIX) ||
    st === S.TRANSMISSION_UNCERTAIN
  ) {
    return '#f4cccc';
  }
  if (st === S.EXCLUDED_PENDING || st.startsWith(S.REPLY_NO_FORWARD)) {
    return '#e8eaed';
  }
  return '#fff2cc';
}

/**
 * 重複ガード解除（🔓）の対象にできるステータスかを判定する
 * （重複検出・同日別科・バッチ内重複・バッチ内同日別科のみ許可。⚠ 同一消込先ID重複は絶対に許可しない）
 * @param {string} syncStatus
 * @return {boolean}
 */
function isUnlockableDuplicateStatus(syncStatus) {
  const st = String(syncStatus || '').trim();
  const S = SANTE_CONFIG.COLUMN_SYNC_STATUS;
  if (st.startsWith(S.TARGET_ID_CONFLICT_PREFIX)) {
    return false;
  }
  return (
    st.startsWith(S.DUPLICATE_PREFIX) ||
    st.startsWith(S.SAME_DAY_OTHER_DEPT_PREFIX) ||
    st.startsWith(S.BATCH_DUPLICATE_PREFIX) ||
    st.startsWith(S.BATCH_OTHER_DEPT_PREFIX)
  );
}

/**
 * 大量JSON貼付シート（📥 大量JSON貼付）を取得または初期作成・フォーマット整備する
 * ※HtmlService ダイアログを使わず、A列複数セルへの分割貼付とB3チェックボックスで完結させる
 *
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet=} ss
 * @return {GoogleAppsScript.Spreadsheet.Sheet}
 */
function getOrCreateBulkJsonInputSheet(ss) {
  const spreadsheet = ss || SpreadsheetApp.getActiveSpreadsheet();
  const sheetName = SANTE_CONFIG.SHEETS.BULK_JSON_INPUT;
  let sheet = spreadsheet.getSheetByName(sheetName);
  const isNew = !sheet;
  if (!sheet) {
    sheet = spreadsheet.insertSheet(sheetName);
  }

  ensureSheetMinColumns(sheet, 2);

  sheet
    .getRange(1, 1, 1, 2)
    .setValues([['📥 大量JSON貼付（月次漏れチェック・100〜300件対応）', '']])
    .setBackground('#1f4e78')
    .setFontColor('#ffffff')
    .setFontWeight('bold');

  sheet
    .getRange(2, 1, 1, 2)
    .setValues([
      [
        '⚠ 患者情報（PHI）保護注意: このシートには患者情報が含まれます。スプレッドシートの共有範囲を広げないでください（展開成功後のみ貼付欄を自動消去します）。',
        '',
      ],
    ])
    .setBackground('#fff2cc')
    .setFontWeight('bold');

  sheet
    .getRange(3, 1)
    .setValue('既存入力列の右側に追加展開する（OFF時は既存未処理列があると上書きせず停止）')
    .setFontWeight('bold');

  const appendCell = sheet.getRange(
    SANTE_CONFIG.BULK_JSON_LAYOUT.APPEND_MODE_ROW,
    SANTE_CONFIG.BULK_JSON_LAYOUT.APPEND_MODE_COL
  );
  appendCell.insertCheckboxes();
  const curAppendVal = appendCell.getValue();
  if (isNew || (curAppendVal !== true && curAppendVal !== false)) {
    appendCell.setValue(true);
  }

  sheet
    .getRange(4, 1)
    .setValue(
      '使い方: A6セル以降（1セル上限を超える場合はA6, A7, A8...へ分割可）にJSONを貼り付け、メニュー「🏥 SANTE-BRIDGE 連携メニュー ＞ 📥 大量JSONを読み込む（月次チェック・100件超対応）」を実行してください。'
    )
    .setFontColor('#444444');

  sheet
    .getRange(5, 1, 1, 2)
    .setValues([['📋 JSON貼付エリア（A6以降に分割貼付可・上から順に連結して読み込みます）', '']])
    .setBackground('#d9e1f2')
    .setFontWeight('bold');

  sheet.setColumnWidth(1, 680);
  sheet.setColumnWidth(2, 90);
  sheet.setFrozenRows(5);

  return sheet;
}

/**
 * メニュー「🏥 SANTE-BRIDGE 連携メニュー ＞ 📥 大量JSONを読み込む（月次チェック・100件超対応）」:
 * `📥 大量JSON貼付` シートの A6 以降に分割貼付されたテキストを上から順に連結して読み込み、
 * B3 チェックボックスの設定に従って `紹介・逆紹介入力` シートへ横展開・照合する。
 * 展開成功時のみ A6 以降の貼付内容を消去し、失敗時は再実行できるよう貼付内容を保持する。
 *
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet=} ss
 * @return {{
 *   loaded: boolean,
 *   expandedCount: number,
 *   matchedCount: number,
 *   startCol: number,
 *   appendMode: boolean,
 *   clearedPasteArea: boolean,
 *   reason?: string
 * }}
 */
function loadBulkJsonFromSheet(ss) {
  const spreadsheet = ss || SpreadsheetApp.getActiveSpreadsheet();
  const bulkSheet = getOrCreateBulkJsonInputSheet(spreadsheet);
  const layout = SANTE_CONFIG.BULK_JSON_LAYOUT;

  const appendVal = bulkSheet
    .getRange(layout.APPEND_MODE_ROW, layout.APPEND_MODE_COL)
    .getValue();
  const appendMode = appendVal === true || String(appendVal).toUpperCase() === 'TRUE';

  const lastRow = bulkSheet.getLastRow();
  if (lastRow < layout.PASTE_START_ROW) {
    spreadsheet.toast(
      `「${SANTE_CONFIG.SHEETS.BULK_JSON_INPUT}」シートのA${layout.PASTE_START_ROW}セル以降にJSONを貼り付けてから実行してください。`,
      'ℹ️ 大量JSON読込',
      6
    );
    return {
      loaded: false,
      expandedCount: 0,
      matchedCount: 0,
      startCol: SANTE_CONFIG.INPUT_LAYOUT.DATA_START_COL,
      appendMode: appendMode,
      clearedPasteArea: false,
      reason: 'empty',
    };
  }

  const numRows = lastRow - layout.PASTE_START_ROW + 1;
  const pasteRange = bulkSheet.getRange(layout.PASTE_START_ROW, layout.PASTE_COL, numRows, 1);
  const rawCells = pasteRange.getValues();
  const nonEmptyParts = [];
  for (let i = 0; i < rawCells.length; i++) {
    const cellText = String(
      rawCells[i][0] !== undefined && rawCells[i][0] !== null ? rawCells[i][0] : ''
    ).trim();
    if (cellText !== '') {
      nonEmptyParts.push(cellText);
    }
  }

  if (nonEmptyParts.length === 0) {
    spreadsheet.toast(
      `「${SANTE_CONFIG.SHEETS.BULK_JSON_INPUT}」シートのA${layout.PASTE_START_ROW}セル以降にJSONを貼り付けてから実行してください。`,
      'ℹ️ 大量JSON読込',
      6
    );
    return {
      loaded: false,
      expandedCount: 0,
      matchedCount: 0,
      startCol: SANTE_CONFIG.INPUT_LAYOUT.DATA_START_COL,
      appendMode: appendMode,
      clearedPasteArea: false,
      reason: 'empty',
    };
  }

  const combinedText = nonEmptyParts.join('\n');

  try {
    const expandRes = expandJsonAndMatchLedger(combinedText, spreadsheet, {
      appendMode: appendMode,
    });
    // 展開が正常に完了したあとだけ貼付内容をクリアする
    pasteRange.clearContent();
    return {
      loaded: true,
      expandedCount: expandRes.expandedCount,
      matchedCount: expandRes.matchedCount,
      startCol: expandRes.startCol,
      appendMode: appendMode,
      clearedPasteArea: true,
    };
  } catch (err) {
    const safeMsg = err && err.message ? String(err.message) : '大量JSONの読み込みに失敗しました。';
    Logger.log(`大量JSON読込エラー: ${safeMsg}`);
    spreadsheet.toast(
      `大量JSON読込を中止しました（貼付内容は保持されています）: ${safeMsg}`,
      '🚨 大量JSON読込エラー',
      10
    );
    throw err;
  }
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
 * 入力シート左側にある新規登録候補列群（leftCols）に対して、バッチ内重複・バッチ内同日別科を判定する
 * @param {Object} colData
 * @param {Array<Object>} leftCols
 * @param {Object} ledgerCache
 * @return {{
 *   found: boolean,
 *   duplicateKind: 'none'|'exact_duplicate'|'duplicate_partial_blank'|'same_day_other_dept',
 *   conflictColNumber: number,
 *   differingFields: Array<string>,
 *   oneSideBlankFields: Array<string>
 * }}
 */
function findLeftBatchDuplicate(colData, leftCols, ledgerCache) {
  const empty = {
    found: false,
    duplicateKind: 'none',
    conflictColNumber: 0,
    differingFields: [],
    oneSideBlankFields: [],
  };
  if (!colData || !leftCols || leftCols.length === 0) return empty;

  const inputVisitDate = normalizeValidVisitDateYMD(colData.visitDate);
  const inputPhase = String(colData.phase || '').trim();
  if (!inputVisitDate || !inputPhase) return empty;

  const resolvedInput = ledgerCache.resolveFacilityCached(colData.facilityName);
  const inputCoreFacility = normalizeFacilityName(
    resolvedInput.matchType === 'partial'
      ? colData.facilityName
      : resolvedInput.officialName || colData.facilityName
  );
  if (!inputCoreFacility) return empty;

  let exactHit = null;
  let partialBlankHit = null;
  let otherDeptHit = null;

  for (let i = 0; i < leftCols.length; i++) {
    const left = leftCols[i];
    if (!left || left.colNumber >= colData.colNumber) continue;
    if (left.visitDate !== inputVisitDate) continue;
    if (left.phase !== inputPhase) continue;
    if (
      !isLock1PatientMatched(
        colData.patientId,
        colData.patientName,
        left.patientId,
        left.patientName
      )
    ) {
      continue;
    }

    const leftResolved = ledgerCache.resolveFacilityCached(left.facilityName);
    const leftCoreFacility = normalizeFacilityName(
      leftResolved.matchType === 'partial'
        ? left.facilityName
        : leftResolved.officialName || left.facilityName
    );
    if (!leftCoreFacility || leftCoreFacility !== inputCoreFacility) continue;

    const detail = compareDuplicateDetailFields(colData, left, inputPhase);
    const hit = {
      found: true,
      duplicateKind: detail.kind,
      conflictColNumber: left.colNumber,
      differingFields: detail.differingFields,
      oneSideBlankFields: detail.oneSideBlankFields,
    };

    if (detail.kind === 'exact_duplicate') {
      exactHit = hit;
      break;
    } else if (detail.kind === 'duplicate_partial_blank' && !partialBlankHit) {
      partialBlankHit = hit;
    } else if (detail.kind === 'same_day_other_dept' && !otherDeptHit) {
      otherDeptHit = hit;
    }
  }

  return exactHit || partialBlankHit || otherDeptHit || empty;
}

/**
 * 同一入力シート（同一読み込みバッチ含む）内に、返書に対応する未登録の前方紹介列があるかを検索する
 * @param {Object} replyCol
 * @param {Array<Object>} allCols
 * @param {Object} ledgerCache
 * @return {number} 一致した前方紹介列の1-based列番号（見つからない場合は 0）
 */
function findSameBatchUnregisteredForward(replyCol, allCols, ledgerCache) {
  if (!replyCol || !allCols || allCols.length === 0) return 0;

  const S = SANTE_CONFIG.COLUMN_SYNC_STATUS;
  const resolvedReplyFac = ledgerCache.resolveFacilityCached(replyCol.facilityName);
  const replyFacObj = {
    lookupKey: resolvedReplyFac.lookupKey || '',
    officialName:
      resolvedReplyFac.matchType === 'partial'
        ? replyCol.facilityName
        : resolvedReplyFac.officialName || replyCol.facilityName,
  };
  const replyCore = normalizeFacilityName(replyFacObj.officialName);
  const replyKey = normalizeCompactString(replyFacObj.lookupKey);

  for (let i = 0; i < allCols.length; i++) {
    const cand = allCols[i];
    if (!cand || cand.colNumber === replyCol.colNumber) continue;
    if (cand.phase !== SANTE_CONFIG.PHASES.FORWARD) continue;
    const st = String(cand.syncStatus || '').trim();
    if (st === S.SYNCED || st === S.EXCLUDED_DONE) continue;

    if (
      !isLock1PatientMatched(
        replyCol.patientId,
        replyCol.patientName,
        cand.patientId,
        cand.patientName
      )
    ) {
      continue;
    }

    const candResolved = ledgerCache.resolveFacilityCached(cand.facilityName);
    const candCore = normalizeFacilityName(
      candResolved.matchType === 'partial'
        ? cand.facilityName
        : candResolved.officialName || cand.facilityName
    );
    const candKey = normalizeCompactString(candResolved.lookupKey || '');
    const lock2 =
      (replyKey && candKey && replyKey === candKey) ||
      (replyCore && candCore && replyCore === candCore);
    if (!lock2) continue;

    if (!isLock3DoctorMatched(replyCol.facilityDoctor, cand.facilityDoctor)) {
      continue;
    }

    return cand.colNumber;
  }

  return 0;
}

/**
 * 入力列配列に対して、施設マスター名寄せ・未登録担当医師警告・重複ガード（台帳＋バッチ内＋同日別科＋片方空欄）・
 * 解除ハッシュ検証・5重ロック照合（複数候補停止・既消込済厳格判定・同一バッチ内前方検出・同一消込先ID競合）を
 * メモリ上で一括評価する共通エンジン（expand / rerun 両用）
 *
 * @param {Array<Object>} allCols 既存の左側列＋評価対象列の昇順配列
 * @param {number} startEvalIdx 評価開始インデックス（expand時は既存列数、rerun時は0）
 * @param {Array<Object>} facilityMasterList
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @param {Object} ledgerCache
 * @param {{mode: 'expand'|'rerun'}} options
 * @return {{matchedCount: number}}
 */
function evaluateColumnsMatchingAndGuards(
  allCols,
  startEvalIdx,
  facilityMasterList,
  ss,
  ledgerCache,
  options
) {
  const S = SANTE_CONFIG.COLUMN_SYNC_STATUS;
  const isFreshExpand = Boolean(options && options.mode === 'expand');
  const leftNewRegisterCols = [];
  const seenTargetRecordIdToCol = new Map();
  let matchedCount = 0;

  // 既存左側列（0 .. startEvalIdx - 1）から重複比較対象と使用中ターゲットIDを事前登録
  for (let i = 0; i < startEvalIdx; i++) {
    const left = allCols[i];
    if (!left) continue;
    const st = String(left.syncStatus || '').trim();
    if (
      (left.phase === SANTE_CONFIG.PHASES.FORWARD || left.phase === SANTE_CONFIG.PHASES.BACKWARD) &&
      left.visitDate &&
      st !== S.EXCLUDED_DONE &&
      st !== S.TRANSMISSION_UNCERTAIN
    ) {
      leftNewRegisterCols.push(left);
    }
    const isAlreadyReplied =
      st === S.SYNCED || String(left.row18Note || '').includes('[消込完了]');
    if (
      !isAlreadyReplied &&
      (left.phase === SANTE_CONFIG.PHASES.REPLY || left.phase === SANTE_CONFIG.PHASES.BACKWARD) &&
      left.targetRecordInfo
    ) {
      const parsed = parseTargetRecordInfo(left.targetRecordInfo);
      if (parsed && parsed.kintoneRecordId && !seenTargetRecordIdToCol.has(parsed.kintoneRecordId)) {
        seenTargetRecordIdToCol.set(parsed.kintoneRecordId, left.colNumber);
      }
    }
  }

  for (let i = startEvalIdx; i < allCols.length; i++) {
    const col = allCols[i];
    if (!col) continue;

    // 1. 施設マスター名寄せ（SYNCED列でも10行目修正後の警告解除が効くよう全列で実行）
    const resolvedFacility = ledgerCache.resolveFacilityCached(col.facilityName);
    const officialFacilityName =
      resolvedFacility.matchType === 'partial'
        ? col.facilityName
        : resolvedFacility.officialName || col.facilityName;
    if (resolvedFacility.matchType === 'partial') {
      const candidateNames = resolvedFacility.candidates.map((c) => c.officialName).join('／');
      col.row10Note = `施設名が部分一致のみ: 候補 ${candidateNames}。マスター別名に登録するか正式名称を入力してください`;
    } else if (resolvedFacility.matchType === 'none') {
      col.row10Note = FACILITY_UNMATCHED_NOTE;
    } else {
      col.row10Note = '';
      if (officialFacilityName) {
        col.facilityName = officialFacilityName;
      }
    }

    // 2. 担当医師未登録事前警告（14行目）
    const doctorCheck = evaluateOurDoctorInputWarning(col.ourDept, col.ourDoctor);
    if (doctorCheck.isUnregistered) {
      col.row14Note = doctorCheck.warningNote;
      col.row14Bg = UNREGISTERED_OUR_DOCTOR_WARNING_BG;
    } else {
      col.row14Note = '';
      col.row14Bg = null;
    }

    const prevStatus = String(col.syncStatus || '').trim();
    const isAlreadyFinalized =
      prevStatus === S.SYNCED ||
      prevStatus === S.EXCLUDED_DONE ||
      prevStatus === S.TRANSMISSION_UNCERTAIN;

    if (isAlreadyFinalized) {
      continue;
    }

    // 270秒中断後など POST済・消込待ち の後方列は POST状態を壊さずターゲットID競合だけ記録
    if (prevStatus === S.POSTED_AWAITING_REPLY_PUT) {
      if (col.targetRecordInfo) {
        const parsedAwaiting = parseTargetRecordInfo(col.targetRecordInfo);
        if (parsedAwaiting && parsedAwaiting.kintoneRecordId) {
          if (!seenTargetRecordIdToCol.has(parsedAwaiting.kintoneRecordId)) {
            seenTargetRecordIdToCol.set(parsedAwaiting.kintoneRecordId, col.colNumber);
          }
        }
      }
      continue;
    }

    // 3. フェーズ未確定・登録対象外3分類・受診日未確定の判定
    if (!col.phase) {
      col.syncStatus = S.PHASE_UNRESOLVED;
      col.row4Note = '';
      col.row18Bg = null;
      continue;
    }
    if (isExcludedNoRegisterPhase(col.phase)) {
      col.syncStatus = S.EXCLUDED_PENDING;
      col.row4Note = '';
      col.row18Bg = null;
      continue;
    }
    if (!col.visitDate) {
      col.syncStatus = S.VISIT_DATE_UNRESOLVED;
      col.row4Note = '';
      col.row18Bg = null;
      if (col.phase === SANTE_CONFIG.PHASES.REPLY || col.phase === SANTE_CONFIG.PHASES.BACKWARD) {
        col.targetRecordInfo = '';
        col.row18Note = '受診日が空のため照合できません';
      }
      continue;
    }

    // 4. 重複ガード解除（🔓）の改変検知ハッシュ検証
    let hasValidUnlock = false;
    if (prevStatus === S.DUPLICATE_UNLOCKED) {
      const storedHash = extractUnlockHashFromNote(col.row4Note);
      const currentHash = computeColumnDuplicateFingerprint(col);
      if (storedHash && storedHash === currentHash) {
        hasValidUnlock = true;
      } else {
        // 解除後に内容が修正されたため解除を無効化し、再チェックへ進む
        col.row4Note = '';
      }
    }

    let computedStatus = hasValidUnlock
      ? S.DUPLICATE_UNLOCKED
      : prevStatus === S.DOC_READY && col.reportDocUrl
        ? S.DOC_READY
        : S.PENDING;
    let computedRow4Note = hasValidUnlock ? col.row4Note : '';
    let isDuplicateBlocked = false;

    // 5. 新規登録対象（前方・後方）の重複／同日別科／バッチ内重複チェック
    const isNewRegisterPhase =
      col.phase === SANTE_CONFIG.PHASES.FORWARD || col.phase === SANTE_CONFIG.PHASES.BACKWARD;
    if (isNewRegisterPhase) {
      if (!hasValidUnlock) {
        const ledgerDup = findDuplicateLedgerRecord(
          {
            visitDate: col.visitDate,
            patientId: col.patientId,
            patientName: col.patientName,
            phase: col.phase,
            facilityName: col.facilityName,
            facilityDept: col.facilityDept,
            facilityDoctor: col.facilityDoctor,
            ourDept: col.ourDept,
            referralDept: col.referralDept,
          },
          facilityMasterList,
          ss,
          ledgerCache
        );

        if (ledgerDup.isDuplicate) {
          isDuplicateBlocked = true;
          const dupId = ledgerDup.kintoneRecordId || 'ID不明';
          if (ledgerDup.duplicateKind === 'same_day_other_dept') {
            computedStatus = `${S.SAME_DAY_OTHER_DEPT_PREFIX}（kintone#${dupId}）`;
            computedRow4Note = `既存 kintone#${dupId} と基本キーは一致しましたが、異なる項目（${ledgerDup.differingFields.join('・')}）があるため同日別科候補として停止しました（月次一括除外の対象外）。`;
          } else {
            computedStatus = `${S.DUPLICATE_PREFIX}（既存: kintone#${dupId}）`;
            if (ledgerDup.duplicateKind === 'duplicate_partial_blank') {
              computedRow4Note = `${PARTIAL_BLANK_REVIEW_MARKER} 既存 kintone#${dupId} と基本キーは一致しましたが、比較項目（${ledgerDup.oneSideBlankFields.join('・')}）の片方が空欄のため月次一括除外の対象外です。内容を確認してください。`;
            } else {
              computedRow4Note = '';
            }
          }
        } else {
          const batchDup = findLeftBatchDuplicate(col, leftNewRegisterCols, ledgerCache);
          if (batchDup.found) {
            isDuplicateBlocked = true;
            const conflictLetter = columnNumberToLetter(batchDup.conflictColNumber);
            if (batchDup.duplicateKind === 'same_day_other_dept') {
              computedStatus = `${S.BATCH_OTHER_DEPT_PREFIX}（${conflictLetter}列）`;
              computedRow4Note = `${conflictLetter}列と基本キーは一致しましたが、異なる項目（${batchDup.differingFields.join('・')}）があるため同日別科候補として停止しました（月次一括除外の対象外）。`;
            } else {
              computedStatus = `${S.BATCH_DUPLICATE_PREFIX}（${conflictLetter}列と重複）`;
              if (batchDup.duplicateKind === 'duplicate_partial_blank') {
                computedRow4Note = `${PARTIAL_BLANK_REVIEW_MARKER} ${conflictLetter}列と基本キーは一致しましたが、比較項目（${batchDup.oneSideBlankFields.join('・')}）の片方が空欄のため月次一括除外の対象外です。内容を確認してください。`;
              } else {
                computedRow4Note = '';
              }
            }
          }
        }
      }
      leftNewRegisterCols.push(col);
    }

    // 6. 返書・後方の5重ロック照合（複数候補停止・既消込済厳格判定・同一バッチ前方検出・同一消込先ID競合）
    const isReplyOrBackward =
      col.phase === SANTE_CONFIG.PHASES.REPLY || col.phase === SANTE_CONFIG.PHASES.BACKWARD;
    const isAlreadyRepliedByNote = String(col.row18Note || '').includes('[消込完了]');

    if (isReplyOrBackward && !isAlreadyRepliedByNote && !isDuplicateBlocked) {
      const existingParsedTarget = !isFreshExpand ? parseTargetRecordInfo(col.targetRecordInfo) : null;
      const matchResult = findFiveLockTarget(
        {
          visitDate: col.visitDate,
          patientId: col.patientId,
          patientName: col.patientName,
          phase: col.phase,
          facilityName: col.facilityName,
          facilityDoctor: col.facilityDoctor,
          lookupKey: resolvedFacility.lookupKey,
        },
        facilityMasterList,
        ss,
        ledgerCache
      );

      if (matchResult.matched) {
        col.targetRecordInfo = matchResult.formattedTargetInfo;
        col.row18Bg = null;
        col.row18Note = `${isFreshExpand ? '5重ロック照合一致' : '5重ロック再照合一致'}: ${matchResult.ledgerSheetName} 行#${matchResult.ledgerRowNumber}`;
        matchedCount++;
      } else if (matchResult.unmatchedReason === 'multiple_candidates') {
        if (!isFreshExpand && existingParsedTarget && existingParsedTarget.kintoneRecordId) {
          // 人が候補確認のうえ18行目へ手動指定済みの場合はその指定を保持
          col.row18Bg = null;
          col.row18Note = `手動指定された消込先ID: kintone#${existingParsedTarget.kintoneRecordId}（複数候補から手動選択済）`;
        } else {
          // 複数候補時は優先1件を18行目へ自動入力せず空欄＋薄黄色＋メモ表示で停止
          col.targetRecordInfo = '';
          col.row18Bg = TARGET_WARNING_BG;
          col.row18Note = formatMultipleReplyCandidateNote(matchResult.matchedCandidates);
          computedStatus = S.REPLY_CANDIDATE_REVIEW;
          computedRow4Note = '';
        }
      } else if (matchResult.unmatchedReason === 'candidate_mismatch') {
        col.targetRecordInfo = '';
        col.row18Note = formatPartialReplyCandidateNote(matchResult.partialCandidates);
        if (col.phase === SANTE_CONFIG.PHASES.REPLY) {
          col.row18Bg = TARGET_WARNING_BG;
          computedStatus = S.REPLY_CANDIDATE_REVIEW;
        } else {
          col.row18Bg = null;
        }
      } else if (col.phase === SANTE_CONFIG.PHASES.REPLY) {
        col.targetRecordInfo = '';
        // 同一読み込み内に未登録の対応前方紹介がある場合は最優先で区別表示（既消込誤除外も防止）
        const sameBatchFwdCol = findSameBatchUnregisteredForward(col, allCols, ledgerCache);
        if (sameBatchFwdCol > 0) {
          const fwdLetter = columnNumberToLetter(sameBatchFwdCol);
          computedStatus = S.REPLY_NO_FORWARD;
          col.row18Bg = TARGET_WARNING_BG;
          col.row18Note = `⚠ 同一読込内（${fwdLetter}列）に対応する未登録の前方紹介があります。先に前方紹介を「🚀 一括実行」で登録したあと、「🔍 全列の5重ロック再照合」を実行して消し込んでください。\n${REPLY_NO_FORWARD_NOTE}`;
        } else {
          // 当年度・前年度の台帳から「作成・送付完了」または「返書不要（医師判断）」の前方記録を検索
          const closedRes = findClosedForwardLedgerRecords(
            {
              visitDate: col.visitDate,
              patientId: col.patientId,
              patientName: col.patientName,
              phase: col.phase,
              facilityName: col.facilityName,
              facilityDoctor: col.facilityDoctor,
              lookupKey: resolvedFacility.lookupKey,
            },
            facilityMasterList,
            ss,
            ledgerCache
          );

          if (closedRes.canAutoExclude && closedRes.matchedRecord) {
            const m = closedRes.matchedRecord;
            computedStatus = `${S.ALREADY_REPLIED_PREFIX}（既存: kintone#${m.kintoneRecordId || 'ID不明'} / 返書日:${m.replyDate}）`;
            col.row18Bg = null;
            col.row18Note = `既消込済（月次一括除外対象）: ${m.ledgerSheetName} 行#${m.ledgerRowNumber} / kintone#${m.kintoneRecordId} / 返書ステータス:${m.replyStatus} / 返書日:${m.replyDate}`;
          } else if (closedRes.hasClosedMatches) {
            computedStatus = S.ALREADY_REPLIED_REVIEW;
            col.row18Bg = TARGET_WARNING_BG;
            col.row18Note = formatClosedForwardReviewNote(
              closedRes.closedMatches,
              closedRes.reviewReason
            );
          } else {
            computedStatus = S.REPLY_NO_FORWARD;
            col.row18Bg = null;
            col.row18Note = REPLY_NO_FORWARD_NOTE;
          }
        }
      } else {
        // 後方（逆紹介）で未返書前方が見つからないのは通常ケースのため未連携のまま
        col.targetRecordInfo = '';
        col.row18Bg = null;
        col.row18Note = '5重ロック照合: 該当する未返書の前方紹介レコードが見つかりませんでした。';
      }

      // 7. 同一消込先ID重複チェック（返書・後方共通。🔓でも絶対にバイパスさせない）
      const finalTarget = parseTargetRecordInfo(col.targetRecordInfo);
      if (finalTarget && finalTarget.kintoneRecordId) {
        const targetId = finalTarget.kintoneRecordId;
        if (seenTargetRecordIdToCol.has(targetId)) {
          const firstColNum = seenTargetRecordIdToCol.get(targetId);
          const firstLetter = columnNumberToLetter(firstColNum);
          computedStatus = `${S.TARGET_ID_CONFLICT_PREFIX}（${firstLetter}列と競合）`;
          computedRow4Note = `${firstLetter}列と同じ消込先（kintone#${targetId}）を指しています。競合を解消するまで自動消込を停止します（🔓重複ガード解除では通せません）。`;
          col.row18Bg = TARGET_WARNING_BG;
          col.row18Note = `⚠ ${firstLetter}列と同じ消込先（kintone#${targetId}）を指しています。後の返書日で上書きされるのを防ぐため自動消込を停止しました（🔓重複ガード解除では通せません）。`;
          if (matchResult.matched) {
            matchedCount = Math.max(0, matchedCount - 1);
          }
        } else {
          seenTargetRecordIdToCol.set(targetId, col.colNumber);
        }
      }
    }

    col.syncStatus = computedStatus;
    col.row4Note = computedRow4Note;
  }

  return { matchedCount: matchedCount };
}

/**
 * 【要件A】JSON文字列をパースしてC列以降に横展開し、
 * 施設マスター名寄せ・重複ガード（台帳＋バッチ内＋同日別科）・5重ロック自動照合（複数候補停止・既消込済判定・競合検知）を
 * 2次元配列バッチ処理＋台帳キャッシュで高速に一括実行する
 *
 * @param {string} rawJsonText
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet=} ss
 * @param {{appendMode?: boolean}=} options appendMode===false時は既存未処理列があれば上書きせず停止
 * @return {{expandedCount: number, matchedCount: number, startCol: number}}
 */
function expandJsonAndMatchLedger(rawJsonText, ss, options) {
  const spreadsheet = ss || SpreadsheetApp.getActiveSpreadsheet();
  const inputSheet = spreadsheet.getSheetByName(SANTE_CONFIG.SHEETS.INPUT);
  if (!inputSheet) {
    throw new Error(`シート「${SANTE_CONFIG.SHEETS.INPUT}」が存在しません。初期設定を実行してください。`);
  }

  // 全ブロックを先に厳密解析（1ブロックでも失敗すれば入力シートへ1セルも書き込まず停止）
  const rawRecords = parseGeminiJsonInput(rawJsonText);
  if (rawRecords.length === 0) {
    return { expandedCount: 0, matchedCount: 0, startCol: 3 };
  }

  const dataStartCol = SANTE_CONFIG.INPUT_LAYOUT.DATA_START_COL;
  const lastCol = inputSheet.getLastColumn();
  const existingSpan = lastCol >= dataStartCol ? lastCol - dataStartCol + 1 : 0;
  const activeExistingCols = collectNonEmptyRemainingColumnIndices(inputSheet, [], existingSpan);

  if (options && options.appendMode === false && activeExistingCols.length > 0) {
    throw new Error(
      `入力シートに未処理のデータ列（${activeExistingCols.length}列）が残っているため上書き展開を中止しました。右側に追加展開する場合は「${SANTE_CONFIG.SHEETS.BULK_JSON_INPUT}」シートのB3チェックボックスをONにして再実行してください。`
    );
  }

  const startCol = activeExistingCols.length > 0 ? Math.max(...activeExistingCols) + 1 : dataStartCol;
  const numCols = rawRecords.length;

  // 書き込み前にシート列数を確保（不足時は insertColumnsAfter で拡張）
  ensureSheetMinColumns(inputSheet, startCol + numCols - 1);

  const facilityMasterList = loadFacilityMasterList(spreadsheet);
  const ledgerCache = createLedgerLookupCache(spreadsheet, facilityMasterList);

  // 既存の左側列（バッチ内重複・同一消込先ID競合・同一読込内前方検出用）
  const existingCols = readAllInputColumns(inputSheet);

  // 新規展開列オブジェクト群を構築
  const newCols = rawRecords.map((rawItem, idx) => {
    const rec = normalizeRawJsonRecord(rawItem);
    const defaultNeedReport =
      rec.phase === SANTE_CONFIG.PHASES.FORWARD &&
      Boolean(rec.visitDate) &&
      rec.visitType === SANTE_CONFIG.VISIT_TYPES.INPATIENT;
    const needFirstReport =
      rec.needFirstReport !== null ? rec.needFirstReport : defaultNeedReport;

    return {
      colNumber: startCol + idx,
      syncStatus: SANTE_CONFIG.COLUMN_SYNC_STATUS.PENDING,
      visitDate: rec.visitDate,
      patientId: rec.patientId,
      patientName: rec.patientName,
      phase: rec.phase,
      visitType: rec.visitType,
      facilityName: rec.facilityName,
      facilityDept: rec.facilityDept,
      facilityDoctor: rec.facilityDoctor,
      ourDept: rec.ourDept,
      ourDoctor: rec.ourDoctor,
      needFirstReport: needFirstReport,
      reportDocUrl: '',
      faxSent: false,
      targetRecordInfo: '',
      remarks: rec.remarks,
      referralDept: rec.referralDept,
      row4Note: '',
      row5Note: '',
      row10Note: '',
      row14Note: '',
      row14Bg: null,
      row18Note: '',
      row18Bg: null,
    };
  });

  const allCols = existingCols.concat(newCols);
  const evalRes = evaluateColumnsMatchingAndGuards(
    allCols,
    existingCols.length,
    facilityMasterList,
    spreadsheet,
    ledgerCache,
    { mode: 'expand' }
  );

  // 入力規則とチェックボックスを1範囲バッチで設定
  applyInputColumnValidations(inputSheet, startCol, numCols);

  const statusRow = SANTE_CONFIG.INPUT_LAYOUT.STATUS_ROW;
  const totalRows = SANTE_CONFIG.INPUT_LAYOUT.ROW_END - statusRow + 1; // 4〜20行目 (17行)
  const rows = SANTE_CONFIG.INPUT_LAYOUT.ROWS;
  const values2D = Array.from({ length: totalRows }, () => new Array(numCols).fill(''));
  const notes2D = Array.from({ length: totalRows }, () => new Array(numCols).fill(''));
  const backgrounds2D = Array.from({ length: totalRows }, () => new Array(numCols).fill(null));

  const facilityOffset = rows.FACILITY_NAME - statusRow;
  const ourDoctorOffset = rows.OUR_DOCTOR - statusRow;
  const targetOffset = rows.TARGET_RECORD_INFO - statusRow;

  for (let cIdx = 0; cIdx < numCols; cIdx++) {
    const col = newCols[cIdx];
    values2D[0][cIdx] = col.syncStatus;
    values2D[1][cIdx] = col.visitDate;
    values2D[2][cIdx] = col.patientId;
    values2D[3][cIdx] = col.patientName;
    values2D[4][cIdx] = col.phase;
    values2D[5][cIdx] = col.visitType;
    values2D[6][cIdx] = col.facilityName;
    values2D[7][cIdx] = col.facilityDept;
    values2D[8][cIdx] = col.facilityDoctor;
    values2D[9][cIdx] = col.ourDept;
    values2D[10][cIdx] = col.ourDoctor;
    values2D[11][cIdx] = col.needFirstReport;
    values2D[12][cIdx] = col.reportDocUrl;
    values2D[13][cIdx] = col.faxSent;
    values2D[14][cIdx] = col.targetRecordInfo;
    values2D[15][cIdx] = col.remarks;
    values2D[16][cIdx] = col.referralDept;

    notes2D[0][cIdx] = col.row4Note || '';
    notes2D[facilityOffset][cIdx] = col.row10Note || '';
    notes2D[ourDoctorOffset][cIdx] = col.row14Note || '';
    notes2D[targetOffset][cIdx] = col.row18Note || '';

    backgrounds2D[0][cIdx] = getInputStatusCellBackground(col.syncStatus);
    backgrounds2D[ourDoctorOffset][cIdx] = col.row14Bg || null;
    backgrounds2D[targetOffset][cIdx] = col.row18Bg || null;
  }

  // 4〜20行目の値・メモ・背景色を2次元配列で一括書き込み（1列ずつのループを行わない）
  const fullRange = inputSheet.getRange(statusRow, startCol, totalRows, numCols);
  fullRange.setValues(values2D);
  fullRange.setNotes(notes2D);
  if (typeof fullRange.setBackgrounds === 'function') {
    fullRange.setBackgrounds(backgrounds2D);
  }
  inputSheet
    .getRange(statusRow, startCol, 1, numCols)
    .setHorizontalAlignment('center')
    .setFontWeight('bold');

  // ダッシュボードが存在する場合、年度切替や前年度台帳有無のズレがあれば自動再構築（例外隔離）
  if (typeof ensureDashboardMatchesCurrentFiscalYear === 'function') {
    ensureDashboardMatchesCurrentFiscalYear(spreadsheet);
  }

  spreadsheet.toast(
    `${numCols}件の患者データを横展開しました（5重ロック自動照合ヒット: ${evalRes.matchedCount}件）`,
    '✅ SANTE-BRIDGE 展開完了',
    6
  );

  return {
    expandedCount: numCols,
    matchedCount: evalRes.matchedCount,
    startCol: startCol,
  };
}

/**
 * 紹介・逆紹介入力シートのC列以降の全有効列データを2次元配列で一括読み取りする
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
 *   remarks: string,
 *   referralDept: string,
 *   row4Note: string,
 *   row5Note: string,
 *   row10Note: string,
 *   row14Note: string,
 *   row18Note: string
 * }>}
 */
function readAllInputColumns(inputSheet) {
  const startCol = SANTE_CONFIG.INPUT_LAYOUT.DATA_START_COL;
  const lastCol = inputSheet.getLastColumn();
  if (lastCol < startCol) return [];

  const numCols = lastCol - startCol + 1;
  const statusRow = SANTE_CONFIG.INPUT_LAYOUT.STATUS_ROW;
  const totalRows = SANTE_CONFIG.INPUT_LAYOUT.ROW_END - statusRow + 1; // 4行目〜20行目 (17行)
  const rows = SANTE_CONFIG.INPUT_LAYOUT.ROWS;

  const fullRange = inputSheet.getRange(statusRow, startCol, totalRows, numCols);
  const values = fullRange.getValues();
  const notes =
    typeof fullRange.getNotes === 'function'
      ? fullRange.getNotes()
      : Array.from({ length: totalRows }, () => new Array(numCols).fill(''));
  const columns = [];

  const visitDateOffset = rows.VISIT_DATE - statusRow;
  const facilityOffset = rows.FACILITY_NAME - statusRow;
  const ourDoctorOffset = rows.OUR_DOCTOR - statusRow;
  const targetOffset = rows.TARGET_RECORD_INFO - statusRow;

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
      row4Note: String(notes[0][c] || ''),
      row5Note: String(notes[visitDateOffset][c] || ''),
      row10Note: String(notes[facilityOffset][c] || ''),
      row14Note: String(notes[ourDoctorOffset][c] || ''),
      row18Note: String(notes[targetOffset][c] || ''),
    });
  }

  return columns;
}

/**
 * 【要件B: 実行ボタンによる一括処理（270秒安全境界中断・チャンク単位チェックポイント・重複/競合/未確認ガード付き）】
 * 1. 第一報（受診・入院報告書）Googleドキュメント生成（生成済みURL保持で再開時の二重作成を防止）
 * 2. kintone（アプリB / ID: 195）への100件チャンク単位POST（onChunkSuccessで台帳追記・入力列反映済記録を完了）
 * 3. kintone（アプリB）への100件チャンク単位PUT（返書日消込）と年度別台帳更新
 *
 * @param {{
 *   ss?: GoogleAppsScript.Spreadsheet.Spreadsheet,
 *   nowFn?: function(): number,
 *   timeBudgetMs?: number,
 *   chunkSize?: number
 * }=} options テスト・制御用オプション（メニュー呼び出し時は省略）
 * @return {{
 *   docsGenerated: number,
 *   kintonePosted: number,
 *   kintonePutUpdated: number,
 *   ledgerUpdated: number,
 *   autoClearedCount?: number,
 *   interrupted: boolean,
 *   interruptedPhase: string,
 *   processedCount: number,
 *   remainingCount: number
 * }}
 */
function executeBatchProcess(options) {
  const opts = options && typeof options === 'object' ? options : {};
  const nowFn = typeof opts.nowFn === 'function' ? opts.nowFn : () => Date.now();
  const timeBudgetMs =
    Number(opts.timeBudgetMs) > 0
      ? Number(opts.timeBudgetMs)
      : SANTE_CONFIG.BATCH_LIMITS.TIME_BUDGET_MS;
  const startTimeMs = nowFn();
  const isTimeExceeded = () => nowFn() - startTimeMs >= timeBudgetMs;

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) {
    SpreadsheetApp.getActiveSpreadsheet().toast(
      '現在別のプロセスが一括処理を実行中です。しばらく待ってから再実行してください。',
      '⏳ 処理中',
      5
    );
    return {
      docsGenerated: 0,
      kintonePosted: 0,
      kintonePutUpdated: 0,
      ledgerUpdated: 0,
      interrupted: false,
      interruptedPhase: '',
      processedCount: 0,
      remainingCount: 0,
    };
  }

  const ss = opts.ss || SpreadsheetApp.getActiveSpreadsheet();
  const inputSheet = ss.getSheetByName(SANTE_CONFIG.SHEETS.INPUT);
  if (!inputSheet) {
    lock.releaseLock();
    throw new Error(`シート「${SANTE_CONFIG.SHEETS.INPUT}」が見つかりません。`);
  }

  const rows = SANTE_CONFIG.INPUT_LAYOUT.ROWS;
  const statusRow = SANTE_CONFIG.INPUT_LAYOUT.STATUS_ROW;
  const S = SANTE_CONFIG.COLUMN_SYNC_STATUS;
  const facilityMasterList = loadFacilityMasterList(ss);
  const ledgerCache = createLedgerLookupCache(ss, facilityMasterList);
  const columns = readAllInputColumns(inputSheet);

  if (columns.length === 0) {
    lock.releaseLock();
    ss.toast('処理対象となる患者データ列がありません。', 'ℹ️ SANTE-BRIDGE', 5);
    return {
      docsGenerated: 0,
      kintonePosted: 0,
      kintonePutUpdated: 0,
      ledgerUpdated: 0,
      interrupted: false,
      interruptedPhase: '',
      processedCount: 0,
      remainingCount: 0,
    };
  }

  let docsGenerated = 0;
  let kintonePosted = 0;
  let kintonePutUpdated = 0;
  let ledgerUpdated = 0;
  let interrupted = false;
  let interruptedPhase = '';
  const syncedColNumbersSet = new Set();

  const flushSafe = () => {
    if (typeof SpreadsheetApp !== 'undefined' && typeof SpreadsheetApp.flush === 'function') {
      SpreadsheetApp.flush();
    }
  };

  try {
    // =========================================================================
    // Step 0: 未分類・登録対象外3分類・受診日未確定・未確認送信失敗・重複／同日別科／バッチ内重複・
    //         解除ハッシュ検証・複数候補停止・同一消込先ID競合の振り分け
    // =========================================================================
    const leftNewRegisterCols = [];
    const seenTargetRecordIdToCol = new Map();

    const setStatusCell = (colNum, statusText, noteText) => {
      const cell = inputSheet.getRange(statusRow, colNum);
      cell.setValue(statusText).setBackground(getInputStatusCellBackground(statusText));
      if (noteText !== undefined) {
        if (noteText) {
          cell.setNote(noteText);
        } else {
          cell.clearNote();
        }
      }
    };

    columns.forEach((colData) => {
      const prevStatus = String(colData.syncStatus || '').trim();

      // 既に送信結果未確認（通信エラー等）になっている列は自動再送しない
      if (prevStatus === S.TRANSMISSION_UNCERTAIN) {
        colData._isUncertainBlocked = true;
        return;
      }

      // 既に反映完了済み列（前回270秒中断時の処理済み列を含む）は再POST・再PUTしない
      if (prevStatus === S.SYNCED || prevStatus === S.EXCLUDED_DONE) {
        colData._alreadySynced = true;
        return;
      }

      // 前回中断で POST済・返書消込待ち の後方列は POST スキップ、PUT対象としてターゲットIDを保持
      if (prevStatus === S.POSTED_AWAITING_REPLY_PUT) {
        colData._alreadyPosted = true;
        const parsedAwait = parseTargetRecordInfo(colData.targetRecordInfo);
        if (parsedAwait && parsedAwait.kintoneRecordId) {
          if (seenTargetRecordIdToCol.has(parsedAwait.kintoneRecordId)) {
            const firstLetter = columnNumberToLetter(
              seenTargetRecordIdToCol.get(parsedAwait.kintoneRecordId)
            );
            const conflictStatus = `${S.TARGET_ID_CONFLICT_PREFIX}（${firstLetter}列と競合）`;
            setStatusCell(
              colData.colNumber,
              conflictStatus,
              `${firstLetter}列と同じ消込先（kintone#${parsedAwait.kintoneRecordId}）を指しています（🔓重複ガード解除では通せません）。`
            );
            colData.syncStatus = conflictStatus;
            colData._isConflictBlocked = true;
          } else {
            seenTargetRecordIdToCol.set(parsedAwait.kintoneRecordId, colData.colNumber);
          }
        }
        return;
      }

      // 既消込済は一括実行でPOST/PUT/自動クリアしない。
      // 既消込要確認・消込先なしも18行目が空欄の間はスキップして保持する（人が18行目へIDを手動指定した場合は消込へ進める）
      const parsedManualTarget = parseTargetRecordInfo(colData.targetRecordInfo);
      if (prevStatus.startsWith(S.ALREADY_REPLIED_PREFIX)) {
        colData._skipBatchRegister = true;
        return;
      }
      if (prevStatus === S.ALREADY_REPLIED_REVIEW || prevStatus.startsWith('📌 消込先なし')) {
        if (!parsedManualTarget || !parsedManualTarget.kintoneRecordId) {
          colData._skipBatchRegister = true;
          return;
        }
        setStatusCell(colData.colNumber, S.PENDING, '');
        inputSheet.getRange(rows.TARGET_RECORD_INFO, colData.colNumber).setBackground(null);
        colData.syncStatus = S.PENDING;
      }

      if (!colData.phase) {
        setStatusCell(colData.colNumber, S.PHASE_UNRESOLVED, '');
        colData.syncStatus = S.PHASE_UNRESOLVED;
        return;
      }

      if (isExcludedNoRegisterPhase(colData.phase)) {
        if (colData.targetRecordInfo) {
          inputSheet
            .getRange(rows.TARGET_RECORD_INFO, colData.colNumber)
            .setNote('登録対象外のため返書消込は行いません');
        }
        setStatusCell(colData.colNumber, S.EXCLUDED_DONE, '');
        colData.syncStatus = S.EXCLUDED_DONE;
        syncedColNumbersSet.add(colData.colNumber);
        return;
      }

      if (!colData.visitDate) {
        setStatusCell(colData.colNumber, S.VISIT_DATE_UNRESOLVED, '');
        colData.syncStatus = S.VISIT_DATE_UNRESOLVED;
        return;
      }

      // 複数候補停止（⚠ 候補あり）のまま18行目が空欄の列は、返書・後方とも自動登録/消込を止めて保持する
      if (prevStatus === S.REPLY_CANDIDATE_REVIEW) {
        if (!parsedManualTarget || !parsedManualTarget.kintoneRecordId) {
          colData._isConflictBlocked = true;
          return;
        }
        // 人が18行目へIDを指定済みの場合は未連携へ戻して続行（この後の競合・重複チェックも通す）
        setStatusCell(colData.colNumber, S.PENDING, '');
        inputSheet.getRange(rows.TARGET_RECORD_INFO, colData.colNumber).setBackground(null);
        colData.syncStatus = S.PENDING;
      }

      // 解除（🔓）の改変検知ハッシュ検証
      let hasValidUnlock = false;
      if (prevStatus === S.DUPLICATE_UNLOCKED) {
        const storedHash = extractUnlockHashFromNote(colData.row4Note);
        const currentHash = computeColumnDuplicateFingerprint(colData);
        if (storedHash && storedHash === currentHash) {
          hasValidUnlock = true;
          colData._hasValidUnlock = true;
        } else {
          // 解除後に内容が修正されたため解除を無効化して再チェックする
          setStatusCell(colData.colNumber, S.PENDING, '');
          colData.syncStatus = S.PENDING;
          colData.row4Note = '';
        }
      }

      // 同一消込先ID競合で止まっていた列について、対象kintoneIDが既に台帳で消込完了／返書不要になっていれば
      // 後の日付で上書きされないよう自動PUTを停止し「⚠ 既消込要確認」として保持する
      const curStatus = String(colData.syncStatus || '').trim();
      if (
        curStatus.startsWith(S.TARGET_ID_CONFLICT_PREFIX) &&
        parsedManualTarget &&
        parsedManualTarget.kintoneRecordId &&
        typeof ledgerCache.findByKintoneRecordId === 'function'
      ) {
        const targetLedgerRec = ledgerCache.findByKintoneRecordId(
          parsedManualTarget.kintoneRecordId,
          colData.visitDate
        );
        if (
          targetLedgerRec &&
          (targetLedgerRec.replyStatus === SANTE_CONFIG.REPLY_STATUS.COMPLETED ||
            targetLedgerRec.replyStatus === SANTE_CONFIG.REPLY_STATUS.NOT_REQUIRED)
        ) {
          const warnNote = `⚠ 消込先 kintone#${targetLedgerRec.kintoneRecordId} は既に「${targetLedgerRec.replyStatus}」（返書日:${targetLedgerRec.replyDate || '空欄'}）となっているため、上書き防止のため自動消込を停止しました。別の消込先IDを指定するか不要列として処理してください。`;
          setStatusCell(colData.colNumber, S.ALREADY_REPLIED_REVIEW, warnNote);
          inputSheet
            .getRange(rows.TARGET_RECORD_INFO, colData.colNumber)
            .setBackground(TARGET_WARNING_BG)
            .setNote(warnNote);
          colData.syncStatus = S.ALREADY_REPLIED_REVIEW;
          colData._isConflictBlocked = true;
          return;
        }
      }

      // 修正されて再実行された保留系・重複系・競合系ステータスを一旦未連携へ戻して再評価する
      if (
        curStatus === S.PHASE_UNRESOLVED ||
        curStatus === S.VISIT_DATE_UNRESOLVED ||
        curStatus === S.EXCLUDED_PENDING ||
        curStatus.startsWith(S.DUPLICATE_PREFIX) ||
        curStatus.startsWith(S.SAME_DAY_OTHER_DEPT_PREFIX) ||
        curStatus.startsWith(S.BATCH_DUPLICATE_PREFIX) ||
        curStatus.startsWith(S.BATCH_OTHER_DEPT_PREFIX) ||
        curStatus.startsWith(S.TARGET_ID_CONFLICT_PREFIX)
      ) {
        setStatusCell(colData.colNumber, S.PENDING, '');
        colData.syncStatus = S.PENDING;
        colData.row4Note = '';
      }

      // 重複・同日別科・バッチ内重複ガード（新規登録対象の前方・後方）
      // ※同一消込先ID競合チェックより先に判定し、重複で止まる後方列が消込先IDを占有しないようにする
      const isNewRegisterPhase =
        colData.phase === SANTE_CONFIG.PHASES.FORWARD ||
        colData.phase === SANTE_CONFIG.PHASES.BACKWARD;

      if (isNewRegisterPhase && !colData._alreadyPosted) {
        if (!hasValidUnlock) {
          const dup = findDuplicateLedgerRecord(
            {
              visitDate: colData.visitDate,
              patientId: colData.patientId,
              patientName: colData.patientName,
              phase: colData.phase,
              facilityName: colData.facilityName,
              facilityDept: colData.facilityDept,
              facilityDoctor: colData.facilityDoctor,
              ourDept: colData.ourDept,
              referralDept: colData.referralDept,
            },
            facilityMasterList,
            ss,
            ledgerCache
          );

          if (dup.isDuplicate) {
            const dupId = dup.kintoneRecordId || 'ID不明';
            let dupStatus;
            let dupNote = '';
            if (dup.duplicateKind === 'same_day_other_dept') {
              dupStatus = `${S.SAME_DAY_OTHER_DEPT_PREFIX}（kintone#${dupId}）`;
              dupNote = `既存 kintone#${dupId} と基本キーは一致しましたが、異なる項目（${dup.differingFields.join('・')}）があるため同日別科候補として停止しました（月次一括除外の対象外）。`;
            } else {
              dupStatus = `${S.DUPLICATE_PREFIX}（既存: kintone#${dupId}）`;
              if (dup.duplicateKind === 'duplicate_partial_blank') {
                dupNote = `${PARTIAL_BLANK_REVIEW_MARKER} 既存 kintone#${dupId} と基本キーは一致しましたが、比較項目（${dup.oneSideBlankFields.join('・')}）の片方が空欄のため月次一括除外の対象外です。内容を確認してください。`;
              }
            }
            setStatusCell(colData.colNumber, dupStatus, dupNote);
            colData.syncStatus = dupStatus;
            colData._isDuplicateBlocked = true;
          } else {
            const batchDup = findLeftBatchDuplicate(colData, leftNewRegisterCols, ledgerCache);
            if (batchDup.found) {
              const conflictLetter = columnNumberToLetter(batchDup.conflictColNumber);
              let dupStatus;
              let dupNote = '';
              if (batchDup.duplicateKind === 'same_day_other_dept') {
                dupStatus = `${S.BATCH_OTHER_DEPT_PREFIX}（${conflictLetter}列）`;
                dupNote = `${conflictLetter}列と基本キーは一致しましたが、異なる項目（${batchDup.differingFields.join('・')}）があるため同日別科候補として停止しました（月次一括除外の対象外）。`;
              } else {
                dupStatus = `${S.BATCH_DUPLICATE_PREFIX}（${conflictLetter}列と重複）`;
                if (batchDup.duplicateKind === 'duplicate_partial_blank') {
                  dupNote = `${PARTIAL_BLANK_REVIEW_MARKER} ${conflictLetter}列と基本キーは一致しましたが、比較項目（${batchDup.oneSideBlankFields.join('・')}）の片方が空欄のため月次一括除外の対象外です。内容を確認してください。`;
                }
              }
              setStatusCell(colData.colNumber, dupStatus, dupNote);
              colData.syncStatus = dupStatus;
              colData._isDuplicateBlocked = true;
            }
          }
        }
        leftNewRegisterCols.push(colData);
      }

      // 同一消込先ID競合チェック（返書・後方共通。重複で止まらなかった列のみ対象、🔓重複確認済であっても絶対にバイパスしない）
      const isReplyOrBackward =
        colData.phase === SANTE_CONFIG.PHASES.REPLY ||
        colData.phase === SANTE_CONFIG.PHASES.BACKWARD;
      const isAlreadyRepliedByNote = String(colData.row18Note || '').includes('[消込完了]');
      if (
        !colData._isDuplicateBlocked &&
        isReplyOrBackward &&
        !isAlreadyRepliedByNote &&
        parsedManualTarget &&
        parsedManualTarget.kintoneRecordId
      ) {
        const tid = parsedManualTarget.kintoneRecordId;
        if (seenTargetRecordIdToCol.has(tid)) {
          const firstLetter = columnNumberToLetter(seenTargetRecordIdToCol.get(tid));
          const conflictStatus = `${S.TARGET_ID_CONFLICT_PREFIX}（${firstLetter}列と競合）`;
          setStatusCell(
            colData.colNumber,
            conflictStatus,
            `${firstLetter}列と同じ消込先（kintone#${tid}）を指しています。競合を解消するまで自動消込を停止します（🔓重複ガード解除では通せません）。`
          );
          inputSheet
            .getRange(rows.TARGET_RECORD_INFO, colData.colNumber)
            .setBackground(TARGET_WARNING_BG)
            .setNote(
              `⚠ ${firstLetter}列と同じ消込先（kintone#${tid}）を指しています。後の返書日で上書きされるのを防ぐため自動消込を停止しました（🔓重複ガード解除では通せません）。`
            );
          colData.syncStatus = conflictStatus;
          colData._isConflictBlocked = true;
          return;
        }
        seenTargetRecordIdToCol.set(tid, colData.colNumber);
      }
    });

    // =========================================================================
    // Step 1: 第一報（受診・入院報告書）Googleドキュメント生成
    // （15行目 TRUE かつ 16行目が空欄の列。270秒超過時はドキュメント生成前に安全中断し、
    //  作成済みURLは都度16行目へ記録するため再開時に同じドキュメントを作り直さない）
    // =========================================================================
    const docCandidateCols = columns.filter(
      (colData) =>
        Boolean(colData.phase) &&
        !isExcludedNoRegisterPhase(colData.phase) &&
        Boolean(colData.visitDate) &&
        !colData._isDuplicateBlocked &&
        !colData._isConflictBlocked &&
        !colData._isUncertainBlocked &&
        !colData._skipBatchRegister &&
        !colData._alreadySynced &&
        colData.needFirstReport &&
        !colData.reportDocUrl
    );

    for (let dIdx = 0; dIdx < docCandidateCols.length; dIdx++) {
      if (isTimeExceeded()) {
        interrupted = true;
        interruptedPhase = 'first_report';
        break;
      }
      const colData = docCandidateCols[dIdx];
      const docResult = generateFirstReportDoc(colData, facilityMasterList);
      colData.reportDocUrl = docResult.docUrl;

      inputSheet.getRange(rows.REPORT_DOC_URL, colData.colNumber).setValue(docResult.docUrl);
      if (
        colData.syncStatus !== S.SYNCED &&
        colData.syncStatus !== S.DUPLICATE_UNLOCKED &&
        colData.syncStatus !== S.POSTED_AWAITING_REPLY_PUT
      ) {
        inputSheet
          .getRange(statusRow, colData.colNumber)
          .setValue(S.DOC_READY)
          .setBackground(getInputStatusCellBackground(S.DOC_READY));
        colData.syncStatus = S.DOC_READY;
      }
      docsGenerated++;
      flushSafe();
    }

    // =========================================================================
    // Step 2: kintone（アプリB / ID: 195）への100件チャンク単位POSTと台帳追記・入力列記録
    // （チャンク成功のたびに onChunkSuccess で台帳追記＋入力列記録を完結させ、
    //  270秒超過時は次チャンク開始前に安全中断する）
    // =========================================================================
    const postCandidateCols = columns.filter((colData) => {
      if (
        colData._isDuplicateBlocked ||
        colData._isConflictBlocked ||
        colData._isUncertainBlocked ||
        colData._skipBatchRegister ||
        colData._alreadySynced ||
        colData._alreadyPosted ||
        colData.syncStatus === S.SYNCED ||
        colData.syncStatus === S.EXCLUDED_DONE ||
        colData.syncStatus === S.POSTED_AWAITING_REPLY_PUT ||
        colData.syncStatus === S.PHASE_UNRESOLVED ||
        colData.syncStatus === S.VISIT_DATE_UNRESOLVED ||
        colData.syncStatus === S.REPLY_CANDIDATE_REVIEW ||
        colData.syncStatus === S.TRANSMISSION_UNCERTAIN ||
        colData.syncStatus.startsWith(S.DUPLICATE_PREFIX) ||
        colData.syncStatus.startsWith(S.SAME_DAY_OTHER_DEPT_PREFIX) ||
        colData.syncStatus.startsWith(S.BATCH_DUPLICATE_PREFIX) ||
        colData.syncStatus.startsWith(S.BATCH_OTHER_DEPT_PREFIX) ||
        colData.syncStatus.startsWith(S.TARGET_ID_CONFLICT_PREFIX) ||
        !colData.visitDate
      ) {
        return false;
      }
      return (
        colData.phase === SANTE_CONFIG.PHASES.FORWARD ||
        colData.phase === SANTE_CONFIG.PHASES.BACKWARD
      );
    });

    if (!interrupted && postCandidateCols.length > 0) {
      const nowStr = formatDateTimeNow();
      const postRecordsPayload = postCandidateCols.map((colData) => {
        const resolved = ledgerCache.resolveFacilityCached(colData.facilityName);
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

        const parsedBackwardTarget =
          colData.phase === SANTE_CONFIG.PHASES.BACKWARD
            ? parseTargetRecordInfo(colData.targetRecordInfo)
            : null;
        const hasPendingReplyPut = Boolean(
          parsedBackwardTarget &&
            parsedBackwardTarget.kintoneRecordId &&
            !String(colData.row18Note || '').includes('[消込完了]')
        );
        colData._hasPendingReplyPut = hasPendingReplyPut;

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

      // 100件チャンクごとに「kintone POST → 台帳追記 → 入力列へ反映済み記録」を完結させる
      const postResponse = postRecordsToKintoneBatch(postRecordsPayload, {
        chunkSize: opts.chunkSize,
        shouldStartNextChunk: () => !isTimeExceeded(),
        onChunkSuccess: (chunk, chunkIds) => {
          try {
            const chunkLedgerRows = chunk.map((item, idx) => ({
              ...item,
              kintoneRecordId: chunkIds[idx] || '',
            }));
            appendRecordsToLedger(chunkLedgerRows, ss);

            if (chunk.length > 0) {
              let minCol = chunk[0]._colData.colNumber;
              let maxCol = minCol;
              chunk.forEach((item) => {
                const c = item._colData.colNumber;
                if (c < minCol) minCol = c;
                if (c > maxCol) maxCol = c;
              });
              const spanCols = maxCol - minCol + 1;

              const visitRange = inputSheet.getRange(rows.VISIT_DATE, minCol, 1, spanCols);
              const statusRange = inputSheet.getRange(statusRow, minCol, 1, spanCols);
              const visitNotes = visitRange.getNotes();
              const statusValues = statusRange.getValues();
              const statusBgs = statusRange.getBackgrounds();
              const statusNotes = statusRange.getNotes();

              const pendingUpdates = [];
              chunk.forEach((item, idx) => {
                const colData = item._colData;
                const colNum = colData.colNumber;
                const colOffset = colNum - minCol;
                const recId = chunkIds[idx] || '';

                const visitNote = `kintone登録済: レコードID #${recId} (${nowStr})`;
                visitNotes[0][colOffset] = visitNote;

                if (colData._hasPendingReplyPut) {
                  // 消込先がある後方（逆紹介）列は、返書消込PUT完了まで完了扱い・自動クリア対象にしない
                  const awaitStatus = S.POSTED_AWAITING_REPLY_PUT;
                  statusValues[0][colOffset] = awaitStatus;
                  statusBgs[0][colOffset] = getInputStatusCellBackground(awaitStatus);
                  statusNotes[0][colOffset] = '';
                  pendingUpdates.push({
                    colData: colData,
                    colNum: colNum,
                    visitNote: visitNote,
                    syncStatus: awaitStatus,
                    addSynced: false,
                  });
                } else {
                  statusValues[0][colOffset] = S.SYNCED;
                  statusBgs[0][colOffset] = '#d9ead3';
                  statusNotes[0][colOffset] = '';
                  pendingUpdates.push({
                    colData: colData,
                    colNum: colNum,
                    visitNote: visitNote,
                    syncStatus: S.SYNCED,
                    addSynced: item._matchType !== 'partial',
                  });
                }
              });

              visitRange.setNotes(visitNotes);
              statusRange.setValues(statusValues);
              statusRange.setBackgrounds(statusBgs);
              statusRange.setNotes(statusNotes);

              pendingUpdates.forEach((u) => {
                u.colData.row5Note = u.visitNote;
                u.colData._alreadyPosted = true;
                u.colData.syncStatus = u.syncStatus;
                if (u.addSynced) {
                  syncedColNumbersSet.add(u.colNum);
                }
              });
            }

            kintonePosted += chunk.length;
            flushSafe();
          } catch (_) {
            const postReflectErr = new Error(
              `kintoneへの新規登録(POST)後に台帳または入力列への反映が完了しませんでした（対象: ${chunk.length}件）。自動再送していません。再実行の前に kintone と年度別連携台帳を確認してください。`
            );
            postReflectErr.isUncertainResult = true;
            postReflectErr.isPostSendReflectionError = true;
            postReflectErr.kintoneOperation = 'post';
            postReflectErr.failedChunk = chunk;
            throw postReflectErr;
          }
        },
      });

      if (postResponse.interrupted) {
        interrupted = true;
        interruptedPhase = 'post';
      }
    }

    // =========================================================================
    // Step 3: kintone（アプリB）への100件チャンク単位PUT（返書日消込）と年度別台帳更新
    // （チャンクごとに kintone PUT と台帳更新・入力列記録を完結させ、270秒超過時は安全中断）
    // =========================================================================
    const putCandidateItems = [];
    columns.forEach((colData) => {
      if (
        colData._isDuplicateBlocked ||
        colData._isConflictBlocked ||
        colData._isUncertainBlocked ||
        colData._skipBatchRegister ||
        colData._alreadySynced
      ) {
        return;
      }
      if (
        colData.phase !== SANTE_CONFIG.PHASES.REPLY &&
        colData.phase !== SANTE_CONFIG.PHASES.BACKWARD
      ) {
        return;
      }
      if (!colData.visitDate) return;

      // 返書列についても10行目の施設名警告メモ（partial / none / 一致時クリア）を最新化
      if (!interrupted && colData.phase === SANTE_CONFIG.PHASES.REPLY) {
        const replyResolved = ledgerCache.resolveFacilityCached(colData.facilityName);
        applyFacilityResolutionToCell(
          inputSheet.getRange(rows.FACILITY_NAME, colData.colNumber),
          colData,
          replyResolved
        );
      }

      if (!colData.targetRecordInfo) return;

      const targetCellNote = inputSheet
        .getRange(rows.TARGET_RECORD_INFO, colData.colNumber)
        .getNote();
      if (targetCellNote && targetCellNote.includes('[消込完了]')) {
        return;
      }

      const parsedTarget = parseTargetRecordInfo(colData.targetRecordInfo);
      if (!parsedTarget || !parsedTarget.kintoneRecordId) return;

      // 前回のPUT後に台帳更新まで完了し入力列記録のみ失敗していた場合は自動再PUTを抑止する
      if (typeof ledgerCache.findByKintoneRecordId === 'function') {
        const existingTargetRec = ledgerCache.findByKintoneRecordId(
          parsedTarget.kintoneRecordId,
          colData.visitDate
        );
        if (
          existingTargetRec &&
          existingTargetRec.replyStatus === SANTE_CONFIG.REPLY_STATUS.COMPLETED &&
          existingTargetRec.replyDate === colData.visitDate
        ) {
          const alreadyNote =
            'kintoneへの送信後に台帳更新まで完了し入力列への反映が未完了の可能性があります。二重更新防止のため自動再送していません。再実行の前に kintone（App 195）と年度別連携台帳を確認してください。';
          setStatusCell(colData.colNumber, S.TRANSMISSION_UNCERTAIN, alreadyNote);
          colData.syncStatus = S.TRANSMISSION_UNCERTAIN;
          colData._isUncertainBlocked = true;
          return;
        }
      }

      putCandidateItems.push({
        colData: colData,
        kintoneRecordId: parsedTarget.kintoneRecordId,
        ledgerRowNumber: parsedTarget.ledgerRowNumber,
        fiscalYear: parsedTarget.fiscalYear,
        replyDate: colData.visitDate,
      });
    });

    if (!interrupted && putCandidateItems.length > 0) {
      const nowStr = formatDateTimeNow();
      const putResult = putReplyDatesToKintoneBatch(
        putCandidateItems.map((item) => ({
          ...item,
          replyStatus: SANTE_CONFIG.REPLY_STATUS.COMPLETED,
        })),
        {
          chunkSize: opts.chunkSize,
          shouldStartNextChunk: () => !isTimeExceeded(),
          onChunkSuccess: (chunk) => {
            try {
              ledgerUpdated += updateLedgerReplyRecords(chunk, ss);

              if (chunk.length > 0) {
                let minCol = chunk[0].colData.colNumber;
                let maxCol = minCol;
                chunk.forEach((item) => {
                  const c = item.colData.colNumber;
                  if (c < minCol) minCol = c;
                  if (c > maxCol) maxCol = c;
                });
                const spanCols = maxCol - minCol + 1;

                const targetRange = inputSheet.getRange(rows.TARGET_RECORD_INFO, minCol, 1, spanCols);
                const statusRange = inputSheet.getRange(statusRow, minCol, 1, spanCols);
                const targetNotes = targetRange.getNotes();
                const targetBgs = targetRange.getBackgrounds();
                const statusValues = statusRange.getValues();
                const statusBgs = statusRange.getBackgrounds();
                const statusNotes = statusRange.getNotes();

                const pendingUpdates = [];
                chunk.forEach((item) => {
                  const colNum = item.colData.colNumber;
                  const colOffset = colNum - minCol;
                  const prevNote = targetNotes[0][colOffset] || '';
                  const nextTargetNote = `${prevNote ? prevNote + '\n' : ''}[消込完了] kintone#${item.kintoneRecordId} / 返書日:${item.replyDate} (${nowStr})`;

                  targetNotes[0][colOffset] = nextTargetNote;
                  targetBgs[0][colOffset] = null;

                  statusValues[0][colOffset] = S.SYNCED;
                  statusBgs[0][colOffset] = '#d9ead3';
                  statusNotes[0][colOffset] = '';

                  const resolvedFacility = ledgerCache.resolveFacilityCached(item.colData.facilityName);
                  pendingUpdates.push({
                    colData: item.colData,
                    colNum: colNum,
                    nextTargetNote: nextTargetNote,
                    addSynced: resolvedFacility.matchType !== 'partial',
                  });
                });

                targetRange.setNotes(targetNotes);
                targetRange.setBackgrounds(targetBgs);
                statusRange.setValues(statusValues);
                statusRange.setBackgrounds(statusBgs);
                statusRange.setNotes(statusNotes);

                pendingUpdates.forEach((u) => {
                  u.colData.row18Note = u.nextTargetNote;
                  u.colData.syncStatus = S.SYNCED;
                  if (u.addSynced) {
                    syncedColNumbersSet.add(u.colNum);
                  }
                });
              }

              kintonePutUpdated += chunk.length;
              flushSafe();
            } catch (_) {
              const putReflectErr = new Error(
                `kintoneへの返書消込(PUT)後に台帳または入力列への反映が完了しませんでした（対象: ${chunk.length}件）。自動再送していません。再実行の前に kintone と年度別連携台帳を確認してください。`
              );
              putReflectErr.isUncertainResult = true;
              putReflectErr.isPostSendReflectionError = true;
              putReflectErr.kintoneOperation = 'put';
              putReflectErr.failedChunk = chunk;
              throw putReflectErr;
            }
          },
        }
      );

      if (putResult.interrupted) {
        interrupted = true;
        interruptedPhase = 'put';
      }
    }

    // 270秒超過による安全中断時は、完了列の自動クリアを行わず処理済／残り件数を通知して終了する
    if (interrupted) {
      const remainingPostCount = Math.max(0, postCandidateCols.length - kintonePosted);
      const remainingPutCount = Math.max(0, putCandidateItems.length - kintonePutUpdated);
      const remainingDocCount =
        interruptedPhase === 'first_report'
          ? Math.max(0, docCandidateCols.length - docsGenerated)
          : 0;
      const processedCount = kintonePosted + kintonePutUpdated;
      const remainingCount = remainingPostCount + remainingPutCount + remainingDocCount;

      const pauseMsg = `実行時間上限（270秒）に近づいたため安全な区切りで中断しました（今回処理済: ${processedCount}件〔第一報:${docsGenerated}件 / POST:${kintonePosted}件 / PUT:${kintonePutUpdated}件〕 / 残り: ${remainingCount}件）。もう一度「🚀 一括実行」を実行すると、反映済みの列をスキップして続きから再開します。`;
      Logger.log(`[270秒安全中断] phase=${interruptedPhase} processed=${processedCount} remaining=${remainingCount}`);
      ss.toast(pauseMsg, '⏸ SANTE-BRIDGE 安全中断（再開可）', 10);
      notifySlackMilestone('地域連携バッチ処理 安全中断（270秒境界）', pauseMsg, {
        中断フェーズ: interruptedPhase,
        今回処理済: `${processedCount}件`,
        残り件数: `${remainingCount}件`,
      });

      return {
        docsGenerated,
        kintonePosted,
        kintonePutUpdated,
        ledgerUpdated,
        autoClearedCount: 0,
        interrupted: true,
        interruptedPhase: interruptedPhase,
        processedCount: processedCount,
        remainingCount: remainingCount,
      };
    }

    // 再開実行で前回までに反映完了していた列（✅ kintone反映済〔部分一致以外〕および ✅ 登録対象外（完了））も一括クリア対象へ含める
    columns.forEach((colData) => {
      if (!colData._alreadySynced) return;
      if (colData.syncStatus === S.SYNCED) {
        const resolved = ledgerCache.resolveFacilityCached(colData.facilityName);
        if (resolved.matchType !== 'partial') {
          syncedColNumbersSet.add(colData.colNumber);
        }
      } else if (
        colData.syncStatus === S.EXCLUDED_DONE &&
        isExcludedNoRegisterPhase(colData.phase)
      ) {
        syncedColNumbersSet.add(colData.colNumber);
      }
    });

    // Step 4: 完了した列と C2:C3 を自動クリアし、未処理列を左詰め整理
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

    // 完了通知（トースト ＆ Slack通知。患者情報は含めない）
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
      interrupted: false,
      interruptedPhase: '',
      processedCount: kintonePosted + kintonePutUpdated,
      remainingCount: 0,
    };
  } catch (err) {
    // 送信結果が未確認のまま失敗したチャンク（通信エラー・5xx等）および
    // kintone送信成功後に台帳または入力列への反映が失敗したチャンクは自動再送せず、入力列へ要確認表示を残す
    if (err && err.isUncertainResult && Array.isArray(err.failedChunk)) {
      const isPostSendReflection = Boolean(err.isPostSendReflectionError);
      const uncertainNote = isPostSendReflection
        ? 'kintoneへの送信後に台帳または入力列への反映が完了しませんでした。二重登録・重複更新防止のため自動再送していません。再実行の前に kintone（App 195）と年度別連携台帳を確認してください。'
        : '通信エラー等によりkintoneへの送信結果が未確認です。二重登録防止のため自動再送していません。再実行の前に kintone（App 195）と年度別連携台帳で登録／更新有無を確認してください。';
      err.failedChunk.forEach((item) => {
        const colData = item && (item._colData || item.colData);
        if (!colData || !colData.colNumber) return;
        try {
          const stCell = inputSheet.getRange(statusRow, colData.colNumber);
          try {
            stCell.setValue(S.TRANSMISSION_UNCERTAIN);
          } catch (_) {}
          try {
            stCell.setBackground(getInputStatusCellBackground(S.TRANSMISSION_UNCERTAIN));
          } catch (_) {}
          try {
            stCell.setNote(uncertainNote);
          } catch (_) {}
        } catch (_) {}
        colData.syncStatus = S.TRANSMISSION_UNCERTAIN;
      });
      try {
        flushSafe();
      } catch (_) {}

      const uncertainMsg = isPostSendReflection
        ? `kintoneへの送信後に台帳または入力列への反映が完了しなかったチャンク（${err.failedChunk.length}件）が発生したため停止しました。自動再送していません。再実行の前に kintone と年度別連携台帳を確認してください。`
        : `kintone送信結果が未確認のチャンク（${err.failedChunk.length}件）が発生したため停止しました。自動再送していません。再実行の前に kintone と年度別連携台帳を確認してください。`;
      Logger.log(
        `[送信結果未確認停止] operation=${err.kintoneOperation || 'unknown'} reason=${isPostSendReflection ? 'post_send_reflection_error' : 'transmission_uncertain'} chunkSize=${err.failedChunk.length}`
      );
      notifySlackError(
        isPostSendReflection
          ? '一括処理 (executeBatchProcess) 送信後の台帳/入力列反映失敗による停止'
          : '一括処理 (executeBatchProcess) 送信結果未確認による停止',
        uncertainMsg,
        {
          totalColumns: String(columns.length),
          failedChunkSize: String(err.failedChunk.length),
          kintonePosted: String(kintonePosted),
          kintonePutUpdated: String(kintonePutUpdated),
          ledgerUpdated: String(ledgerUpdated),
        },
        { includeStack: false }
      );
      ss.toast(uncertainMsg, '🚨 送信結果未確認（要確認）', 12);
      throw err;
    }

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

  const S = SANTE_CONFIG.COLUMN_SYNC_STATUS;
  const facilityMasterList = loadFacilityMasterList(ss);
  const columns = readAllInputColumns(inputSheet);
  const rows = SANTE_CONFIG.INPUT_LAYOUT.ROWS;
  let count = 0;

  columns.forEach((colData) => {
    const st = String(colData.syncStatus || '').trim();
    if (
      !colData.phase ||
      isExcludedNoRegisterPhase(colData.phase) ||
      !colData.visitDate ||
      st.startsWith(S.DUPLICATE_PREFIX) ||
      st.startsWith(S.SAME_DAY_OTHER_DEPT_PREFIX) ||
      st.startsWith(S.BATCH_DUPLICATE_PREFIX) ||
      st.startsWith(S.BATCH_OTHER_DEPT_PREFIX) ||
      st.startsWith(S.TARGET_ID_CONFLICT_PREFIX) ||
      st === S.TRANSMISSION_UNCERTAIN ||
      st === S.REPLY_CANDIDATE_REVIEW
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
 * メニュー用補助関数: 現在入力シートに展開されている全列に対して、
 * 施設名寄せ・担当医師警告・重複ガード（台帳＋バッチ内＋同日別科＋解除ハッシュ検証）・
 * 5重ロック照合（複数候補停止・既消込済厳格判定・同一読込内前方検出・同一消込先ID競合）を
 * 2次元配列バッチ処理＋台帳キャッシュで一括再実行する
 *
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet=} ssArg
 * @return {{matchedCount: number, totalColumns: number}}
 */
function reRunFiveLockMatchingForAllColumns(ssArg) {
  const ss = ssArg || SpreadsheetApp.getActiveSpreadsheet();
  const inputSheet = ss.getSheetByName(SANTE_CONFIG.SHEETS.INPUT);
  if (!inputSheet) return { matchedCount: 0, totalColumns: 0 };

  const startCol = SANTE_CONFIG.INPUT_LAYOUT.DATA_START_COL;
  const lastCol = inputSheet.getLastColumn();
  if (lastCol < startCol) {
    ss.toast('再照合対象の列がありません。', '🔍 5重ロック再照合', 4);
    return { matchedCount: 0, totalColumns: 0 };
  }

  const facilityMasterList = loadFacilityMasterList(ss);
  const ledgerCache = createLedgerLookupCache(ss, facilityMasterList);
  const columns = readAllInputColumns(inputSheet);
  if (columns.length === 0) {
    ss.toast('再照合対象の列がありません。', '🔍 5重ロック再照合', 4);
    return { matchedCount: 0, totalColumns: 0 };
  }

  const numSpanCols = lastCol - startCol + 1;
  const statusRow = SANTE_CONFIG.INPUT_LAYOUT.STATUS_ROW;
  const totalRows = SANTE_CONFIG.INPUT_LAYOUT.ROW_END - statusRow + 1; // 4〜20行目 (17行)
  const rows = SANTE_CONFIG.INPUT_LAYOUT.ROWS;

  const fullRange = inputSheet.getRange(statusRow, startCol, totalRows, numSpanCols);
  const values2D = fullRange.getValues();
  const notes2D = fullRange.getNotes();
  const backgrounds2D =
    typeof fullRange.getBackgrounds === 'function'
      ? fullRange.getBackgrounds()
      : Array.from({ length: totalRows }, () => new Array(numSpanCols).fill(null));

  const facilityOffset = rows.FACILITY_NAME - statusRow;
  const ourDoctorOffset = rows.OUR_DOCTOR - statusRow;
  const targetOffset = rows.TARGET_RECORD_INFO - statusRow;

  // 各列の既存背景色（14行目・18行目）を引き継いでからメモリ一括評価
  columns.forEach((col) => {
    const cIdx = col.colNumber - startCol;
    const bg14 = String(backgrounds2D[ourDoctorOffset][cIdx] || '').trim();
    const bg18 = String(backgrounds2D[targetOffset][cIdx] || '').trim();
    col.row14Bg = bg14 && bg14.toLowerCase() !== '#ffffff' ? bg14 : null;
    col.row18Bg = bg18 && bg18.toLowerCase() !== '#ffffff' ? bg18 : null;
  });

  const evalRes = evaluateColumnsMatchingAndGuards(
    columns,
    0,
    facilityMasterList,
    ss,
    ledgerCache,
    { mode: 'rerun' }
  );

  // 評価結果を2次元配列へ一括反映して書き込み
  columns.forEach((col) => {
    const cIdx = col.colNumber - startCol;
    values2D[0][cIdx] = col.syncStatus;
    values2D[facilityOffset][cIdx] = col.facilityName;
    values2D[targetOffset][cIdx] = col.targetRecordInfo;

    notes2D[0][cIdx] = col.row4Note || '';
    notes2D[facilityOffset][cIdx] = col.row10Note || '';
    notes2D[ourDoctorOffset][cIdx] = col.row14Note || '';
    notes2D[targetOffset][cIdx] = col.row18Note || '';

    backgrounds2D[0][cIdx] = getInputStatusCellBackground(col.syncStatus);
    backgrounds2D[ourDoctorOffset][cIdx] = col.row14Bg || null;
    backgrounds2D[targetOffset][cIdx] = col.row18Bg || null;
  });

  fullRange.setValues(values2D);
  fullRange.setNotes(notes2D);
  if (typeof fullRange.setBackgrounds === 'function') {
    fullRange.setBackgrounds(backgrounds2D);
  }

  ss.toast(`全列の再照合が完了しました（ヒット: ${evalRes.matchedCount}件）`, '🔍 5重ロック再照合完了', 6);
  return { matchedCount: evalRes.matchedCount, totalColumns: columns.length };
}

/**
 * メニュー「🏥 SANTE-BRIDGE 連携メニュー ＞ 🔓 選択列の重複ガードを解除（登録許可）」:
 * 選択されている列の4行目を「🔓 重複確認済（登録許可）」へ切り替え、
 * 解除時点の列内容の不可逆ハッシュ（[UNLOCK_HASH:...]・PHI非含有）を4行目メモへ保存する。
 * ※対象は「⛔ 重複検出」「⚠ 同日別科の既存あり」「⛔ バッチ内重複」「⚠ バッチ内同日別科」のみ。
 * ※「⚠ 同一消込先ID重複」は絶対に解除できない。
 *
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet=} ssArg
 * @param {Array<number>=} optionalColNumbers テスト・直接指定用の1-based列番号配列
 * @return {{unlockedCount: number, unlockedColumns: Array<number>, rejectedConflictColumns: Array<number>, skippedColumns: Array<number>}}
 */
function unlockDuplicateGuardForSelectedColumns(ssArg, optionalColNumbers) {
  const ss = ssArg || SpreadsheetApp.getActiveSpreadsheet();
  const inputSheet = ss.getSheetByName(SANTE_CONFIG.SHEETS.INPUT);
  if (!inputSheet) {
    return {
      unlockedCount: 0,
      unlockedColumns: [],
      rejectedConflictColumns: [],
      skippedColumns: [],
    };
  }

  const startCol = SANTE_CONFIG.INPUT_LAYOUT.DATA_START_COL;
  const statusRow = SANTE_CONFIG.INPUT_LAYOUT.STATUS_ROW;
  const S = SANTE_CONFIG.COLUMN_SYNC_STATUS;

  let targetColNumbers = [];
  if (Array.isArray(optionalColNumbers) && optionalColNumbers.length > 0) {
    targetColNumbers = Array.from(
      new Set(optionalColNumbers.map((n) => Number(n)).filter((n) => n >= startCol))
    ).sort((a, b) => a - b);
  } else {
    const activeSheet =
      typeof ss.getActiveSheet === 'function' ? ss.getActiveSheet() : inputSheet;
    if (activeSheet && activeSheet.getName() !== SANTE_CONFIG.SHEETS.INPUT) {
      ss.toast(
        `シート「${SANTE_CONFIG.SHEETS.INPUT}」上で解除したい列を選択してから実行してください。`,
        '🔓 重複ガード解除',
        6
      );
      return {
        unlockedCount: 0,
        unlockedColumns: [],
        rejectedConflictColumns: [],
        skippedColumns: [],
      };
    }
    const activeRange =
      (activeSheet && typeof activeSheet.getActiveRange === 'function'
        ? activeSheet.getActiveRange()
        : null) ||
      (typeof ss.getActiveRange === 'function' ? ss.getActiveRange() : null);

    if (!activeRange) {
      ss.toast('解除したい患者データの列（C列以降）を選択してから実行してください。', '🔓 重複ガード解除', 6);
      return {
        unlockedCount: 0,
        unlockedColumns: [],
        rejectedConflictColumns: [],
        skippedColumns: [],
      };
    }

    const selStart = activeRange.getColumn();
    const selCount = activeRange.getNumColumns();
    for (let c = selStart; c < selStart + selCount; c++) {
      if (c >= startCol) {
        targetColNumbers.push(c);
      }
    }
  }

  if (targetColNumbers.length === 0) {
    ss.toast('C列以降の患者データ列を選択してから実行してください。', '🔓 重複ガード解除', 6);
    return {
      unlockedCount: 0,
      unlockedColumns: [],
      rejectedConflictColumns: [],
      skippedColumns: [],
    };
  }

  const allColumns = readAllInputColumns(inputSheet);
  const colMap = new Map();
  allColumns.forEach((col) => colMap.set(col.colNumber, col));

  const unlockedColumns = [];
  const rejectedConflictColumns = [];
  const skippedColumns = [];

  targetColNumbers.forEach((colNum) => {
    const colData = colMap.get(colNum);
    if (!colData) {
      skippedColumns.push(colNum);
      return;
    }

    const st = String(colData.syncStatus || '').trim();
    if (st.startsWith(S.TARGET_ID_CONFLICT_PREFIX)) {
      rejectedConflictColumns.push(colNum);
      return;
    }

    if (!isUnlockableDuplicateStatus(st)) {
      skippedColumns.push(colNum);
      return;
    }

    const fingerprint = computeColumnDuplicateFingerprint(colData);
    inputSheet
      .getRange(statusRow, colNum)
      .setValue(S.DUPLICATE_UNLOCKED)
      .setBackground(getInputStatusCellBackground(S.DUPLICATE_UNLOCKED))
      .setNote(buildUnlockNote(fingerprint));
    unlockedColumns.push(colNum);
  });

  if (rejectedConflictColumns.length > 0 && unlockedColumns.length === 0) {
    const letters = rejectedConflictColumns.map((c) => `${columnNumberToLetter(c)}列`).join('・');
    ss.toast(
      `${letters} の「⚠ 同一消込先ID重複」は重複ガード解除（🔓）では通せません。18行目の消込先ID競合を解消してください。`,
      '⚠ 解除不可（消込先ID競合）',
      8
    );
  } else if (unlockedColumns.length > 0) {
    const extraMsg =
      rejectedConflictColumns.length > 0
        ? `（※同一消込先ID重複の ${rejectedConflictColumns.length}列 は解除不可のためスキップ）`
        : '';
    ss.toast(
      `${unlockedColumns.length}列 の重複ガードを解除しました（🔓 重複確認済（登録許可））。内容を編集した場合は解除が自動で無効になります。${extraMsg}`,
      '🔓 重複ガード解除完了',
      8
    );
  } else {
    ss.toast(
      '選択範囲に重複ガード解除の対象列（重複検出・同日別科・バッチ内重複）がありませんでした。',
      'ℹ️ 重複ガード解除',
      6
    );
  }

  return {
    unlockedCount: unlockedColumns.length,
    unlockedColumns: unlockedColumns,
    rejectedConflictColumns: rejectedConflictColumns,
    skippedColumns: skippedColumns,
  };
}

/**
 * メニュー「🏥 SANTE-BRIDGE 連携メニュー ＞ 🧹 重複・既消込済・対象外を一括除外（漏れ分のみ残す）」:
 * 月次の漏れチェックにおいて、以下の安全条件をすべて満たす列のみを確認ダイアログ（SpreadsheetApp.getUi().alert）で
 * 種類別件数を提示したうえで一括除外し、残る漏れ列・要確認列を2D配列バッチ処理でC列から左詰めする。
 *
 * 一括除外の対象（すべて施設マスター部分一致でない列に限る）:
 * 1. ⛔ 重複検出（台帳一致・片方空欄の要確認候補は対象外）
 * 2. ⛔ バッチ内重複（片方空欄の要確認候補は対象外）
 * 3. ✅ 既消込済（作成・送付完了 ＆ 返書日完全一致 ＆ 候補1件の厳格条件を満たしたもの）
 * 4. ⏭ 連携対象外（確認済） および ✅ 登録対象外（完了）
 *
 * 残す列（一括除外しない）:
 * - 新規の漏れ（未連携・第一報作成済・重複確認済(🔓)・返書消込待ち）、返書消込対象、
 *   要確認（同日別科、片方空欄の重複候補、施設部分一致、候補あり、既消込要確認、同一消込先ID重複、
 *   送信結果未確認、📌 消込先なし、フェーズ/受診日未確定）
 *
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet=} ssArg
 * @return {{
 *   excluded: boolean,
 *   excludedCount: number,
 *   remainingCount: number,
 *   counts: {
 *     ledgerDuplicate: number,
 *     batchDuplicate: number,
 *     alreadyReplied: number,
 *     excludedPhase: number
 *   }
 * }}
 */
function excludeMonthlyNonMissingColumns(ssArg) {
  const ss = ssArg || SpreadsheetApp.getActiveSpreadsheet();
  const inputSheet = ss.getSheetByName(SANTE_CONFIG.SHEETS.INPUT);
  const emptyCounts = {
    ledgerDuplicate: 0,
    batchDuplicate: 0,
    alreadyReplied: 0,
    excludedPhase: 0,
  };
  if (!inputSheet) {
    return { excluded: false, excludedCount: 0, remainingCount: 0, counts: emptyCounts };
  }

  const startCol = SANTE_CONFIG.INPUT_LAYOUT.DATA_START_COL;
  const lastCol = inputSheet.getLastColumn();
  if (lastCol < startCol) {
    ss.toast('一括除外の対象となる列はありません。', '🧹 月次一括除外', 5);
    return { excluded: false, excludedCount: 0, remainingCount: 0, counts: emptyCounts };
  }

  const S = SANTE_CONFIG.COLUMN_SYNC_STATUS;
  const facilityMasterList = loadFacilityMasterList(ss);
  const ledgerCache = createLedgerLookupCache(ss, facilityMasterList);
  const columns = readAllInputColumns(inputSheet);

  const counts = { ...emptyCounts };
  const targetColNumbers = [];
  const leftNewRegisterCols = [];

  columns.forEach((colData) => {
    const st = String(colData.syncStatus || '').trim();
    const row4Note = String(colData.row4Note || '');
    const row10Note = String(colData.row10Note || '');
    const isPartialFacility =
      row10Note.includes('施設名が部分一致のみ') ||
      ledgerCache.resolveFacilityCached(colData.facilityName).matchType === 'partial';

    const isNewRegisterPhase =
      colData.phase === SANTE_CONFIG.PHASES.FORWARD ||
      colData.phase === SANTE_CONFIG.PHASES.BACKWARD;

    // 登録対象外フェーズ（確認済・完了）は、現在の8行目の連携フェーズも登録対象外3分類である場合のみ除外可能
    if (st === S.EXCLUDED_PENDING || st === S.EXCLUDED_DONE) {
      if (isExcludedNoRegisterPhase(colData.phase)) {
        counts.excludedPhase++;
        targetColNumbers.push(colData.colNumber);
      } else if (isNewRegisterPhase && colData.visitDate) {
        leftNewRegisterCols.push(colData);
      }
      return;
    }

    // 施設マスター部分一致の列は要確認として必ず残す
    if (isPartialFacility) {
      if (isNewRegisterPhase && colData.visitDate) leftNewRegisterCols.push(colData);
      return;
    }

    // 1. 台帳重複（片方空欄の要確認候補は除外しない）
    if (st.startsWith(S.DUPLICATE_PREFIX)) {
      let isPartialBlankReview = row4Note.includes(PARTIAL_BLANK_REVIEW_MARKER);
      if (!isPartialBlankReview && isNewRegisterPhase && colData.visitDate) {
        const recheckDup = findDuplicateLedgerRecord(colData, facilityMasterList, ss, ledgerCache);
        if (!recheckDup.isDuplicate || recheckDup.duplicateKind !== 'exact_duplicate') {
          isPartialBlankReview = true;
        }
      }
      if (!isPartialBlankReview) {
        counts.ledgerDuplicate++;
        targetColNumbers.push(colData.colNumber);
      }
      if (isNewRegisterPhase && colData.visitDate) leftNewRegisterCols.push(colData);
      return;
    }

    // 2. バッチ内重複（片方空欄の要確認候補は除外しない）
    if (st.startsWith(S.BATCH_DUPLICATE_PREFIX)) {
      let isPartialBlankReview = row4Note.includes(PARTIAL_BLANK_REVIEW_MARKER);
      if (!isPartialBlankReview && isNewRegisterPhase && colData.visitDate) {
        const recheckBatch = findLeftBatchDuplicate(colData, leftNewRegisterCols, ledgerCache);
        if (!recheckBatch.found || recheckBatch.duplicateKind !== 'exact_duplicate') {
          isPartialBlankReview = true;
        }
      }
      if (!isPartialBlankReview) {
        counts.batchDuplicate++;
        targetColNumbers.push(colData.colNumber);
      }
      if (isNewRegisterPhase && colData.visitDate) leftNewRegisterCols.push(colData);
      return;
    }

    // 3. 厳格条件を満たした既消込済返書（作成・送付完了 ＆ 返書日完全一致 ＆ 候補1件のみ）
    if (st.startsWith(S.ALREADY_REPLIED_PREFIX)) {
      let verifiedAutoExclude = true;
      if (colData.phase === SANTE_CONFIG.PHASES.REPLY && colData.visitDate) {
        const closedCheck = findClosedForwardLedgerRecords(
          colData,
          facilityMasterList,
          ss,
          ledgerCache
        );
        const sameBatchFwd = findSameBatchUnregisteredForward(colData, columns, ledgerCache);
        if (!closedCheck.canAutoExclude || sameBatchFwd > 0) {
          verifiedAutoExclude = false;
        }
      } else {
        verifiedAutoExclude = false;
      }
      if (verifiedAutoExclude) {
        counts.alreadyReplied++;
        targetColNumbers.push(colData.colNumber);
      }
      return;
    }

    if (isNewRegisterPhase && colData.visitDate) {
      leftNewRegisterCols.push(colData);
    }
  });

  if (targetColNumbers.length === 0) {
    ss.toast(
      '一括除外の対象列（厳格一致の重複・バッチ内重複・既消込済・連携対象外）はありませんでした。',
      '🧹 月次一括除外',
      6
    );
    return {
      excluded: false,
      excludedCount: 0,
      remainingCount: columns.length,
      counts: counts,
    };
  }

  const numExistingCols = lastCol - startCol + 1;
  const keepColNumbers = collectNonEmptyRemainingColumnIndices(
    inputSheet,
    targetColNumbers,
    numExistingCols
  );

  // 実行前に確認ダイアログ（SpreadsheetApp.getUi().alert のみ・HtmlService不使用・PHI非表示）
  if (typeof SpreadsheetApp !== 'undefined' && SpreadsheetApp.getUi) {
    const ui = SpreadsheetApp.getUi();
    const promptText = [
      '月次チェックの一括除外を実行し、漏れ分・要確認列のみをC列から左詰めして残しますか？',
      '',
      `・⛔ 重複検出（既存台帳と一致）: ${counts.ledgerDuplicate}件`,
      `・⛔ バッチ内重複: ${counts.batchDuplicate}件`,
      `・✅ 既消込済（完了・返書日完全一致・単一候補）: ${counts.alreadyReplied}件`,
      `・⏭ 連携対象外（確認済・完了）: ${counts.excludedPhase}件`,
      `────────────────────`,
      `除外対象合計: ${targetColNumbers.length}列 / シートに残す列（漏れ・要確認等）: ${keepColNumbers.length}列`,
      '',
      '※同日別科・片方空欄の重複候補・部分一致・候補あり・📌 消込先なし等は除外せず残します。',
      '※kintone および年度別連携台帳には一切変更を加えません。',
    ].join('\n');
    const response = ui.alert(
      '🧹 重複・既消込済・対象外の一括除外確認',
      promptText,
      ui.ButtonSet.YES_NO
    );
    if (response !== ui.Button.YES) {
      ss.toast('一括除外をキャンセルしました（シートは変更していません）。', 'ℹ️ キャンセル', 5);
      return {
        excluded: false,
        excludedCount: 0,
        remainingCount: columns.length,
        counts: counts,
      };
    }
  }

  const snapshot = buildRemainingColumns2DSnapshot(inputSheet, keepColNumbers, numExistingCols);
  rewriteRemainingInputColumnsLeft(inputSheet, snapshot, numExistingCols);

  ss.toast(
    `重複・既消込済・対象外 ${targetColNumbers.length}列 を一括除外し、残り ${keepColNumbers.length}列 を左詰め整理しました。`,
    '🧹 一括除外完了',
    6
  );

  return {
    excluded: true,
    excludedCount: targetColNumbers.length,
    remainingCount: keepColNumbers.length,
    counts: counts,
  };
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
 * @param {{skipClear?: boolean}=} options 直前に白紙化済みの範囲に対して再クリアを省く場合は { skipClear: true }
 * @return {number} 実際に適用した列数
 */
function applyCleanStandardInputColumns(inputSheet, startCol, numCols, options) {
  if (!inputSheet || numCols <= 0) return 0;
  const maxCols =
    typeof inputSheet.getMaxColumns === 'function'
      ? inputSheet.getMaxColumns()
      : startCol + numCols - 1;
  const safeNumCols = Math.min(numCols, Math.max(0, maxCols - startCol + 1));
  if (safeNumCols <= 0) return 0;

  const skipClear = Boolean(options && options.skipClear === true);
  if (!skipClear) {
    clearInputColumnRangeCompletely(inputSheet, startCol, safeNumCols);
  }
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
      fontWeights[r][dstIdx] = rawFontWeight || null;

      const rawHAlign = String(allHorizontalAlignments[r][srcIdx] || '').trim();
      horizontalAlignments[r][dstIdx] = rawHAlign || null;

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
    const standardDropdownOffsets = new Set([
      rows.PHASE - statusRow,
      rows.VISIT_TYPE - statusRow,
      rows.OUR_DEPT - statusRow,
      rows.OUR_DOCTOR - statusRow,
      rows.REFERRAL_DEPT - statusRow,
    ]);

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
          if (standardDropdownOffsets.has(r)) {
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
  //    ※手順1で白紙化済みかつ手順2で触っていない空き列のため、再クリアは省略する
  //    ※拡張列（M列以降: col 13〜）は手順1の完全白紙化のまま維持（FALSE残骸・罫線・入力規則ゼロ）
  const standardEndCol = startCol + DEFAULT_INPUT_VALIDATION_COLS - 1; // 12 (L列)
  const emptyStdStartCol = startCol + remCount;
  if (emptyStdStartCol <= standardEndCol) {
    const emptyStdCount = standardEndCol - emptyStdStartCol + 1;
    applyCleanStandardInputColumns(inputSheet, emptyStdStartCol, emptyStdCount, { skipClear: true });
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

const UNMATCHED_NO_FORWARD_STATUS_PREFIX = '📌 消込先なし';
const UNMATCHED_NO_FORWARD_NON_STANDARD_DISPLAY = '📌 消込先なし（標準以外の表示）';

/**
 * 2つのセル値が同一かを比較する（Date は時刻ミリ秒で比較し、null/undefined は空文字とみなす）
 * @param {*} valA
 * @param {*} valB
 * @return {boolean}
 */
function arePinClearCellValuesEqual(valA, valB) {
  const isDateA = valA instanceof Date || Object.prototype.toString.call(valA) === '[object Date]';
  const isDateB = valB instanceof Date || Object.prototype.toString.call(valB) === '[object Date]';
  if (isDateA || isDateB) {
    if (!isDateA || !isDateB) return false;
    const tA = valA.getTime();
    const tB = valB.getTime();
    if (isNaN(tA) && isNaN(tB)) return true;
    return tA === tB;
  }
  const normA = valA === undefined || valA === null ? '' : valA;
  const normB = valB === undefined || valB === null ? '' : valB;
  return normA === normB;
}

/**
 * 「📌 消込先なしの返書列を処理済クリア」の対象スコープ（選択範囲限定 or 入力シート全体）を一度だけ読み取る。
 * - 開いているシートが「紹介・逆紹介入力」で C列以降を含む選択範囲がある場合のみ選択範囲内に対象を限定する（A・B列は無視）。
 * - 離れた複数範囲は getActiveRangeList() が使えれば全範囲を使い、使えなければ getActiveRange() を使う。
 * - 選択なし・A/B列のみの選択・別シート表示時は入力シート全体を対象とする。
 * - 選択状態の読み取りで例外が起きた場合は全体消去に切り替えず ok: false を返す。
 *
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} spreadsheet
 * @param {GoogleAppsScript.Spreadsheet.Sheet} inputSheet
 * @param {number} startCol
 * @return {{ok: boolean, isSelectionScoped: boolean, selectedCols: Set<number>|null}}
 */
function resolvePinClearSelectionScope(spreadsheet, inputSheet, startCol) {
  try {
    if (typeof spreadsheet.getActiveSheet !== 'function') {
      return { ok: true, isSelectionScoped: false, selectedCols: null };
    }
    const activeSheet = spreadsheet.getActiveSheet();
    if (!activeSheet || typeof activeSheet.getName !== 'function') {
      return { ok: true, isSelectionScoped: false, selectedCols: null };
    }
    if (activeSheet.getName() !== SANTE_CONFIG.SHEETS.INPUT) {
      return { ok: true, isSelectionScoped: false, selectedCols: null };
    }

    let ranges = [];
    let rangeList = null;
    if (typeof activeSheet.getActiveRangeList === 'function') {
      rangeList = activeSheet.getActiveRangeList();
    } else if (typeof spreadsheet.getActiveRangeList === 'function') {
      rangeList = spreadsheet.getActiveRangeList();
    }
    if (rangeList && typeof rangeList.getRanges === 'function') {
      const listRanges = rangeList.getRanges();
      if (Array.isArray(listRanges)) {
        ranges = listRanges.filter(Boolean);
      }
    }

    if (ranges.length === 0) {
      let singleRange = null;
      if (typeof activeSheet.getActiveRange === 'function') {
        singleRange = activeSheet.getActiveRange();
      }
      if (!singleRange && typeof spreadsheet.getActiveRange === 'function') {
        singleRange = spreadsheet.getActiveRange();
      }
      if (singleRange) {
        ranges = [singleRange];
      }
    }

    if (ranges.length === 0) {
      return { ok: true, isSelectionScoped: false, selectedCols: null };
    }

    const selectedCols = new Set();
    ranges.forEach((r) => {
      if (!r || typeof r.getColumn !== 'function' || typeof r.getNumColumns !== 'function') {
        return;
      }
      if (typeof r.getSheet === 'function') {
        const rangeSheet = r.getSheet();
        if (
          rangeSheet &&
          typeof rangeSheet.getName === 'function' &&
          rangeSheet.getName() !== SANTE_CONFIG.SHEETS.INPUT
        ) {
          return;
        }
      }
      const colStart = Number(r.getColumn()) || 0;
      const colCount = Number(r.getNumColumns()) || 0;
      for (let c = colStart; c < colStart + colCount; c++) {
        if (c >= startCol) {
          selectedCols.add(c);
        }
      }
    });

    if (selectedCols.size > 0) {
      return { ok: true, isSelectionScoped: true, selectedCols: selectedCols };
    }
    return { ok: true, isSelectionScoped: false, selectedCols: null };
  } catch (_) {
    return { ok: false, isSelectionScoped: false, selectedCols: null };
  }
}

/**
 * 確認ダイアログに表示する対象列一覧行（列記号と安全な4行目ステータスのみ、PHI非出力・省略なし）を作成する
 * @param {Array<{colNumber: number, trimmedStatus: string}>} preSnapshots
 * @return {Array<string>}
 */
function buildPinClearConfirmationTargetLines(preSnapshots) {
  const standardStatus = SANTE_CONFIG.COLUMN_SYNC_STATUS.REPLY_NO_FORWARD;
  const items = preSnapshots.map((snap) => ({
    letter: `${columnNumberToLetter(snap.colNumber)}列`,
    displayStatus:
      snap.trimmedStatus === standardStatus
        ? standardStatus
        : UNMATCHED_NO_FORWARD_NON_STANDARD_DISPLAY,
  }));

  if (items.length <= 20) {
    return items.map((it) => `${it.letter}: ${it.displayStatus}`);
  }

  const grouped = new Map();
  items.forEach((it) => {
    if (!grouped.has(it.displayStatus)) {
      grouped.set(it.displayStatus, []);
    }
    grouped.get(it.displayStatus).push(it.letter);
  });
  const lines = [];
  grouped.forEach((letters, statusLabel) => {
    lines.push(`${statusLabel}（${letters.length}列）: ${letters.join(', ')}`);
  });
  return lines;
}

/**
 * メニュー『📌 消込先なしの返書列を処理済クリア』:
 * 4行目が「📌 消込先なし」で始まる列のみを対象に、選択範囲（入力シートのC列以降選択時は選択範囲内、
 * それ以外は入力シート全体）を判定し、対象列の列記号・ステータス一覧を確認ダイアログ（YES_NO、PHI非出力）で提示する。
 * YES の場合のみ消去直前に4〜20行目の値・メモを再確認し、変更されていない列だけを消去して
 * 残りの列（一部行のみ入力・メモあり列・確認中に変更/追加された列を含む）を2D配列バッチ処理で左詰め整理する
 * （kintone への POST/PUT・台帳追記・C2:C3 の変更は一切行わない）。
 *
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet=} ss
 * @return {{
 *   cleared: boolean,
 *   clearedCount: number,
 *   remainingCount: number,
 *   skippedCount?: number,
 *   skippedColumns?: Array<number>
 * }}
 */
function clearUnmatchedNoForwardReplyColumns(ss) {
  const spreadsheet =
    ss && typeof ss === 'object' && typeof ss.getSheetByName === 'function'
      ? ss
      : typeof SpreadsheetApp !== 'undefined' && typeof SpreadsheetApp.getActiveSpreadsheet === 'function'
        ? SpreadsheetApp.getActiveSpreadsheet()
        : null;
  if (!spreadsheet) {
    return { cleared: false, clearedCount: 0, remainingCount: 0, skippedCount: 0, skippedColumns: [] };
  }

  const inputSheet = spreadsheet.getSheetByName(SANTE_CONFIG.SHEETS.INPUT);
  if (!inputSheet) {
    return { cleared: false, clearedCount: 0, remainingCount: 0, skippedCount: 0, skippedColumns: [] };
  }

  const startCol = SANTE_CONFIG.INPUT_LAYOUT.DATA_START_COL;
  const statusRow = SANTE_CONFIG.INPUT_LAYOUT.STATUS_ROW;
  const totalRows = SANTE_CONFIG.INPUT_LAYOUT.ROW_END - statusRow + 1; // 4〜20行目 (17行)

  const preLastCol = inputSheet.getLastColumn();
  const columns = preLastCol >= startCol ? readAllInputColumns(inputSheet) : [];

  const selectionScope = resolvePinClearSelectionScope(spreadsheet, inputSheet, startCol);
  if (!selectionScope.ok) {
    Logger.log('[消込先なし返書列クリア中止] 選択状態の読み取りに失敗したため中止しました。');
    spreadsheet.toast(
      '選択範囲の読み取りに失敗したため、消込先なし返書列のクリアを中止しました（シートは変更していません）。',
      '⚠️ クリア中止',
      6
    );
    return {
      cleared: false,
      clearedCount: 0,
      remainingCount: columns.length,
      skippedCount: 0,
      skippedColumns: [],
    };
  }

  const allPinCols = columns.filter((colData) =>
    String(colData.syncStatus || '').trim().startsWith(UNMATCHED_NO_FORWARD_STATUS_PREFIX)
  );
  const targetCols = selectionScope.isSelectionScoped
    ? allPinCols.filter((colData) => selectionScope.selectedCols.has(colData.colNumber))
    : allPinCols;

  if (targetCols.length === 0) {
    const emptyMsg = selectionScope.isSelectionScoped
      ? '選択した範囲に、消込先なしの返書列はありません。'
      : '消込先なしの返書列（📌 消込先なし）はありません。';
    spreadsheet.toast(emptyMsg, '📌 返書列クリア', 5);
    return {
      cleared: false,
      clearedCount: 0,
      remainingCount: columns.length,
      skippedCount: 0,
      skippedColumns: [],
    };
  }

  // 確認画面を出す前に、対象列ごとの4〜20行目の値とメモをメモリ内へ控える（ログ出力しない）
  const preNumExistingCols = preLastCol - startCol + 1;
  const preFullRange = inputSheet.getRange(statusRow, startCol, totalRows, preNumExistingCols);
  const preValues = preFullRange.getValues();
  const preNotes =
    typeof preFullRange.getNotes === 'function'
      ? preFullRange.getNotes()
      : Array.from({ length: totalRows }, () => new Array(preNumExistingCols).fill(''));

  const preSnapshots = targetCols.map((colData) => {
    const idx = colData.colNumber - startCol;
    const colValues = [];
    const colNotes = [];
    for (let r = 0; r < totalRows; r++) {
      colValues.push(preValues[r][idx]);
      colNotes.push(String(preNotes[r][idx] || ''));
    }
    const trimmedStatus = String(
      colValues[0] !== undefined && colValues[0] !== null ? colValues[0] : ''
    ).trim();
    return {
      colNumber: colData.colNumber,
      trimmedStatus: trimmedStatus,
      values: colValues,
      notes: colNotes,
    };
  });

  const previewKeepColNumbers = collectNonEmptyRemainingColumnIndices(
    inputSheet,
    preSnapshots.map((s) => s.colNumber),
    preNumExistingCols
  );

  // 確認画面を表示できない場合は消去せずに中止して通知する
  let ui = null;
  try {
    if (typeof SpreadsheetApp !== 'undefined' && typeof SpreadsheetApp.getUi === 'function') {
      ui = SpreadsheetApp.getUi();
    }
  } catch (_) {
    ui = null;
  }
  if (!ui || typeof ui.alert !== 'function' || !ui.ButtonSet || !ui.Button) {
    spreadsheet.toast(
      '確認画面を表示できないため、消込先なし返書列のクリアを中止しました（シートは変更していません）。',
      '⚠️ クリア中止',
      6
    );
    return {
      cleared: false,
      clearedCount: 0,
      remainingCount: columns.length,
      skippedCount: 0,
      skippedColumns: [],
    };
  }

  const scopeLabel = selectionScope.isSelectionScoped
    ? '選択した範囲内の列'
    : '入力シート全体の列';
  const targetListLines = buildPinClearConfirmationTargetLines(preSnapshots);
  const promptText = [
    `【対象範囲】${scopeLabel}`,
    `4行目が「${UNMATCHED_NO_FORWARD_STATUS_PREFIX}」で始まる返書列 ${preSnapshots.length}列 をシートからクリアしますか？`,
    '',
    '【消去対象の列一覧】',
    ...targetListLines,
    '',
    `（残りの未処理列 ${previewKeepColNumbers.length}列 はそのまま左詰め整理されます）`,
    '※18行目のメモを確認し、前方紹介と同時に読み込んだ返書を含まないことを確かめてください。',
    '（※kintone への登録・更新および年度別連携台帳への追記は一切行いません）',
  ].join('\n');

  let response;
  try {
    response = ui.alert(
      '📌 消込先なし返書列のクリア確認',
      promptText,
      ui.ButtonSet.YES_NO
    );
  } catch (_) {
    Logger.log('[消込先なし返書列クリア中止] 確認画面の表示中に例外が発生したため中止しました。');
    spreadsheet.toast(
      '確認画面の表示に失敗したため、消込先なし返書列のクリアを中止しました（シートは変更していません）。',
      '⚠️ クリア中止',
      6
    );
    return {
      cleared: false,
      clearedCount: 0,
      remainingCount: columns.length,
      skippedCount: 0,
      skippedColumns: [],
    };
  }

  if (response !== ui.Button.YES) {
    spreadsheet.toast('消込先なし返書列のクリアをキャンセルしました。', 'ℹ️ キャンセル', 5);
    return {
      cleared: false,
      clearedCount: 0,
      remainingCount: columns.length,
      skippedCount: 0,
      skippedColumns: [],
    };
  }

  // YES 選択後、入力シートの最新状態を再読み取りして確認前の内容と1列ずつ照合する
  let verifiedClearCols = [];
  let skippedCols = [];
  let keepColNumbers = [];
  let postScanCols = 0;
  let snapshot = null;

  try {
    const postLastCol = inputSheet.getLastColumn();
    const postNumExistingCols = postLastCol >= startCol ? postLastCol - startCol + 1 : 0;
    const maxSheetCols =
      typeof inputSheet.getMaxColumns === 'function'
        ? inputSheet.getMaxColumns()
        : Math.max(postLastCol, preLastCol);
    postScanCols = Math.min(
      Math.max(postNumExistingCols, preNumExistingCols),
      Math.max(0, maxSheetCols - startCol + 1)
    );

    let postValues = null;
    let postNotes = null;
    if (postNumExistingCols > 0) {
      const postRange = inputSheet.getRange(statusRow, startCol, totalRows, postNumExistingCols);
      postValues = postRange.getValues();
      postNotes =
        typeof postRange.getNotes === 'function'
          ? postRange.getNotes()
          : Array.from({ length: totalRows }, () => new Array(postNumExistingCols).fill(''));
    }

    preSnapshots.forEach((snap) => {
      const idx = snap.colNumber - startCol;
      if (!postValues || !postNotes || idx < 0 || idx >= postNumExistingCols) {
        skippedCols.push(snap.colNumber);
        return;
      }
      const curStatusTrimmed = String(
        postValues[0][idx] !== undefined && postValues[0][idx] !== null ? postValues[0][idx] : ''
      ).trim();
      if (!curStatusTrimmed.startsWith(UNMATCHED_NO_FORWARD_STATUS_PREFIX)) {
        skippedCols.push(snap.colNumber);
        return;
      }
      if (curStatusTrimmed !== snap.trimmedStatus) {
        skippedCols.push(snap.colNumber);
        return;
      }
      let isIdentical = true;
      for (let r = 0; r < totalRows; r++) {
        if (!arePinClearCellValuesEqual(postValues[r][idx], snap.values[r])) {
          isIdentical = false;
          break;
        }
        if (String(postNotes[r][idx] || '') !== snap.notes[r]) {
          isIdentical = false;
          break;
        }
      }
      if (!isIdentical) {
        skippedCols.push(snap.colNumber);
        return;
      }
      verifiedClearCols.push(snap.colNumber);
    });

    if (verifiedClearCols.length === 0) {
      const latestRemainingCols =
        postScanCols > 0
          ? collectNonEmptyRemainingColumnIndices(inputSheet, [], postScanCols)
          : [];
      const skippedLetters = skippedCols
        .map((c) => `${columnNumberToLetter(c)}列`)
        .join('・');
      spreadsheet.toast(
        `確認中にすべての対象列の内容が変わったため、消去せず中止しました（スキップ ${skippedCols.length}列〔確認前の列記号: ${skippedLetters}〕 / シートは変更していません）。`,
        '⚠️ クリア中止',
        8
      );
      return {
        cleared: false,
        clearedCount: 0,
        remainingCount: latestRemainingCols.length,
        skippedCount: skippedCols.length,
        skippedColumns: skippedCols,
      };
    }

    keepColNumbers = collectNonEmptyRemainingColumnIndices(
      inputSheet,
      verifiedClearCols,
      postScanCols
    );
    snapshot = buildRemainingColumns2DSnapshot(inputSheet, keepColNumbers, postScanCols);
  } catch (_) {
    Logger.log('[消込先なし返書列クリア中止] 消去直前の再読み取りに失敗したため中止しました。');
    spreadsheet.toast(
      '消去直前のシート再読み取りに失敗したため、消込先なし返書列のクリアを中止しました（シートは変更していません）。',
      '⚠️ クリア中止',
      8
    );
    return {
      cleared: false,
      clearedCount: 0,
      remainingCount: columns.length,
      skippedCount: preSnapshots.length,
      skippedColumns: preSnapshots.map((s) => s.colNumber),
    };
  }

  rewriteRemainingInputColumnsLeft(inputSheet, snapshot, postScanCols);

  const skippedNotice =
    skippedCols.length > 0
      ? `（※確認中に変わった ${skippedCols.length}列〔確認前の列記号: ${skippedCols
          .map((c) => `${columnNumberToLetter(c)}列`)
          .join('・')}〕は消去せず残しました）`
      : '';
  spreadsheet.toast(
    `消込先なしの返書列 ${verifiedClearCols.length}列 をクリアし、残り ${keepColNumbers.length}列 を左詰め整理しました。${skippedNotice}`,
    '📌 クリア完了',
    8
  );

  return {
    cleared: true,
    clearedCount: verifiedClearCols.length,
    remainingCount: keepColNumbers.length,
    skippedCount: skippedCols.length,
    skippedColumns: skippedCols,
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
  //    ※手順2で全使用範囲を白紙化済みのため再クリアは省略する
  //    ※拡張列（M列以降）は手順2の完全白紙化のまま維持
  const validatedCols = applyCleanStandardInputColumns(
    inputSheet,
    startCol,
    DEFAULT_INPUT_VALIDATION_COLS,
    { skipClear: true }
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

  // 5. タブ⑤: 📥 大量JSON貼付（月次漏れチェック用）
  getOrCreateBulkJsonInputSheet(ss);

  // 6. タブ⑥: 📖 使い方マニュアル（ないときだけ一番右へ作成・既存時は無変更・タブ切替なし）
  setupManualSheet(ss);

  ss.toast(
    '全タブ（紹介・逆紹介入力 / 📥 大量JSON貼付 / 年度別連携台帳 / 施設マスター / 未返書・FAX未送信一覧 / 使い方マニュアル）の整備が完了しました。',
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
const LEDGER_SYNC_NIGHTLY_TRIGGER_HANDLER = 'runScheduledLedgerSyncNightly';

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
  const requiredPropKeys = new Set([
    propKeysObj.KINTONE_DOMAIN,
    propKeysObj.KINTONE_API_TOKEN,
    propKeysObj.REPORT_TEMPLATE_DOC_ID,
  ]);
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
    const isRequired = requiredPropKeys.has(keyName);
    let status;
    if (!isSet) {
      if (hasDefault) {
        status = '未設定（既定値使用）';
      } else if (isRequired) {
        status = '未設定';
      } else {
        status = '未設定（任意）';
      }
    } else if (isPlaceholder) {
      status = '未設定（仮値）';
    } else {
      status = '設定済';
    }
    return {
      key: keyName,
      configured: isSet && !isPlaceholder,
      isPlaceholder: isPlaceholder,
      required: isRequired,
      hasDefault: hasDefault,
      status: status,
    };
  });

  // 2. 定期トリガー登録件数（重複登録も警告検知。曜日自体はGAS仕様上取得不可）
  const TRIGGER_FETCH_FAILED_STATUS = '取得失敗（権限などを確認）';
  let triggerHandlers = [];
  let triggerFetchFailed = false;
  try {
    if (typeof ScriptApp !== 'undefined' && ScriptApp.getProjectTriggers) {
      triggerHandlers = ScriptApp.getProjectTriggers().map((t) => t.getHandlerFunction());
    } else {
      triggerFetchFailed = true;
    }
  } catch (err) {
    triggerHandlers = [];
    triggerFetchFailed = true;
  }
  const masterSyncCount = triggerHandlers.filter(
    (h) => h === FACILITY_MASTER_SYNC_TRIGGER_HANDLER
  ).length;
  const reminderCount = triggerHandlers.filter(
    (h) => h === 'runScheduledUnrepliedReminder'
  ).length;
  const nightlyLedgerSyncCount = triggerHandlers.filter(
    (h) => h === LEDGER_SYNC_NIGHTLY_TRIGGER_HANDLER
  ).length;

  const hasMasterSyncTriggerOk = !triggerFetchFailed && masterSyncCount === 1;
  let masterSyncTriggerStatus;
  if (triggerFetchFailed) {
    masterSyncTriggerStatus = TRIGGER_FETCH_FAILED_STATUS;
  } else if (masterSyncCount === 0) {
    masterSyncTriggerStatus = '未登録';
  } else if (masterSyncCount === 1) {
    masterSyncTriggerStatus = '登録済（1件）';
  } else {
    masterSyncTriggerStatus = `要確認（重複の可能性・${masterSyncCount}件）`;
  }

  const hasReminderTriggersOk = !triggerFetchFailed && reminderCount === 2;
  let reminderTriggerStatus;
  if (triggerFetchFailed) {
    reminderTriggerStatus = TRIGGER_FETCH_FAILED_STATUS;
  } else if (reminderCount === 0) {
    reminderTriggerStatus = '未登録';
  } else if (reminderCount === 1) {
    reminderTriggerStatus = '要確認（1件のみ・2本不足）';
  } else if (reminderCount === 2) {
    reminderTriggerStatus = '登録済（2件・曜日は未確認）';
  } else {
    reminderTriggerStatus = `要確認（重複の可能性・${reminderCount}件）`;
  }

  const hasNightlyLedgerSyncTriggerOk = !triggerFetchFailed && nightlyLedgerSyncCount <= 1;
  let nightlyLedgerSyncTriggerStatus;
  if (triggerFetchFailed) {
    nightlyLedgerSyncTriggerStatus = TRIGGER_FETCH_FAILED_STATUS;
  } else if (nightlyLedgerSyncCount === 0) {
    nightlyLedgerSyncTriggerStatus = 'OFF（未登録）';
  } else if (nightlyLedgerSyncCount === 1) {
    nightlyLedgerSyncTriggerStatus = 'ON（登録済・1件）';
  } else {
    nightlyLedgerSyncTriggerStatus = `要確認（重複の可能性・${nightlyLedgerSyncCount}件）`;
  }

  const triggers = {
    facilityMasterSync: {
      registered: hasMasterSyncTriggerOk,
      count: masterSyncCount,
      fetchFailed: triggerFetchFailed,
      status: masterSyncTriggerStatus,
    },
    unrepliedReminder: {
      registered: hasReminderTriggersOk,
      count: reminderCount,
      fetchFailed: triggerFetchFailed,
      status: reminderTriggerStatus,
    },
    ledgerSyncNightly: {
      registered: !triggerFetchFailed && nightlyLedgerSyncCount === 1,
      ok: hasNightlyLedgerSyncTriggerOk,
      count: nightlyLedgerSyncCount,
      fetchFailed: triggerFetchFailed,
      status: nightlyLedgerSyncTriggerStatus,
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
  const allTriggersOk =
    hasMasterSyncTriggerOk && hasReminderTriggersOk && hasNightlyLedgerSyncTriggerOk;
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
    `  ・台帳→kintone夜間自動同期 (${LEDGER_SYNC_NIGHTLY_TRIGGER_HANDLER}): ${triggers.ledgerSyncNightly.status}`,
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

// ============================================================================
// 📖 使い方マニュアルタブ 作成・表示・最新版再作成モジュール
// ============================================================================

const SANTE_MANUAL_SPEC_COMMIT = '14b7cf9';
const SANTE_MANUAL_SPEC_SUMMARY = `${SANTE_MANUAL_SPEC_COMMIT} 基準（c0516aa・a65a73f 誤クリア防止反映済＋台帳→kintone手動・夜間自動同期対応版）`;

/**
 * マニュアル本文内で参照するメニュー表示名定数（onOpen の表示名と完全一致させる）
 * ※既存の onOpen のコード行は変更せず、マニュアル生成と自動テストの照合専用として定義する
 */
const SANTE_MANUAL_MENU_LABELS = Object.freeze({
  TOP_MENU: '🏥 SANTE-BRIDGE 連携メニュー',
  MAINTENANCE_SUBMENU: '⚙️ 初期設定・メンテナンス',
  LEDGER_SYNC_SUBMENU: '🔄 台帳→kintone同期',
  MIGRATION_SUBMENU: '🛠️ 返書管理・過去データ移行',
  BATCH_PROCESS: '🚀 一括実行（第一報生成・kintone連携・台帳反映）',
  RERUN_FIVE_LOCK: '🔍 全列の5重ロック再照合',
  CLEAR_COMPLETED: '🧹 送信完了・処理済列のクリア整理',
  LOAD_BULK_JSON: '📥 大量JSONを読み込む（月次チェック・100件超対応）',
  EXCLUDE_MONTHLY: '🧹 重複・既消込済・対象外を一括除外（漏れ分のみ残す）',
  UNLOCK_DUPLICATE: '🔓 選択列の重複ガードを解除（登録許可）',
  FIRST_REPORT_ONLY: '📝 第一報ドキュメントのみ先行生成',
  CLEAR_UNMATCHED_REPLY: '📌 消込先なしの返書列を処理済クリア',
  HEALTH_CHECK: '🩺 システム稼働ヘルスチェック',
  SETUP_ALL_SHEETS: '📋 3タブ初期構築・フォーマット整備',
  SETUP_DASHBOARD: '📋 未返書・FAX未送信一覧シートを作成・更新',
  SORT_LEDGER: '↕️ 連携台帳を受診日昇順に並び替え',
  SYNC_FACILITY_MASTER: '🔄 施設マスターをkintoneから今すぐ同期',
  SETUP_FACILITY_SYNC_TRIGGER: '⏰ 施設マスター自動同期トリガー設定（毎週月曜 3:00）',
  SETUP_REMINDER_TRIGGER: '⏰ 未返書リマインド定期トリガー設定（毎週月・木 9:00）',
  SEND_REMINDER_NOW: '📢 未返書リストを今すぐ通知（LINE WORKS / Slack）',
  RESET_INPUT_ALL: '🔄 入力シートの全リセット（未処理列も消去）',
  CREATE_DEFAULT_TEMPLATE: '📄 第一報Googleドキュメント標準テンプレート生成',
  INIT_SCRIPT_PROPERTIES: '🔑 スクリプトプロパティ初期化',
  TEST_SLACK: '🔔 Slack疎通テスト通知',
  OPEN_OR_CREATE_MANUAL: '📖 使い方マニュアルを作成・表示',
  RECREATE_MANUAL: '📖 使い方マニュアルを最新版で再作成',
  LEDGER_SYNC_FIELDS_CHECK: '🔍 kintone項目定義チェック（読み取り専用）',
  LEDGER_SYNC_PREVIEW: '👀 台帳→kintone差分プレビュー（書き込みなし）',
  LEDGER_SYNC_BASELINE: '📌 同期の基準を作成（一致した行のみ）',
  LEDGER_SYNC_RUN: '🔄 台帳の修正をkintoneへ同期（担当医・返書ステータス・備考）',
  LEDGER_SYNC_NIGHTLY_ON: '🌙 夜間自動同期をON（毎日1時台）',
  LEDGER_SYNC_NIGHTLY_OFF: '🌙 夜間自動同期をOFF',
  MIGRATION_BUILD: '1️⃣ 全月タブ合体＆返書ステータス自動判定シート作成',
  MIGRATION_CSV: '2️⃣ 移行用CSVダウンロード（BOM付UTF-8）',
  MIGRATION_POST: '3️⃣ kintoneアプリBへ一括POST＋年度別台帳反映',
  MIGRATION_RESET: '4️⃣ 移行用シートのリセット（登録済み確認後）',
});

/**
 * マニュアルタブ名を返す
 * @return {string}
 */
function getManualSheetName() {
  return (SANTE_CONFIG.SHEETS && SANTE_CONFIG.SHEETS.MANUAL) || '📖 使い方マニュアル';
}

/**
 * マニュアル再作成時の控えタブ名プレフィックスを返す
 * @return {string}
 */
function getManualBackupSheetPrefix() {
  return `${getManualSheetName()}_旧_`;
}

/**
 * 引数が Spreadsheet オブジェクトかを判定し、それ以外（メニューイベント等）の場合はアクティブスプレッドシートを返す
 * @param {*=} maybeSpreadsheet
 * @return {GoogleAppsScript.Spreadsheet.Spreadsheet|null}
 */
function resolveSpreadsheetArgForManual(maybeSpreadsheet) {
  if (
    maybeSpreadsheet &&
    typeof maybeSpreadsheet === 'object' &&
    typeof maybeSpreadsheet.getSheetByName === 'function'
  ) {
    return maybeSpreadsheet;
  }
  return typeof SpreadsheetApp !== 'undefined' && typeof SpreadsheetApp.getActiveSpreadsheet === 'function'
    ? SpreadsheetApp.getActiveSpreadsheet()
    : null;
}

/**
 * Asia/Tokyo の現在日時から重複しない控えタブ名（📖 使い方マニュアル_旧_YYYYMMDD-HHMM、重複時は -2, -3...）を生成する
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} spreadsheet
 * @param {Date=} nowDate
 * @return {string}
 */
function buildUniqueManualBackupSheetName(spreadsheet, nowDate) {
  const dt = nowDate instanceof Date && !isNaN(nowDate.getTime()) ? nowDate : new Date();
  const stamp = Utilities.formatDate(dt, 'Asia/Tokyo', 'yyyyMMdd-HHmm');
  const baseName = `${getManualBackupSheetPrefix()}${stamp}`;
  if (!spreadsheet.getSheetByName(baseName)) {
    return baseName;
  }
  let seq = 2;
  while (spreadsheet.getSheetByName(`${baseName}-${seq}`)) {
    seq++;
  }
  return `${baseName}-${seq}`;
}

/**
 * マニュアルのセル文字列が数式（=, +, -, @ 始まり）として解釈されないように安全化する
 * @param {string} raw
 * @return {string}
 */
function sanitizeManualPlainText(raw) {
  const text = String(raw !== undefined && raw !== null ? raw : '');
  const trimmed = text.trim();
  if (/^[=+\-@]/.test(trimmed)) {
    return `（記号）${trimmed}`;
  }
  return text;
}

/**
 * 現在の業務仕様（a65a73f 基準＋📌 列の誤クリア防止・控えコピー後始末）に完全対応した「📖 使い方マニュアル」タブの行データを構築する
 * @return {Array<{type: 'title'|'notice'|'section'|'subhead'|'warn'|'danger'|'row', colA: string, colB: string}>}
 */
function buildManualSheetRows() {
  const M = SANTE_MANUAL_MENU_LABELS;
  const SH = SANTE_CONFIG.SHEETS;
  const PH = SANTE_CONFIG.PHASES;
  const S = SANTE_CONFIG.COLUMN_SYNC_STATUS;
  const RS = SANTE_CONFIG.REPLY_STATUS;
  const FS = SANTE_CONFIG.FAX_STATUS;
  const VT = SANTE_CONFIG.VISIT_TYPES;
  const IN = SANTE_CONFIG.INPUT_LAYOUT;
  const ROWS = SANTE_INPUT_ROWS;
  const LABELS = SANTE_INPUT_ROW_LABELS;
  const LEDGER_HEADERS = SANTE_CONFIG.LEDGER_COLUMNS.HEADERS;
  const BULK = SANTE_CONFIG.BULK_JSON_LAYOUT;
  const K = SANTE_CONFIG.KINTONE;
  const manualName = getManualSheetName();
  const backupExample = `${getManualBackupSheetPrefix()}YYYYMMDD-HHMM`;
  const timeBudgetSec = Math.round((SANTE_CONFIG.BATCH_LIMITS.TIME_BUDGET_MS || 270000) / 1000);

  const rows = [];
  const pushRow = (type, colA, colB) => {
    rows.push({
      type: type,
      colA: sanitizeManualPlainText(colA),
      colB: sanitizeManualPlainText(colB),
    });
  };

  // 1〜2行目（固定表示。A1:D5に特定見出し語を置かない）
  pushRow(
    'title',
    `${manualName}（サンテ溝上病院 地域連携室）`,
    `対応バージョン: v${SANTE_CONFIG.VERSION}（仕様基準: ${SANTE_MANUAL_SPEC_SUMMARY}） / このタブは操作説明書です`
  );
  pushRow(
    'notice',
    '更新と控えのルール（必読）',
    `このマニュアルは現在の業務仕様（${SANTE_MANUAL_SPEC_SUMMARY}）に対応しています。すでに「${manualName}」タブがある場合、自動では書き換わりません（メモを書き足しても残ります）。最新版に更新するときはメニュー「${M.TOP_MENU}」→「${M.MAINTENANCE_SUBMENU}」→「${M.RECREATE_MANUAL}」を実行してください。書き換え前に日付付きの控えタブ（${backupExample}）を自動保存します。元に戻したいときは「ファイル → 変更履歴」または控えタブを確認してください。`
  );

  // =========================================================================
  // 1. 目的とシステム全体の流れ・対応バージョン
  // =========================================================================
  pushRow(
    'section',
    '1. 目的とシステム全体の流れ・対応バージョン',
    'このシステムでできること、処理の順番、用語の意味をまとめています。'
  );
  pushRow(
    'row',
    '対応バージョン・更新の仕組み',
    `対応仕様: ${SANTE_MANUAL_SPEC_SUMMARY}（SANTE-BRIDGE v${SANTE_CONFIG.VERSION}）。「${M.SETUP_ALL_SHEETS}」や「${M.OPEN_OR_CREATE_MANUAL}」は、このタブがまだないときだけ新しく作ります。すでにある場合は上書きしないため、最新版へ切り替えるときは「${M.RECREATE_MANUAL}」を使ってください。`
  );
  pushRow(
    'row',
    '全体の流れ',
    `① 病院の Google Workspace の Gemini（Gem）で診療情報提供書 PDF を読み取り、JSON を作ります。\n② JSON を「${SH.INPUT}」の ${IN.PASTE_CELL} セル（100件超の月次チェック等は「${SH.BULK_JSON_INPUT}」の A${BULK.PASTE_START_ROW} 以降）へ貼り付けて展開します。\n③ 展開時に自動で、施設マスター名寄せ・担当医師チェック・重複チェック・返書と後方の「5重ロック照合」が走ります。\n④ 職員が目視確認と必要な修正を行ったあと、「${M.BATCH_PROCESS}」を実行します。\n⑤ 処理結果が kintone（App ${K.DEFAULT_APP_ID}）、年度別連携台帳、第一報の Google ドキュメントに反映され、完了件数（患者情報なし）が Slack に通知されます。未返書と第一報FAX未送信は定期トリガー等で LINE WORKS（詳細）と Slack（件数のみ）にリマインド通知されます。`
  );
  pushRow(
    'row',
    '一括実行の処理順序と範囲',
    `「${M.BATCH_PROCESS}」は次の順番で動きます。\n① 事前確認: 未確定・対象外・重複・同一消込先ID競合・送信結果未確認・解除ハッシュを判定します。\n② 第一報 Google ドキュメント生成: すべてのデータで作るわけではありません。15行目「${LABELS[ROWS.NEED_FIRST_REPORT - IN.ROW_START]}」が ON かつ 16行目「${LABELS[ROWS.REPORT_DOC_URL - IN.ROW_START]}」が空欄の有効列だけ生成します（初期ONになるのは「${PH.FORWARD}」かつ受診日確定かつ「${VT.INPATIENT}」の列のみ。手動で ON/OFF 変更できます）。院内備考（19行目）は外部FAX誤露出防止のため第一報に出力されません。\n③ kintone App ${K.DEFAULT_APP_ID} へ新規登録（POST）→ 年度別連携台帳へ追記 → 入力列へ反映済記録（対象は「${PH.FORWARD}」と「${PH.BACKWARD}」のみ、100件区切りで実行）。\n④ kintone App ${K.DEFAULT_APP_ID} へ返書消込（PUT）→ 年度別連携台帳の返書更新 → 入力列へ完了記録（対象は18行目に消込先IDが入った「${PH.REPLY}」と「${PH.BACKWARD}」、100件区切りで実行）。\n⑤ 完走時のみ完了列（施設マスター部分一致列を除く）と ${IN.PASTE_RANGE} を自動クリアして左詰めし、画面通知と Slack 通知（1件以上処理時、患者情報なし）を行います。`
  );
  pushRow(
    'row',
    '主な専門用語の説明',
    `・JSON（ジェイソン）: Gemini（Gem）が出力する、患者ごとの項目が整理されたテキストデータのことです。\n・消込（けしこみ）: 返書や逆紹介を元の前方紹介記録に対応づけて、返書ステータスを「${RS.COMPLETED}」にし、返書日を記録する処理です。\n・名寄せ（なよせ）: 施設名の表記ゆれ（医療法人〇〇会、略称など）を「${SH.FACILITY_MASTER}」と照合して正式名称と更新用キーにそろえる処理です。\n・チャンク: kintone へ送るときの最大100件ずつのまとまりです。`
  );
  pushRow(
    'row',
    `連携フェーズ6分類（8行目）`,
    `入力シートの8行目は次の6分類です（kintone App ${K.DEFAULT_APP_ID} 側は従来の4択を維持し、登録対象外の3分類は送信しません）。\n・${PH.FORWARD}: 他院からの紹介。kintone・台帳へ新規登録。初期返書ステータスは通常「${RS.UNCREATED}」（備考に「返書不要」「書かない」「返書なし」「記載不要」がある場合は「${RS.NOT_REQUIRED}」）。\n・${PH.BACKWARD}: 当院から他院への逆紹介。kintone・台帳へ新規登録（形態の「${VT.EXAM}」は自動で「${VT.OUTPATIENT}」に補正、20行目の紹介先診療科は空欄、返書ステータスは「${RS.NOT_APPLICABLE}」）。該当する未返書前方が1件見つかれば返書消込も同時に行います。\n・${PH.REPLY}: 紹介元への返書。新規レコードは作らず、5重ロックで特定した元の前方紹介レコードの返書日と返書ステータス（「${RS.COMPLETED}」）を更新します。\n・${PH.REPORT_LETTER} / ${PH.INQUIRY} / ${PH.OTHER}: シート上の分類専用です。kintone・台帳への登録も返書消込も行わず、一括実行で「${S.EXCLUDED_DONE}」としてクリアされます。`
  );
  pushRow(
    'row',
    '5重ロック照合の条件と複数候補時の動作',
    `「${PH.REPLY}」または「${PH.BACKWARD}」で受診日（返書日）が有効な列に対し、受診日の会計年度と前年度の台帳から次の5条件で元の前方紹介を探します。\n・ロック1（患者特定）: 双方に患者IDがある場合は患者ID一致（先頭の0の有無は吸収）。どちらかが空欄の場合は空白を除いた患者氏名一致。\n・ロック2（施設特定）: 名寄せ後の更新用キー一致、または法人格・法人名・空白を除いた施設名（コア名）の完全一致（単なる部分一致は別施設の取り違え防止のため一致としません）。\n・ロック3（医師名一致）: 連携先医師名から空白・敬称（先生・医師・Dr.等）を除き連名分割したうえで、いずれかの医師名が部分一致すること（片方が空欄なら不一致）。\n・ロック4（未返書状態）: 台帳側が「${PH.FORWARD}」で、返書日が空欄、かつ返書ステータスが「${RS.UNCREATED}」または空欄であること（「${RS.COMPLETED}」「${RS.NOT_REQUIRED}」「${RS.NOT_APPLICABLE}」は除外）。\n・ロック5（単一候補のみ自動設定）: 条件を満たす候補を「返書日≧前方受診日」優先→「最新受診日」順で並べます。候補がちょうど1件のときだけ18行目へ自動入力します。候補が複数あるときは誤消込を防ぐため自動では消し込まず、18行目を空欄（薄黄色）にしてメモへ候補一覧を表示し、「${S.REPLY_CANDIDATE_REVIEW}」で停止します。`
  );

  // =========================================================================
  // 2. シートの一覧と役割
  // =========================================================================
  pushRow('section', '2. シートの一覧と役割', 'このスプレッドシートにある全タブの用途です。');
  pushRow('subhead', 'シート名', '役割・主な使い方');
  pushRow(
    'row',
    SH.INPUT,
    `日々のメイン作業タブです。${IN.PASTE_CELL} セルへ JSON を貼るとC列以降に1件＝1列で横展開され、内容確認・再照合・一括実行・整理を行います。`
  );
  pushRow(
    'row',
    SH.BULK_JSON_INPUT,
    `月次チェックなど100件超の大量JSON読込用タブです。A${BULK.PASTE_START_ROW} 以降に分けて貼り付け、${BULK.APPEND_MODE_CELL} チェックボックスを確認してから「${M.LOAD_BULK_JSON}」を実行します。`
  );
  pushRow(
    'row',
    SH.FACILITY_MASTER,
    `医療機関の正式名称・更新用キー・住所・FAX番号・別名の辞書です。kintone App ${K.DEFAULT_MASTER_APP_ID}（医療機関・施設等データベース）から手動（「${M.SYNC_FACILITY_MASTER}」）または毎週月曜 3:00 の自動トリガーで同期されます。改称時は旧名称が別名列（E〜G列）へ自動退避され、更新用キー空欄の手動仮登録行は末尾に残ります。`
  );
  pushRow(
    'row',
    `（会計年度）${SH.LEDGER_SUFFIX}（例: 2026${SH.LEDGER_SUFFIX}）`,
    `日本の会計年度（4月1日〜翌3月31日）ごとの蓄積台帳です。kintone App ${K.DEFAULT_APP_ID} への新規登録・返書消込の結果が自動記録され、追記時に受診日昇順で自動並び替えされます。5重ロック照合・重複チェック・未返書リマインド・ダッシュボードの参照元です。`
  );
  pushRow(
    'row',
    SH.PAST_MIGRATION,
    `過去の月別シートを合体して kintone App ${K.DEFAULT_APP_ID} へ一括移行するための作業タブです。「${M.MIGRATION_SUBMENU}」のメニューで使用します。`
  );
  pushRow(
    'row',
    SH.UNREPLIED_DASHBOARD,
    `当年度（＋存在すれば前年度）の連携台帳から数式で自動集計する一覧タブです。KPIサマリー、担当医師別の未返書内訳、未返書一覧（A〜M列）、第一報FAX未送信一覧（O〜W列）を表示します。自動集計専用のため、ステータス変更は年度別連携台帳タブで行ってください。`
  );
  pushRow(
    'row',
    manualName,
    `この操作マニュアルタブです。一度作られたあとは自動上書きされません。最新版に更新するときは「${M.RECREATE_MANUAL}」を実行します。`
  );
  pushRow(
    'row',
    backupExample,
    `「${M.RECREATE_MANUAL}」を実行したときに、書き換え前のマニュアルを保存する自動控えタブです（同じ分に再実行すると末尾に -2、-3 が付きます）。自動削除はされません。`
  );
  pushRow(
    'warn',
    SH.SYNC_META,
    `台帳→kintone 手動同期の基準（前回同期時のL・M・N・R列の値と $revision、状態、270秒中断の再開位置）を保持する非表示の管理用シートです。備考欄などに患者情報に近い値を含むため、表示・共有しないでください（初回同期・基準作成時に自動作成され非表示になります）。`
  );
  pushRow(
    'row',
    SH.SYNC_PREVIEW,
    `「${M.LEDGER_SYNC_PREVIEW}」の結果一覧を表示するシートです。実行日時・台帳シート名・kintoneレコードID・項目・分類・理由のみを書き込み、医師名や備考などの値は書き込みません（必要時に自動作成されます）。`
  );
  pushRow(
    'row',
    SH.AUDIT_LOG,
    `「${M.LEDGER_SYNC_SUBMENU}」の操作履歴（日時・kintoneレコードID・フィールドコード・操作・実行方法）を追記するシートです。変更前後の値は一切書き込みません（必要時に自動作成されます）。`
  );

  // =========================================================================
  // 3. 入力シート「紹介・逆紹介入力」の4〜20行目
  // =========================================================================
  pushRow(
    'section',
    `3. 入力シート「${SH.INPUT}」の4〜20行目`,
    `C列以降は1件につき1列で横展開されます（${IN.PASTE_RANGE} は日常の JSON 貼付枠、1〜4行目とA〜B列は固定表示）。`
  );
  pushRow('subhead', '行番号・B列ラベル', '入る内容と自動処理のポイント');

  const inputRowDescriptions = {
    [ROWS.VISIT_DATE]: `YYYY-MM-DD 形式の文字列（@書式）。「${PH.REPLY}」のときは返書日を入れます。空欄や読めない日付は当日補完せず保留になります。kintone 登録後はセルのメモにレコードIDと日時が記録されます。`,
    [ROWS.PATIENT_ID]: '当院の患者ID（先頭の0が消えないよう文字列書式 @ を適用）。',
    [ROWS.PATIENT_NAME]: '患者の氏名。',
    [ROWS.PHASE]: `6分類プルダウン（${PH.FORWARD} / ${PH.BACKWARD} / ${PH.REPLY} / ${PH.REPORT_LETTER} / ${PH.INQUIRY} / ${PH.OTHER}）。空欄や未知値は保留になります。`,
    [ROWS.VISIT_TYPE]: `3択プルダウン（${VT.OUTPATIENT} / ${VT.INPATIENT} / ${VT.EXAM}）。「${PH.BACKWARD}」では「${VT.EXAM}」が自動で「${VT.OUTPATIENT}」に補正されます。`,
    [ROWS.FACILITY_NAME]: `「${SH.FACILITY_MASTER}」と照合し、完全一致・コア一致なら正式名称へ自動変換します。部分一致や未一致時は上書きせずセルのメモに警告を出します（部分一致の列は確認のため一括実行後もシートに残ります）。`,
    [ROWS.FACILITY_DEPT]: '相手先医療機関の診療科（自由記述）。重複・同日別科の比較時は表記ゆれを統一して比べます。',
    [ROWS.FACILITY_DOCTOR]: '相手先の医師名（連名表記にも対応）。5重ロックのロック3と重複チェックに使います。',
    [ROWS.OUR_DEPT]: `5択プルダウン（${K.OUR_DEPT_OPTIONS.join(' / ')}）。`,
    [ROWS.OUR_DOCTOR]: `現役${K.OUR_DOCTOR_OPTIONS.length}名のプルダウン。登録外の医師名が入ると薄黄色背景と警告メモが付き、そのまま一括実行すると kintone・台帳の担当医師は空欄になって備考欄へ退避されます。`,
    [ROWS.NEED_FIRST_REPORT]: `チェックボックス。「${PH.FORWARD}」かつ受診日確定かつ「${VT.INPATIENT}」のときだけ初期 ON（手動で ON/OFF 変更可）。ON で16行目が空欄の列に対して第一報ドキュメントを作ります。`,
    [ROWS.REPORT_DOC_URL]: '生成された第一報 Google ドキュメントの URL が自動入力されます。すでに URL がある列は再作成されません。',
    [ROWS.FAX_SENT]: `チェックボックス。一括実行時に ON なら FAX送信状況が「${FS.SENT}」（OFF かつ第一報作成 ON なら「${FS.UNSENT}」、両方 OFF なら「${FS.NOT_REQUIRED}」）。処理後の列整理の判定にも使います。`,
    [ROWS.TARGET_RECORD_INFO]: '返書・後方で5重ロックが1件に確定すると「kintone#<ID> (<受診日>受診分)」が入ります。複数候補や要確認時は空欄（薄黄色）＋メモに候補一覧が出るので、確認して手入力します。消込後はメモに [消込完了] が付きます。',
    [ROWS.REMARKS]: `院内向けの備考・連絡事項。前方で「返書不要」「書かない」「返書なし」「記載不要」を含むと初期返書ステータスが「${RS.NOT_REQUIRED}」になります。外部誤露出防止のため第一報ドキュメントには出力されません。`,
    [ROWS.REFERRAL_DEPT]: `7択プルダウン（${K.REFERRAL_DEPT_OPTIONS.join(' / ')}）。「${PH.FORWARD}」の宛先科専用で、「${PH.BACKWARD}」など前方以外では自動的に空欄になります。`,
  };

  pushRow(
    'row',
    `${IN.STATUS_ROW}行目: 🔄 連携ステータス`,
    `各列の処理状況・重複警告・保留・完了を表示します。全${Object.keys(S).length}種類の意味と対処法は「5. ${IN.STATUS_ROW}行目のステータス一覧」を参照してください。`
  );
  LABELS.forEach((label, idx) => {
    const rowNum = IN.ROW_START + idx;
    pushRow('row', `${rowNum}行目: ${label}`, inputRowDescriptions[rowNum] || '');
  });

  // =========================================================================
  // 4. 年度別連携台帳のA〜S列
  // =========================================================================
  pushRow(
    'section',
    `4. 年度別連携台帳（例: 2026${SH.LEDGER_SUFFIX}）のA〜S列`,
    `全${LEDGER_HEADERS.length}列の構成です（1行目ヘッダーとA〜E列はスクロール固定）。`
  );
  pushRow('subhead', '列・見出し名', '格納される内容とルール');

  const ledgerColDescriptions = [
    `kintone App ${K.DEFAULT_APP_ID} への新規登録（POST）時に発番されたレコードID。返書消込時の更新行特定にも使います。`,
    '台帳へ追記された日時（YYYY-MM-DD HH:mm:ss）。',
    '受診日・紹介日（YYYY-MM-DD）。追記時に受診日昇順→kintoneレコードID昇順で自動並び替えされます。',
    '当院の患者ID。',
    '患者の氏名（A〜E列まで横スクロール固定）。',
    `2択プルダウン（${PH.FORWARD} / ${PH.BACKWARD}）。`,
    `3択プルダウン（${VT.OUTPATIENT} / ${VT.INPATIENT} / ${VT.EXAM}。後方は ${VT.OUTPATIENT} または ${VT.INPATIENT}）。`,
    `「${SH.FACILITY_MASTER}」から取得した kintone ルックアップ用の更新用キー。`,
    '名寄せ後の正式な医療機関名（マスター未一致時は入力された施設名）。',
    '相手先医療機関の診療科。',
    '相手先の医師名。',
    `正規化後の当院担当診療科（5択プルダウン: ${K.OUR_DEPT_OPTIONS.join(' / ')}）。`,
    `正規化後の当院担当医師（現役${K.OUR_DOCTOR_OPTIONS.length}名プルダウン。未登録医・退職医は空欄になりR列備考へ退避）。`,
    `4択プルダウン（${RS.UNCREATED}〔薄赤〕 / ${RS.COMPLETED}〔薄緑〕 / ${RS.NOT_REQUIRED}〔灰〕 / ${RS.NOT_APPLICABLE}）。返書消込で「${RS.COMPLETED}」へ自動更新されます。`,
    '返書消込で記録された返書日（YYYY-MM-DD）。',
    '生成された第一報 Google ドキュメントの URL。',
    `3択プルダウン（${FS.UNSENT}〔薄黄〕 / ${FS.SENT} / ${FS.NOT_REQUIRED}）。第一報FAX送信後に台帳で「${FS.SENT}」へ更新します。`,
    '備考・連絡事項（選択肢外の診療科・担当医の退避メモも含みます）。',
    `前方紹介の宛先科（7択プルダウン）。「${PH.BACKWARD}」では必ず空欄になります。`,
  ];

  LEDGER_HEADERS.forEach((header, idx) => {
    const colLetter = columnNumberToLetter(idx + 1);
    pushRow('row', `${colLetter}列: ${header}`, ledgerColDescriptions[idx] || '');
  });

  // =========================================================================
  // 5. 4行目のステータス一覧（COLUMN_SYNC_STATUS 全19項目）
  // =========================================================================
  pushRow(
    'section',
    `5. ${IN.STATUS_ROW}行目のステータス一覧（全${Object.keys(S).length}項目）`,
    `「${SH.INPUT}」の${IN.STATUS_ROW}行目に出るすべての表示の意味と、職員が次にすることです。`
  );
  pushRow(
    'warn',
    '後ろに詳細が続く表示（6項目）の見分け方',
    `一覧のうち「${S.DUPLICATE_PREFIX}」「${S.SAME_DAY_OTHER_DEPT_PREFIX}」「${S.BATCH_DUPLICATE_PREFIX}」「${S.BATCH_OTHER_DEPT_PREFIX}」「${S.ALREADY_REPLIED_PREFIX}」「${S.TARGET_ID_CONFLICT_PREFIX}」の6項目（コード定数末尾が _PREFIX）は、画面上では後ろに括弧で詳細が続いて表示されます。\n・既存台帳との一致: 「（既存: kintone#1234）」や「（kintone#1234）」のように kintone 番号が付きます。\n・同じシート左側列との一致・競合: 「（C列と重複）」「（C列）」「（C列と競合）」のように列記号が付きます。\n・既消込済: 「（既存: kintone#1234 / 返書日:2026-10-12）」のように番号と返書日が付きます（要確認の「${S.ALREADY_REPLIED_REVIEW}」とは別表示です）。\n・さらに「${S.DUPLICATE_PREFIX}」「${S.BATCH_DUPLICATE_PREFIX}」でも4行目メモに ${PARTIAL_BLANK_REVIEW_MARKER} がある場合は比較項目の片方が空欄の要確認候補のため、月次一括除外では消えません。`
  );
  pushRow('subhead', '4行目のステータス表示', '意味 ／ 次にすること');

  const statusExplanations = {
    PENDING: `【意味】まだ kintone・台帳へ反映されていない通常の未処理状態です。\n【次にすること】5〜20行目と警告メモを確認し、「${M.BATCH_PROCESS}」を実行します。`,
    SYNCED: `【意味】kintone と年度別連携台帳への登録・返書消込が完了した状態です。通常は一括実行の完了時に自動クリアされますが、施設マスター部分一致列や${timeBudgetSec}秒中断時の処理済列は残ります。\n【次にすること】${timeBudgetSec}秒中断で残った場合はそのまま再度「${M.BATCH_PROCESS}」を実行します。部分一致で残った列は施設名やFAX確認のうえ「${M.CLEAR_COMPLETED}」で整理します。`,
    DOC_READY: `【意味】第一報ドキュメントの作成だけ完了し、kintone・台帳への反映がまだの状態です（第一報生成中に${timeBudgetSec}秒中断した場合など）。\n【次にすること】そのまま「${M.BATCH_PROCESS}」を再実行します（作成済みの第一報は作り直されず、kintone・台帳反映へ進みます）。`,
    POSTED_AWAITING_REPLY_PUT: `【意味】消込先IDがある「${PH.BACKWARD}」列で、新規登録（POST）と台帳追記は終わったが、返書消込（PUT）がまだ終わっていない状態です（${timeBudgetSec}秒中断時など）。\n【次にすること】列を消さず、そのまま「${M.BATCH_PROCESS}」を再実行して返書消込を完了させます（新規登録は再送されません）。`,
    EXCLUDED_PENDING: `【意味】8行目が登録対象外の3分類（${PH.REPORT_LETTER} / ${PH.INQUIRY} / ${PH.OTHER}）になっている状態です。\n【次にすること】分類が正しければ「${M.BATCH_PROCESS}」で完了クリア、または月次チェックなら「${M.EXCLUDE_MONTHLY}」で除外します。登録が必要な書類だった場合は8行目を修正し、「${M.RERUN_FIVE_LOCK}」を実行します。`,
    EXCLUDED_DONE: `【意味】登録対象外の3分類として確認完了した状態です（kintone・台帳には登録されません）。通常は完走時に自動クリアされます。\n【次にすること】${timeBudgetSec}秒中断で残っている場合は、再開完走時に自動でクリアされます（手動で整理する場合は「${M.CLEAR_COMPLETED}」を使えます）。`,
    PHASE_UNRESOLVED: `【意味】8行目の連携フェーズが空欄、または6分類に当てはまらないため保留になっています。\n【次にすること】8行目のプルダウンから正しい連携フェーズを選び、「${M.RERUN_FIVE_LOCK}」を実行したあとで「${M.BATCH_PROCESS}」を実行します。`,
    VISIT_DATE_UNRESOLVED: `【意味】5行目の受診日（返書時は返書日）が空欄、または日付として読み取れないため保留になっています（今日の日付で自動補完はしません）。\n【次にすること】5行目に YYYY-MM-DD 形式で正しい日付を入力し、「${M.RERUN_FIVE_LOCK}」を実行したあとで「${M.BATCH_PROCESS}」を実行します。`,
    REPLY_CANDIDATE_REVIEW: `【意味】返書・後方の5重ロック照合で、①未返書の前方候補が複数件あり自動消込を停止した、または②患者は一致したが施設名・医師名が一致しない候補がある状態です（18行目が空欄・薄黄色になり、メモに候補一覧が出ます）。\n【次にすること】18行目のメモを確認します。誤記があれば10行目（施設名）や12行目（医師名）を直して「${M.RERUN_FIVE_LOCK}」を実行します。複数候補の場合は正しい「kintone#<ID> (<受診日>受診分)」を18行目へ手入力してから「${M.BATCH_PROCESS}」を実行します。`,
    REPLY_NO_FORWARD: `【意味】返書について、当年度・前年度の台帳に該当する未返書の前方紹介が見つかりませんでした（「${M.BATCH_PROCESS}」の最後には自動消去されず、シートに残ります）。\n【次にすること】必ず18行目のメモを確認してください。「⚠ 同一読込内（〜列）に対応する未登録の前方紹介があります」と出ている場合は第11章の順番（一括実行→再照合→一括実行）で処理し、途中でクリアメニューを押さないでください。本当に単独報告・過去分で消込先がないことを人が確認した場合のみ、「${M.MAINTENANCE_SUBMENU}」→「${M.CLEAR_UNMATCHED_REPLY}」で整理します。一部だけ消したいときは入力シートで消したい列（C列以降）を選んでから実行すると選んだ範囲内の「📌 消込先なし」列だけが対象になります。全体を整理したいときは A1 などを選んで実行します（確認画面に消去対象の件数・列記号・ステータス一覧が表示され〔患者情報は出ません〕、YES のときだけ直前の状態を再確認して消去し、内容が変わった列は残します。NO や画面を閉じた場合は何も変わりません。kintone と台帳は更新されません）。`,
    DUPLICATE_PREFIX: `【先頭一致表示（例: ${S.DUPLICATE_PREFIX}（既存: kintone#1234））】\n【意味】当年度・前年度の台帳に、同じ「患者×受診日×連携フェーズ×施設名」の既存記録があり、詳細項目にも違いがないため自動停止しました（比較項目の片方が空欄のときは4行目メモに ${PARTIAL_BLANK_REVIEW_MARKER} が付きます）。\n【次にすること】重複で間違いなければ月次チェックの「${M.EXCLUDE_MONTHLY}」で除外できます（${PARTIAL_BLANK_REVIEW_MARKER} 付きは除外されないため目視確認）。別件として新規登録が必要な場合は列を選択して「${M.UNLOCK_DUPLICATE}」を実行します。`,
    SAME_DAY_OTHER_DEPT_PREFIX: `【先頭一致表示（例: ${S.SAME_DAY_OTHER_DEPT_PREFIX}（kintone#1234））】\n【意味】台帳に同じ「患者×受診日×連携フェーズ×施設名」の既存記録がありますが、連携先診療科・連携先医師名・紹介先診療科（前方のみ）・当院担当診療科のいずれかが異なるため、同日別科の候補として停止しました（月次一括除外では消えません）。\n【次にすること】4行目メモの相違項目と台帳を確認し、別件として登録してよい場合のみ列を選択して「${M.UNLOCK_DUPLICATE}」を実行してから「${M.BATCH_PROCESS}」を実行します。`,
    BATCH_DUPLICATE_PREFIX: `【先頭一致表示（例: ${S.BATCH_DUPLICATE_PREFIX}（C列と重複））】\n【意味】同じ入力シートの左側にある列と「患者×受診日×連携フェーズ×施設名」および詳細項目が一致するため自動停止しました（片方空欄時は4行目メモに ${PARTIAL_BLANK_REVIEW_MARKER} が付きます）。\n【次にすること】重複なら「${M.EXCLUDE_MONTHLY}」で除外できます（${PARTIAL_BLANK_REVIEW_MARKER} 付きは目視確認）。別件として登録が必要なら列を選択して「${M.UNLOCK_DUPLICATE}」を実行します。`,
    BATCH_OTHER_DEPT_PREFIX: `【先頭一致表示（例: ${S.BATCH_OTHER_DEPT_PREFIX}（C列））】\n【意味】同じ入力シートの左側にある列と基本キーは同じですが、診療科や医師名が異なるため同日別科候補として停止しました（月次一括除外では消えません）。\n【次にすること】左側列と見比べ、別件として登録してよい場合のみ列を選択して「${M.UNLOCK_DUPLICATE}」を実行してから「${M.BATCH_PROCESS}」を実行します。`,
    DUPLICATE_UNLOCKED: `【意味】職員が確認のうえ「${M.UNLOCK_DUPLICATE}」で重複ガードを解除し、新規登録を許可した状態です（再照合・一括実行・左詰めでも維持されますが、列の内容を編集すると解除が自動無効になり再チェックされます）。\n【次にすること】内容に問題がなければ「${M.BATCH_PROCESS}」を実行します。`,
    ALREADY_REPLIED_PREFIX: `【先頭一致表示（例: ${S.ALREADY_REPLIED_PREFIX}（既存: kintone#1234 / 返書日:2026-10-12））】\n【意味】返書について、台帳の対応する前方記録が「候補1件のみ」「${RS.COMPLETED}」「返書日が今回の日付と完全一致」の厳格3条件をすべて満たしているため、すでに消込済みと判定しました（一括実行では送信・自動クリアされません）。\n【次にすること】月次チェックでは「${M.EXCLUDE_MONTHLY}」で安全に除外できます。`,
    ALREADY_REPLIED_REVIEW: `【意味】返書について、台帳に完了済または「${RS.NOT_REQUIRED}」の前方記録がありますが、返書日不一致・候補が複数件・「${RS.NOT_REQUIRED}」のため、2回目紹介の返書を守る目的で自動除外せず停止しました（月次一括除外では消えません）。\n【次にすること】18行目メモと台帳を確認し、別の未返書前方紹介に消し込むべきなら18行目へ正しい「kintone#<ID>」を手入力して「${M.BATCH_PROCESS}」を実行します。`,
    TARGET_ID_CONFLICT_PREFIX: `【先頭一致表示（例: ${S.TARGET_ID_CONFLICT_PREFIX}（C列と競合））】\n【意味】同じ入力シート内で左側の別の返書・後方列と同じ消込先ID（kintone#<ID>）を指しているため、後の返書日で上書きされる事故を防ぐ目的で停止しました。「${M.UNLOCK_DUPLICATE}」では絶対に解除できません。\n【次にすること】競合している両方の列と年度別連携台帳を確認します。\n・18行目の消込先が間違っている場合は、台帳を確認したうえで正しい消込先ID（kintone#<ID>）へ修正します。\n・同じ内容の不要な列を消したい場合や、どちらか判断できない場合は、列を削除せず、管理者（祐介さん）に相談してください。この状態の列は「${M.CLEAR_COMPLETED}」「${M.EXCLUDE_MONTHLY}」「${M.CLEAR_UNMATCHED_REPLY}」では消去されません。\n・確認後、「${M.RERUN_FIVE_LOCK}」を実行し、再照合後の4行目と18行目を確認してください（自動照合が一致すると18行目が自動照合の結果で書き換わることがあるため、意図と異なる消込先に書き換わっていた場合は管理者〔祐介さん〕に相談してください）。`,
    TRANSMISSION_UNCERTAIN: `【意味】通信エラー・5xxエラー・応答解析失敗、または kintone 送信成功後の台帳・入力列への反映失敗により結果が未確認となったため、二重登録防止で自動再送を止めています。\n【次にすること】自動では再送されません。ステータスを手書きで戻して再実行せず、必ず kintone App ${K.DEFAULT_APP_ID} と年度別連携台帳の両方を目視確認し、管理者（祐介さん）へ相談してください（第12章参照）。`,
  };

  Object.keys(S).forEach((key) => {
    pushRow('row', S[key], statusExplanations[key] || '');
  });

  // =========================================================================
  // 6. 毎日の操作
  // =========================================================================
  pushRow('section', '6. 毎日の操作（日常の登録・返書消込）', 'ふだんの業務で1件〜数十件を処理する基本手順です。');
  pushRow(
    'row',
    'ステップ1: JSON を貼って自動展開する',
    `病院の Google Workspace の Gemini（Gem）で作った JSON をコピーし、「${SH.INPUT}」タブの ${IN.PASTE_CELL} セルへ貼り付けます。\n・貼り付けると編集トリガー（onEdit）が自動で動き、C列以降（すでに未処理列がある場合はその右側）へ1件＝1列で展開され、展開成功後に ${IN.PASTE_RANGE} は自動で空になります。\n・読み込みに失敗した場合は1件も展開されずエラー通知が出ます。件数が多い・複数ブロック貼付の場合は「${SH.BULK_JSON_INPUT}」を使ってください。`
  );
  pushRow(
    'row',
    'ステップ2: 4行目と各セルを確認・修正する',
    `展開された各列について、4行目のステータス、5〜20行目の内容、セル右上のメモ（10行目の施設名未一致・部分一致、14行目の未登録担当医師、18行目の消込先・複数候補など）を目視確認します。\n・内容を修正した列がある場合は、「${M.TOP_MENU}」→「${M.RERUN_FIVE_LOCK}」を実行してステータスと18行目を最新にします。\n・第一報を作りたい列は15行目「${LABELS[ROWS.NEED_FIRST_REPORT - IN.ROW_START]}」のチェックを確認します。`
  );
  pushRow(
    'row',
    'ステップ3: 一括実行で反映する',
    `内容確認が終わったら、メニュー「${M.TOP_MENU}」→「${M.BATCH_PROCESS}」を実行します。\n・完走すると、反映済の列（施設マスター部分一致の列を除く）と登録対象外（完了）の列、${IN.PASTE_RANGE} が自動でクリアされ、未処理・要確認の列だけが C列から左詰めされます。\n・生成された第一報の URL は年度別連携台帳の P列にも記録されます。第一報の FAX を送信したら、台帳の Q列を「${FS.SENT}」へ更新します。`
  );
  pushRow(
    'row',
    'ステップ4: 残った処理済列を整理する',
    `施設マスター部分一致で確認のため残った「${S.SYNCED}」列や、第一報を FAX 送信して17行目「${LABELS[ROWS.FAX_SENT - IN.ROW_START]}」にチェックを入れた処理済列を片づけたいときは、「${M.TOP_MENU}」→「${M.CLEAR_COMPLETED}」を実行します。\n・クリア対象になるのは「${S.SYNCED}」または「${S.EXCLUDED_DONE}」で、かつ「17行目が ON」または「15行目が OFF」の列（および登録対象外フェーズで17行目が ON の列）です。`
  );

  // =========================================================================
  // 7. 月次チェック（大量JSON読込）
  // =========================================================================
  pushRow('section', '7. 月次チェック（100件超の大量JSON読込）', `「${SH.BULK_JSON_INPUT}」タブを使った月次漏れチェックの手順です。`);
  pushRow(
    'row',
    '貼り付けと追加展開チェックボックス',
    `① 「${SH.BULK_JSON_INPUT}」タブを開きます（なければメニュー実行時に自動作成されます）。\n② A${BULK.PASTE_START_ROW} セル以降（A6, A7, A8...）に、Gemini（Gem）が出力した JSON を1セル文字数上限に収まるよう分けて貼り付けます。上から順に改行で自動連結され、複数のコードブロック（\`\`\`json [...] \`\`\`）や備考内の [ID要確認]・\\" にも対応しています。\n③ ${BULK.APPEND_MODE_CELL} セルのチェックボックスを確認します。\n  ・ON（初期値 TRUE）: 「${SH.INPUT}」に未処理列があっても、その右側に追加展開します。\n  ・OFF（FALSE）: 未処理列（値またはメモがある列）が1列でも残っていると、上書きを防ぐため停止します。\n④ メニュー「${M.TOP_MENU}」→「${M.LOAD_BULK_JSON}」を実行します。`
  );
  pushRow(
    'row',
    '成功時・失敗時の動きと、読み取れない文字の扱い',
    `・成功時: すべての JSON ブロックの解析と入力シートへの展開・照合が完了したあとだけ、A${BULK.PASTE_START_ROW} 以降の貼り付け欄が自動で消去されます。\n・失敗時: 入力シートへは1セルも展開されず、A${BULK.PASTE_START_ROW} 以降の貼り付け内容はそのまま残ります。何番目のブロックで止まったかだけが通知されます（患者情報や JSON 本文は出ません）。\n・読み取れない文字があるとき: JSON ブロック（[...] / {...}）の外側に許されるのは空白とコードフェンス（\`\`\` / \`\`\`json）だけです。ブロックの間にメモ文・途中切れ・ERROR などの文字が1文字でもあると安全のため全体が止まります。余計な文字を取り除いたり、切れたブロックを貼り直してから再実行してください。`
  );

  // =========================================================================
  // 8. 270秒での中断と再開
  // =========================================================================
  pushRow('section', `8. ${timeBudgetSec}秒での中断と再開`, '大量件数を処理するときの自動中断と安全な再開方法です。');
  pushRow(
    'row',
    '中断するタイミング',
    `Google Apps Script の実行時間上限（6分）で途中停止する事故を防ぐため、「${M.BATCH_PROCESS}」は ${timeBudgetSec}秒（4分30秒）を安全上限としています。\n・第一報生成: 1件作るごとに経過時間を確認し、超えていれば次の作成前に中断します（作成済 URL は16行目に残るため再開時に作り直しません）。\n・新規登録（POST）／返書消込（PUT）: 最大${K.BATCH_LIMIT}件ごとのチャンクで「kintone 反映 → 台帳反映 → 入力列へ反映済記録」まで完結させた区切りで ${timeBudgetSec}秒 を確認して中断します。`
  );
  pushRow(
    'row',
    '再開の手順と二重登録防止',
    `・中断時は「今回処理済件数」と「残り件数」が通知され、完了列の自動クリアは行われません。\n・シートを触らず、そのままもう一度「${M.BATCH_PROCESS}」を実行すると続きから再開します。\n・すでに「${S.SYNCED}」「${S.EXCLUDED_DONE}」になっている列はスキップされ再送されません。「${S.POSTED_AWAITING_REPLY_PUT}」の後方列も再 POST せず、残りの返書消込 PUT だけを実行します。\n・最後まで完走した時点で、前回完了分も含めた完了列がまとめて自動クリアされます。`
  );

  // =========================================================================
  // 9. 重複・既消込済・「🔓 選択列の重複ガードを解除（登録許可）」
  // =========================================================================
  pushRow(
    'section',
    `9. 重複・既消込済・「${M.UNLOCK_DUPLICATE}」`,
    '重複ガードの種類と、解除してよいケース・解除できないケースのルールです。'
  );
  pushRow(
    'row',
    '重複・同日別科・既消込済の違い',
    `・新規登録（前方・後方）の重複判定キー: 「患者（ID優先、片方空欄時は氏名） × 受診日 × 連携フェーズ × 正規化施設名」。さらに詳細項目（前方: 連携先診療科・連携先医師名・紹介先診療科・当院担当診療科の4項目、後方: 紹介先診療科を除く3項目）を比較します。\n・${S.DUPLICATE_PREFIX} / ${S.BATCH_DUPLICATE_PREFIX}: 基本キーも詳細項目も一致する重複です。ただし比較項目の片方だけ空欄の場合は4行目メモに ${PARTIAL_BLANK_REVIEW_MARKER} が付き、月次一括除外の対象外になります。\n・${S.SAME_DAY_OTHER_DEPT_PREFIX} / ${S.BATCH_OTHER_DEPT_PREFIX}: 基本キーは同じですが、診療科や医師名が異なるため同日別科の候補として停止します（月次一括除外の対象外）。\n・${S.ALREADY_REPLIED_PREFIX}: 返書について、台帳の前方記録が「候補1件のみ」「${RS.COMPLETED}」「返書日が完全一致」の3条件をすべて満たす場合のみ既消込済になります。1つでも外れる場合（2回目紹介の返書や「${RS.NOT_REQUIRED}」等）は「${S.ALREADY_REPLIED_REVIEW}」として保護します。`
  );
  pushRow(
    'row',
    '重複ガード解除の使い方・解除できる条件・できない条件',
    `・操作手順: 「${SH.INPUT}」上で解除したい列（C列以降、複数列同時選択可）を選び、メニュー「${M.TOP_MENU}」→「${M.UNLOCK_DUPLICATE}」を実行します。\n・解除できる対象（4種類のみ）: 「${S.DUPLICATE_PREFIX}」「${S.SAME_DAY_OTHER_DEPT_PREFIX}」「${S.BATCH_DUPLICATE_PREFIX}」「${S.BATCH_OTHER_DEPT_PREFIX}」。同日別科や別件紹介であることを人が確認した場合のみ使ってください。\n・解除できないもの: 「${S.TARGET_ID_CONFLICT_PREFIX}」は後の返書日で上書きされる事故を防ぐため、絶対に解除できません。そのほかの保留系・候補あり・送信結果未確認なども解除対象外です。\n・解除後の動き: 4行目が「${S.DUPLICATE_UNLOCKED}」になり、メモに改変検知ハッシュ（患者情報なし）が保存されます。再照合・一括実行・左詰めでも維持されますが、解除後にその列の内容を修正すると解除は自動で無効になり、再び重複チェックが行われます。`
  );

  // =========================================================================
  // 10. 月次の一括除外
  // =========================================================================
  pushRow(
    'section',
    `10. 月次の一括除外（「${M.EXCLUDE_MONTHLY}」）`,
    '月次チェックで大量に展開したあと、漏れ分と要確認分だけを残す操作です。'
  );
  pushRow(
    'row',
    '除外される列（すべて施設マスター部分一致でない列に限る）',
    `① 「${S.DUPLICATE_PREFIX}」（台帳との完全重複。4行目メモに ${PARTIAL_BLANK_REVIEW_MARKER} がある列は除外しません）\n② 「${S.BATCH_DUPLICATE_PREFIX}」（シート左側列との完全重複。${PARTIAL_BLANK_REVIEW_MARKER} がある列は除外しません）\n③ 「${S.ALREADY_REPLIED_PREFIX}」（厳格3条件一致かつ同一シート内に未登録の前方紹介がない返書のみ）\n④ 「${S.EXCLUDED_PENDING}」「${S.EXCLUDED_DONE}」（現在の8行目の連携フェーズも登録対象外3分類のままである列のみ。8行目を前方・後方・返書・空欄へ修正済みなら再照合前でも保護されます）`
  );
  pushRow(
    'row',
    '残る列・確認画面・キャンセルの扱い',
    `・残る列: 新規の登録漏れ（「${S.PENDING}」「${S.DOC_READY}」「${S.DUPLICATE_UNLOCKED}」「${S.POSTED_AWAITING_REPLY_PUT}」）、および要確認列すべて（同日別科、${PARTIAL_BLANK_REVIEW_MARKER} 付き重複、施設マスター部分一致、「${S.REPLY_CANDIDATE_REVIEW}」「${S.ALREADY_REPLIED_REVIEW}」「${S.TARGET_ID_CONFLICT_PREFIX}」「${S.TRANSMISSION_UNCERTAIN}」「${S.REPLY_NO_FORWARD}」「${S.PHASE_UNRESOLVED}」「${S.VISIT_DATE_UNRESOLVED}」）。\n・確認画面: 実行前に種類別の除外件数・除外合計・シートに残す列数が表示されます（患者情報は表示されません）。「はい」のときだけ除外して残る列をC列から左詰めします。\n・キャンセル時: 「いいえ」や閉じるを選ぶと1列も消えず、シートは一切変更されません。なお、このメニューは kintone と年度別連携台帳には一切変更を加えません。`
  );

  // =========================================================================
  // 11. 紹介状（前方）と返書を同時に貼り付けたとき
  // =========================================================================
  pushRow(
    'section',
    '11. 紹介状（前方）と返書を同時に貼り付けたとき【重要】',
    '同じ読み込み内に未登録の前方紹介と対応する返書が混在しているときの必須手順です。'
  );
  pushRow(
    'row',
    '読み込んだ直後の表示',
    `展開時点では元の前方紹介がまだ台帳にないため、返書列の4行目は「${S.REPLY_NO_FORWARD}」になります。ただし18行目が薄黄色になり、メモに「⚠ 同一読込内（〜列）に対応する未登録の前方紹介があります」と区別表示されます。`
  );
  pushRow(
    'danger',
    '必ずこの3ステップの順番で実行してください',
    `① 1回目の「${M.BATCH_PROCESS}」を実行して、前方紹介を kintone と台帳へ登録します（返書列は消されずにシートへ残ります）。\n② 「${M.RERUN_FIVE_LOCK}」を実行し、返書列の18行目に消込先（kintone#<ID>）が入り、4行目が「${S.PENDING}」になったことを確認します。\n③ 2回目の「${M.BATCH_PROCESS}」を実行して、返書の消込を完了します。`
  );
  pushRow(
    'danger',
    '途中で絶対に押してはいけないクリア系メニュー',
    `・①〜③の途中で「${M.MAINTENANCE_SUBMENU}」→「${M.CLEAR_UNMATCHED_REPLY}」を絶対に押さないでください。このメニューは、入力シートで C列以降を選んだときは選択範囲内の「📌 消込先なし」列、A列・B列の選択・選択なし・別シートを開いている状態では入力シート全体の「📌 消込先なし」列を消去対象にします（同一読込内に前方紹介があるメモ付きの列も含みます）。kintone と台帳への登録・更新は一切行わず、「${M.BATCH_PROCESS}」の最後に自動でも消去されません。本当に消込先がない単独報告・過去分の返書だけを、人が18行目メモと台帳を確認してから（一部だけ消すときは入力シートで消したい列を選び、全体を整理するときは A1 などを選んで）確認画面に表示される件数・列記号・ステータス一覧を確かめたうえで実行してください（患者情報は出ません。YES を押したときだけ直前に状態を再確認し、変わった列は残します。NO や画面を閉じた場合は何も変わりません）。\n・「${M.RESET_INPUT_ALL}」も未処理の前方・返書列をすべて消去するため途中で押さないでください。\n・「${M.CLEAR_COMPLETED}」は完了列のみ対象ですが、途中で左詰め整理が入ると18行目メモ内の列記号案内と位置がずれるため、混乱防止のため①〜③が終わるまでクリア系メニューは実行しないでください。`
  );

  // =========================================================================
  // 12. ⚠ 送信結果未確認（kintone/台帳要確認）が出たとき
  // =========================================================================
  pushRow(
    'section',
    `12. 「${S.TRANSMISSION_UNCERTAIN}」が出たとき`,
    '通信障害や送信後の反映失敗が起きたときの安全な対処手順です。'
  );
  pushRow(
    'danger',
    '絶対にやってはいけないこと・必ず確認すること',
    `・このステータスが付いた列は、二重登録・重複更新を防ぐため「${M.BATCH_PROCESS}」を再実行しても自動では再送されません。\n・再実行する前に、必ず kintone App ${K.DEFAULT_APP_ID} と年度別連携台帳の両方を開いて、その患者のレコードが登録・更新されているか目視確認してください。\n・確認せずに4行目のステータスを「${S.PENDING}」などへ書き換えて再送しないでください（二重登録の原因になります）。\n・現在のシステムには、この状態から自動で整合を修復する機能はありません。kintone と台帳の内容を確認し、片方だけ反映されている等のズレがある場合は、列を消さずに管理者（祐介さん）に相談してください。`
  );

  // =========================================================================
  // 13. メンテナンスメニューの一覧
  // =========================================================================
  pushRow(
    'section',
    '13. メンテナンスメニューの一覧',
    `「${M.MAINTENANCE_SUBMENU}」（全16項目）と「${M.MIGRATION_SUBMENU}」（全4項目）の説明です。外部通知・トリガー変更・データ消去を伴う項目には注意を付けています。`
  );
  pushRow('subhead', `${M.MAINTENANCE_SUBMENU} の項目`, '動作内容と注意事項');
  pushRow(
    'row',
    M.FIRST_REPORT_ONLY,
    '15行目が ON かつ 16行目が空欄の有効列（未確定・対象外・重複・競合・送信結果未確認・候補ありを除く）について、kintone 登録をせず第一報 Google ドキュメントだけ先に生成して16行目へ URL を記録します。'
  );
  pushRow(
    'warn',
    M.CLEAR_UNMATCHED_REPLY,
    `【⚠ データ消去】「${M.BATCH_PROCESS}」の最後に自動消去されない「📌 消込先なし」列を、確認画面を通した場合だけ入力シートから消去し残りを左詰めします（kintone・台帳の登録更新は一切しません）。\n・対象の決め方: 「${SH.INPUT}」で C列以降（1セル・複数列・離れた複数範囲）を選んで実行すると、選んだ範囲内の「📌 消込先なし」列だけが対象になります（一部だけ消したいときに使います）。A列・B列（A1 など）の選択、選択なし、別のシートを開いている状態では、入力シート全体の「📌 消込先なし」列が対象になります（全体を整理したいときに使います）。選択範囲に対象列がない場合は全体消去に切り替えず終了します。\n・確認と安全動作: 確認画面（YES/NO）に対象範囲・消去する列の数・全対象列の列記号とステータス一覧が表示されます（患者情報は出ません）。YES を押したときだけ進み、消去直前に4〜20行目の値とメモを再確認して、変わった列は消去せず残します（NO や画面を閉じた場合は何も変わりません）。前方紹介と同時貼付した返書の処理途中には絶対に押さないでください。`
  );
  pushRow(
    'row',
    M.HEALTH_CHECK,
    `秘匿値や患者情報を一切出さずに次の3点を診断して表示します。\n① スクリプトプロパティ${Object.keys(SANTE_CONFIG.PROPERTY_KEYS).length}項目の設定有無（初期仮値 your-subdomain.cybozu.com の検知含む。KINTONE_APP_ID / KINTONE_MASTER_APP_ID は未設定時既定値使用）。\n② 定期トリガー登録件数（施設マスター同期: ちょうど1件、未返書リマインド: ちょうど2件。不足・重複を警告 ※曜日は GAS 仕様上取得不可）。\n③ 必須シート整合（${SH.INPUT} の5・20行目ラベル、当年度台帳${LEDGER_HEADERS.length}列ヘッダー、前年度台帳の有無〔任意〕、${SH.FACILITY_MASTER} ${SANTE_CONFIG.FACILITY_MASTER_COLUMNS.HEADERS.length}列以上ヘッダー、${SH.UNREPLIED_DASHBOARD} の基準年度整合）。\n※「⚠ 要確認項目あり」が出た場合は、不足しているトリガー再設定・初期構築・プロパティ設定を管理者と確認してください。`
  );
  pushRow(
    'warn',
    M.SETUP_ALL_SHEETS,
    `【⚠ 一覧シート再作成あり】「${SH.INPUT}」（既存データ列の値・メモ・チェックは保持してラベルとプルダウン整備）、当年度（＋存在すれば前年度）の連携台帳、「${SH.FACILITY_MASTER}」（未作成時のみ）、「${SH.UNREPLIED_DASHBOARD}」、「${SH.BULK_JSON_INPUT}」、「${manualName}」（未作成時のみ・既存時は無変更）を整備します。\n※注意: 「${SH.UNREPLIED_DASHBOARD}」は内容を一度すべて消去してから台帳をもとに作り直すため、手書きメモがある場合は実行前に必ず控えてください。`
  );
  pushRow(
    'warn',
    M.SETUP_DASHBOARD,
    `【⚠ 一覧シート再作成あり】当年度（＋存在すれば前年度）の連携台帳から「${SH.UNREPLIED_DASHBOARD}」を作成・更新します。\n※注意: 既存シートの内容を一度すべて消去してから作り直すため、手書きメモがある場合は実行前に必ず控えてください。`
  );
  pushRow(
    'row',
    M.SORT_LEDGER,
    '現在年度の連携台帳のデータ行を、C列（受診日）昇順 → A列（kintoneレコードID）昇順に並び替えます。'
  );
  pushRow(
    'row',
    M.SYNC_FACILITY_MASTER,
    `kintone App ${K.DEFAULT_MASTER_APP_ID} から施設一覧を取得し、「${SH.FACILITY_MASTER}」を同期します（取得0件やエラー時は既存シートを書き換えずに中断。改称時の旧名称は別名列へ自動退避、更新用キー空欄の手動仮登録行は温存）。`
  );
  pushRow(
    'warn',
    M.SETUP_FACILITY_SYNC_TRIGGER,
    '【⚠ トリガー変更】既存の施設マスター同期トリガーを削除したうえで、毎週月曜 3:00 台の自動同期トリガーを1件登録します。'
  );
  pushRow(
    'warn',
    M.SETUP_REMINDER_TRIGGER,
    '【⚠ トリガー変更】既存の未返書リマインドトリガーを削除したうえで、毎週月曜・木曜 9:00 台の自動通知トリガーを2件登録します。'
  );
  pushRow(
    'warn',
    M.SEND_REMINDER_NOW,
    '【⚠ 外部通知送信】実行すると即座に未返書リストと第一報FAX未送信件数を抽出し、LINE WORKS（詳細一覧）と Slack（件数サマリーのみ・患者情報なし）へ実際に通知を送信します。テスト目的で押さないでください。'
  );
  pushRow(
    'danger',
    M.RESET_INPUT_ALL,
    `【⚠ データ消去】確認画面で YES を選ぶと、未処理・保留の列も含めて「${SH.INPUT}」の ${IN.PASTE_RANGE} と全データ列を消去します（C〜L列は空の入力テンプレート、M列以降は完全白紙に戻します。kintone・台帳は変わりません）。取り消せないためご注意ください。`
  );
  pushRow(
    'warn',
    M.CREATE_DEFAULT_TEMPLATE,
    '【⚠ 設定上書き】第一報の標準 Google ドキュメントテンプレートを新規作成し、スクリプトプロパティ REPORT_TEMPLATE_DOC_ID を新しいIDへ上書きします。運用中のテンプレートがある場合は実行前に管理者へ確認してください。'
  );
  pushRow(
    'row',
    M.INIT_SCRIPT_PROPERTIES,
    '未登録のスクリプトプロパティキーに初期プレースホルダーを追加します（すでに登録済みの値は上書きしません）。'
  );
  pushRow(
    'warn',
    M.TEST_SLACK,
    '【⚠ 外部通知送信】設定済みの Slack チャンネルへ疎通テスト通知を実際に送信します。'
  );
  pushRow(
    'row',
    M.OPEN_OR_CREATE_MANUAL,
    `「${manualName}」タブがなければ一番右に作成して表示します。すでにあれば内容・メモ・書式を変えずにそのタブを表示し、既存表示の案内を出します。`
  );
  pushRow(
    'row',
    M.RECREATE_MANUAL,
    `確認画面で YES のときだけ、現在の「${manualName}」を日付付きの控え（${backupExample}）として保存してから、元のタブを最新版に書き換えます（NO / キャンセル時は控えも作らず元のタブを書き換えません）。控えの作成に失敗した場合は、今回作りかけたコピーのタブだけを削除して元のマニュアルは書き換えずに停止します（コピーの削除にも失敗した場合は管理者に相談してください）。`
  );

  pushRow('subhead', `${M.MIGRATION_SUBMENU} の項目（管理作業用）`, '動作内容と注意事項');
  pushRow(
    'row',
    M.MIGRATION_BUILD,
    `過去の月別タブ（先頭5行以内のA〜D列に「来院日」見出しがあるシート。システムシート・マニュアルタブ・控えタブは自動除外）を読み込み、返書ステータス4段階判定と医師13名正規化を行って「${SH.PAST_MIGRATION}」を作成します（既存同シートがある場合は上書き）。`
  );
  pushRow(
    'danger',
    M.MIGRATION_CSV,
    `【⚠ 患者情報CSVダウンロード】「${SH.PAST_MIGRATION}」のデータを患者情報（PHI）付きの CSV（BOM付UTF-8）として端末へダウンロードする画面を開きます。必要な移行作業時以外は絶対に実行しないでください（テスト目的でも実行禁止）。`
  );
  pushRow(
    'warn',
    M.MIGRATION_POST,
    `【⚠ 本番一括登録】「${SH.PAST_MIGRATION}」の未移行行（17列目「移行済レコードID」が空で受診日有効な行）を100件単位で kintone App ${K.DEFAULT_APP_ID} へ一括登録し、年度別連携台帳へも反映します。全件完了後にシートクリア確認が出ます。`
  );
  pushRow(
    'warn',
    M.MIGRATION_RESET,
    `【⚠ データ消去】すべての対象行に「移行済レコードID」が入っているときだけ、確認画面のうえで「${SH.PAST_MIGRATION}」の2行目以降をクリアします（未送信行が1行でもある場合は拒否して消しません）。`
  );

  // =========================================================================
  // 14. よくある質問・困ったとき
  // =========================================================================
  pushRow('section', '14. よくある質問・困ったとき', 'つまずきやすい場面の原因と対処方法です。');
  pushRow(
    'row',
    `Q. メニュー「${M.TOP_MENU}」が表示されない`,
    'スプレッドシートを開いた直後はメニューの読み込みに数秒かかることがあります。少し待つかブラウザを再読み込みしてください。それでも表示されない場合は、スクリプトの権限承認や反映状況の確認が必要なため管理者に連絡してください。'
  );
  pushRow(
    'row',
    `Q. ${IN.PASTE_CELL} セルに JSON を貼っても読み込めない`,
    `・${IN.PASTE_CELL} セルの自動展開は「{」または「[」を含む文字を貼り付けたときに動きます。\n・エラーになった場合は、JSON ブロックの外側に余計な文章がないか、途中で切れていないか確認してください。\n・件数が多い場合や複数回の出力をまとめて貼る場合は、「${SH.BULK_JSON_INPUT}」の A${BULK.PASTE_START_ROW} 以降に分けて貼り付け、「${M.LOAD_BULK_JSON}」を使ってください。`
  );
  pushRow(
    'row',
    'Q. 「入力シートに未処理のデータ列が残っているため上書き展開を中止しました」と出た',
    `「${SH.BULK_JSON_INPUT}」シートの ${BULK.APPEND_MODE_CELL} チェックボックスが OFF になっていて、「${SH.INPUT}」に未処理列が残っている状態です。既存列の右側に追加したい場合は ${BULK.APPEND_MODE_CELL} を ON にしてから「${M.LOAD_BULK_JSON}」を再実行してください。`
  );
  pushRow(
    'row',
    `Q. 「${S.REPLY_CANDIDATE_REVIEW}」が出て18行目が空欄・薄黄色になった`,
    `18行目セルのメモ（右上の三角）を確認してください。\n・未返書の前方候補が複数ある場合: メモの候補一覧から該当する1件を確認し、「kintone#<ID> (<受診日>受診分)」を18行目へ手入力してから「${M.BATCH_PROCESS}」を実行します。\n・施設名や医師名が不一致の場合: 10行目や12行目の表記を直して「${M.RERUN_FIVE_LOCK}」を実行します。`
  );
  pushRow(
    'row',
    `Q. 「${M.BATCH_PROCESS}」が途中で止まった`,
    `・${timeBudgetSec}秒の安全中断メッセージが出た場合: 正常な中断です。そのままもう一度「${M.BATCH_PROCESS}」を実行すれば続きから再開します（反映済みの列は再送されません）。\n・「${S.TRANSMISSION_UNCERTAIN}」が出た場合: 自動再送はされません。ステータスを書き換えて再実行せず、第12章の手順で kintone と台帳を確認して管理者に相談してください。`
  );
  pushRow(
    'row',
    'Q. 10行目（施設名）や14行目（担当医師）に警告メモや薄黄色が付いた',
    `・10行目メモ: 「${SH.FACILITY_MASTER}」に部分一致または未一致です。誤FAX防止のため第一報のFAX番号欄は「（要確認: 施設マスター未一致）」になります。正式名称に直すか、施設マスターの別名列へ追加してから「${M.RERUN_FIVE_LOCK}」を実行します。\n・14行目薄黄色＋メモ: 現役${K.OUR_DOCTOR_OPTIONS.length}名リストにない医師名です。誤記ならプルダウンから選び直してください。そのまま一括実行すると kintone・台帳の担当医師は空欄になり、備考欄へ退避されます。`
  );
  pushRow(
    'row',
    'Q. マニュアルを最新版にしたい／前のマニュアルに戻したい',
    `・最新版にする: メニュー「${M.MAINTENANCE_SUBMENU}」→「${M.RECREATE_MANUAL}」を実行し、確認画面で YES を選びます。書き換え前に日付付きの控えタブ（${backupExample}）が自動保存されます（控えの作成に失敗した場合は今回作りかけたコピーのタブだけを削除し、元のマニュアルは書き換えません。コピーの削除にも失敗した場合は管理者に相談してください）。\n・元に戻す／前のメモを見る: 自動保存された控えタブを見るか、スプレッドシート上部の「ファイル → 変更履歴」から以前の版を確認してください。`
  );

  // =========================================================================
  // 15. 患者情報（PHI）の取り扱い
  // =========================================================================
  pushRow(
    'section',
    '15. 患者情報（PHI）の取り扱い【厳守】',
    '医療情報の安全管理のため、全職員が必ず守るルールです。'
  );
  pushRow(
    'danger',
    'スプレッドシートの共有範囲を広げない',
    `「${SH.INPUT}」「${SH.BULK_JSON_INPUT}」、年度別連携台帳、「${SH.UNREPLIED_DASHBOARD}」「${SH.PAST_MIGRATION}」には患者情報（PHI）が含まれます。また「${SH.SYNC_META}」は非表示の管理用シートで、患者情報に近い値を含むため、表示・共有しないでください。病院で許可された関係者以外に共有しないでください。`
  );
  pushRow(
    'danger',
    `「${M.MIGRATION_CSV}」を安易に実行しない`,
    `このメニューは患者情報を含む CSV ファイルが端末にダウンロードされることがあるため、必要な移行作業時以外は実行しないでください。テスト目的でも実行しないでください。`
  );
  pushRow(
    'danger',
    '外部AI・Slack・ログに患者情報を貼り付けない',
    '患者氏名・患者ID・紹介状本文などの患者情報を、外部の AI（Google AI Studio、Gemini API など）や Slack、メモログに貼り付けないでください。PDF の読み取りは必ず病院の Google Workspace の Gemini（Gem）を使ってください。'
  );
  pushRow(
    'danger',
    'マニュアルタブと控えタブに患者情報を書き込まない',
    `「${manualName}」および控えタブ（${backupExample}）には、実在する患者の氏名・ID・診療情報などを絶対に書き込まないでください。メモや例を書く場合も架空のダミー表記のみを使ってください。`
  );

  // =========================================================================
  // 16. 台帳→kintone手動同期（L・M・N・R列）
  // =========================================================================
  pushRow(
    'section',
    '16. 台帳→kintone手動同期（L・M・N・R列）',
    `メニュー「${M.MAINTENANCE_SUBMENU}」→「${M.LEDGER_SYNC_SUBMENU}」から、年度別連携台帳で修正した内容を kintone App ${K.DEFAULT_APP_ID} へ安全に手動反映する機能です。`
  );
  pushRow(
    'row',
    '対象列と今回の範囲',
    `・同期の対象列は L列（当院担当診療科）・M列（担当医師）・N列（返書ステータス）・R列（備考・連絡事項）の4列だけです。\n・C・D・E・G・H・I・J・K・O・Q列（受診日、患者ID、患者氏名、形態、更新用キー、施設名、相手先診療科・医師、返書日、FAX送信状況など）は対象外です。\n・夜間の自動実行は、「${M.LEDGER_SYNC_NIGHTLY_ON}」で ON にしたときだけ毎日1時台に動きます。kintone から台帳への取り込みはありません。\n・台帳は追記後に並び替わるため、必ず A列の kintoneレコードID で対応づけます（同一IDが複数行ある場合は要確認となり送信しません）。`
  );
  pushRow(
    'row',
    '実行する順番（4ステップ）',
    `初めて使うときや設定変更時は、次の順番で実行してください。\n① 「${M.LEDGER_SYNC_FIELDS_CHECK}」: kintone App ${K.DEFAULT_APP_ID} の項目定義と選択肢をコードと比べます（読み取り専用・レコードは読みません。編集権限は最初の手動同期で確かめます）。\n② 「${M.LEDGER_SYNC_PREVIEW}」: 台帳と kintone の差分を「${SH.SYNC_PREVIEW}」へ書き出します（kintone・台帳・「${SH.SYNC_META}」・「${SH.AUDIT_LOG}」には一切書き込みません）。\n③ 「${M.LEDGER_SYNC_BASELINE}」: 確認画面で YES を選んだときだけ、基準未作成かつ4項目すべてが一致している行を「${SH.SYNC_META}」へ登録します（不一致の行は登録せず、kintone・台帳の値は変えません）。\n④ 「${M.LEDGER_SYNC_RUN}」: 確認画面で YES を選んだときだけ、台帳側だけが変わった安全な行を100件単位で kintone へ反映します（270秒を超えたら途中位置を「${SH.SYNC_META}」へ保存して安全中断し、再実行で続きから処理します）。`
  );
  pushRow(
    'row',
    '夜間自動同期（毎日1時台・ON / OFF）',
    `・「${M.MAINTENANCE_SUBMENU}」→「${M.LEDGER_SYNC_SUBMENU}」の末尾にある「${M.LEDGER_SYNC_NIGHTLY_ON}」を実行し確認画面で YES を押すと、毎日1時台（Asia/Tokyo）に L・M・N・R 列を自動で同期します（初期状態は OFF で、ON を押すまで自動実行されません）。\n・安全のため、1回の送信予定が上限（${SANTE_CONFIG.LEDGER_SYNC.NIGHTLY_MAX_SEND_COUNT}件）を超えた夜は1件も送信せず（kintone・台帳・「${SH.SYNC_META}」を変更せず）停止し、Slack へ件数のみ通知します。「${M.LEDGER_SYNC_PREVIEW}」で確認のうえ手動同期してください。\n・基準がない行（基準未作成）は夜間自動同期では基準登録も送信もしません。270秒を超えた場合は続きの位置を「${SH.SYNC_META}」へ保存して中断し、翌日の夜間に続きから処理します（続き用の1回きりトリガーは作りません）。\n・Slack 通知は送信・保留などの変化や停止・エラーがあった夜だけ、件数と状態のみを送ります（レコードID・医師名・備考・患者情報は送りません）。止めたいときは「${M.LEDGER_SYNC_NIGHTLY_OFF}」を押せば夜間自動同期だけを停止できます（施設マスター同期・未返書リマインドのトリガーには影響しません）。`
  );
  pushRow(
    'warn',
    '保留になるルールとA列の見分け方',
    `・N列（返書ステータス）で自動同期してよいのは、変更前・変更後とも「${RS.UNCREATED}」「${RS.NOT_REQUIRED}」または空欄の間の変更だけです。「${RS.COMPLETED}」や「${RS.NOT_APPLICABLE}」が関係する変更はすべて保留になります（ただし台帳と kintone の両方が同じ値に変わっていた場合は競合にせず基準を更新します）。\n・M列（担当医師）が退職医・一覧にない医師名で正規化後に空欄＋退避メモになる場合や、kintone 側も変わっていた場合（競合）、選択肢にない値の場合は送信せず保留になります。\n・送信結果未確認（UNVERIFIED）から保留になった行は、台帳と kintone の L・M・N・R を同じ値にそろえて基準を作り直すまで送られません。\n・保留になった行は、年度別連携台帳の A列セルが薄黄色（#FFF2CC）になり、セルのメモに理由が付きます（メモに値は書きません。A列にもともとメモや背景色がある場合は上書きせず、「${SH.SYNC_META}」と「${SH.SYNC_PREVIEW}」だけに記録します）。保留が解消すると、この同期が付けた薄黄色とメモだけが自動で元に戻ります。`
  );
  pushRow(
    'danger',
    `「${SH.SYNC_META}」の取り扱い注意`,
    `「${SH.SYNC_META}」は非表示の管理用シートで、前回同期時の医師名や備考など患者情報に近い値を含むため、表示・共有しないでください。また、「${SH.SYNC_PREVIEW}」および「${SH.AUDIT_LOG}」にはレコードID・フィールドコード・分類・操作種別のみが記録され、医師名や備考などの値は書き込まれません。`
  );

  return rows;
}

/**
 * マニュアルシートに説明文と書式を一括書き込みする
 * （新しい内容より後ろに古い内容・メモ・書式が残らないようにクリアし、行や列の削除は行わない）
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @param {Array<{type: string, colA: string, colB: string}>=} rowEntriesArg
 */
function writeManualSheetContent(sheet, rowEntriesArg) {
  if (!sheet) return;
  const rowEntries = Array.isArray(rowEntriesArg) && rowEntriesArg.length > 0
    ? rowEntriesArg
    : buildManualSheetRows();
  const numRows = rowEntries.length;
  const numCols = 2;

  const prevLastRow = typeof sheet.getLastRow === 'function' ? sheet.getLastRow() : 0;
  const prevLastCol = typeof sheet.getLastColumn === 'function' ? sheet.getLastColumn() : 0;

  if (typeof ensureSheetMinColumns === 'function') {
    ensureSheetMinColumns(sheet, Math.max(numCols, prevLastCol));
  }
  if (typeof sheet.getMaxRows === 'function' && typeof sheet.insertRowsAfter === 'function') {
    const maxRows = sheet.getMaxRows();
    if (maxRows < numRows && maxRows >= 1) {
      sheet.insertRowsAfter(maxRows, numRows - maxRows);
    }
  }

  // 古い内容・メモ・書式・入力規則・条件付き書式をクリア（行や列の削除は行わない）
  if (typeof sheet.clear === 'function') {
    sheet.clear();
  }
  if (typeof sheet.clearNotes === 'function') {
    sheet.clearNotes();
  }
  if (typeof sheet.setConditionalFormatRules === 'function') {
    sheet.setConditionalFormatRules([]);
  }
  const resetRowSpan = Math.max(prevLastRow, numRows);
  const resetColSpan = Math.max(prevLastCol, numCols);
  if (resetRowSpan > 0 && resetColSpan > 0) {
    const resetRange = sheet.getRange(1, 1, resetRowSpan, resetColSpan);
    if (typeof resetRange.breakApart === 'function') {
      resetRange.breakApart();
    }
    resetRange.clearContent();
    resetRange.clearNote();
    resetRange.clearDataValidations();
    resetRange.setBackground(null);
    resetRange.setBorder(false, false, false, false, false, false);
    resetRange.setNumberFormat('');
    if (typeof resetRange.setFontColor === 'function') resetRange.setFontColor(null);
    if (typeof resetRange.setFontWeight === 'function') resetRange.setFontWeight('normal');
  }

  const values2D = [];
  const backgrounds2D = [];
  const fontWeights2D = [];
  const fontColors2D = [];

  rowEntries.forEach((entry) => {
    values2D.push([entry.colA, entry.colB]);
    if (entry.type === 'title') {
      backgrounds2D.push(['#0F4C5C', '#0F4C5C']);
      fontWeights2D.push(['bold', 'bold']);
      fontColors2D.push(['#FFFFFF', '#E0F2F1']);
    } else if (entry.type === 'notice') {
      backgrounds2D.push(['#E8F0FE', '#E8F0FE']);
      fontWeights2D.push(['bold', 'normal']);
      fontColors2D.push(['#1F4E78', '#1F4E78']);
    } else if (entry.type === 'section') {
      backgrounds2D.push(['#1F4E78', '#1F4E78']);
      fontWeights2D.push(['bold', 'bold']);
      fontColors2D.push(['#FFFFFF', '#E8F0FE']);
    } else if (entry.type === 'subhead') {
      backgrounds2D.push(['#D9E1F2', '#D9E1F2']);
      fontWeights2D.push(['bold', 'bold']);
      fontColors2D.push(['#1F4E78', '#1F4E78']);
    } else if (entry.type === 'warn') {
      backgrounds2D.push(['#FFF2CC', '#FFF2CC']);
      fontWeights2D.push(['bold', 'normal']);
      fontColors2D.push(['#7F6000', '#333333']);
    } else if (entry.type === 'danger') {
      backgrounds2D.push(['#FCE8E6', '#FCE8E6']);
      fontWeights2D.push(['bold', 'normal']);
      fontColors2D.push(['#A50E0E', '#333333']);
    } else {
      backgrounds2D.push(['#F8F9FA', '#FFFFFF']);
      fontWeights2D.push(['bold', 'normal']);
      fontColors2D.push(['#202124', '#202124']);
    }
  });

  const writeRange = sheet.getRange(1, 1, numRows, numCols);
  // 数式として誤解釈されないよう、書き込み前にテキスト書式（@）を設定する
  writeRange.setNumberFormat('@');
  writeRange.setValues(values2D);

  if (typeof writeRange.setBackgrounds === 'function') {
    writeRange.setBackgrounds(backgrounds2D);
  }
  if (typeof writeRange.setFontWeights === 'function') {
    writeRange.setFontWeights(fontWeights2D);
  }
  if (typeof writeRange.setFontColors === 'function') {
    writeRange.setFontColors(fontColors2D);
  }
  writeRange.setHorizontalAlignment('left');
  writeRange.setVerticalAlignment('top');
  if (typeof writeRange.setWrap === 'function') {
    writeRange.setWrap(true);
  }
  writeRange.setBorder(true, true, true, true, true, true, '#D9D9D9', SpreadsheetApp.BorderStyle.SOLID);

  sheet.getRange(1, 1, 1, numCols).setFontSize(12);
  sheet.setColumnWidth(1, 360);
  sheet.setColumnWidth(2, 760);
  sheet.setFrozenRows(2);
  if (typeof sheet.setFrozenColumns === 'function') {
    sheet.setFrozenColumns(0);
  }
}

/**
 * 「📖 使い方マニュアル」タブがないときだけ一番右へ表示タブとして作成し、説明文を書き込む。
 * すでにある場合（空の同名タブを含む）は一切書き込まず、既存の内容・メモ・書式をそのまま保持する。
 * 確認画面を出さず、現在開いているタブも切り替えない（setupAllSheets から安全に呼び出せる）。
 *
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet=} ssArg
 * @return {{created: boolean, sheet: GoogleAppsScript.Spreadsheet.Sheet|null}}
 */
function setupManualSheet(ssArg) {
  const spreadsheet = resolveSpreadsheetArgForManual(ssArg);
  if (!spreadsheet) {
    return { created: false, sheet: null };
  }

  const manualSheetName = getManualSheetName();
  const existing = spreadsheet.getSheetByName(manualSheetName);
  if (existing) {
    return { created: false, sheet: existing };
  }

  const prevActiveSheet =
    typeof spreadsheet.getActiveSheet === 'function' ? spreadsheet.getActiveSheet() : null;
  const rightmostIndex =
    typeof spreadsheet.getSheets === 'function' ? spreadsheet.getSheets().length : undefined;
  const sheet =
    rightmostIndex !== undefined
      ? spreadsheet.insertSheet(manualSheetName, rightmostIndex)
      : spreadsheet.insertSheet(manualSheetName);

  if (typeof sheet.showSheet === 'function') {
    sheet.showSheet();
  }
  writeManualSheetContent(sheet);

  // setupAllSheets 等から呼ばれた際に開いているタブを切り替えないよう元のアクティブタブへ戻す
  if (prevActiveSheet && typeof spreadsheet.setActiveSheet === 'function') {
    spreadsheet.setActiveSheet(prevActiveSheet);
  }

  return { created: true, sheet: sheet };
}

/**
 * 「📖 使い方マニュアル」を作成（未作成時のみ）または既存のまま表示する本体関数
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet=} ssArg
 * @return {{created: boolean, sheet: GoogleAppsScript.Spreadsheet.Sheet|null}}
 */
function openOrCreateManualSheet(ssArg) {
  const spreadsheet = resolveSpreadsheetArgForManual(ssArg);
  if (!spreadsheet) {
    return { created: false, sheet: null };
  }

  const manualSheetName = getManualSheetName();
  const existing = spreadsheet.getSheetByName(manualSheetName);
  if (existing) {
    if (
      typeof existing.isSheetHidden === 'function' &&
      existing.isSheetHidden() &&
      typeof existing.showSheet === 'function'
    ) {
      existing.showSheet();
    }
    if (typeof spreadsheet.setActiveSheet === 'function') {
      spreadsheet.setActiveSheet(existing);
    }
    spreadsheet.toast('既存のマニュアルをそのまま表示しています', manualSheetName, 6);
    return { created: false, sheet: existing };
  }

  const res = setupManualSheet(spreadsheet);
  if (res.sheet) {
    if (typeof res.sheet.showSheet === 'function') {
      res.sheet.showSheet();
    }
    if (typeof spreadsheet.setActiveSheet === 'function') {
      spreadsheet.setActiveSheet(res.sheet);
    }
  }
  spreadsheet.toast(`「${manualSheetName}」を新しく作成して表示しました。`, manualSheetName, 6);
  return res;
}

/**
 * メニュー「⚙️ 初期設定・メンテナンス ＞ 📖 使い方マニュアルを作成・表示」用エントリポイント
 * （GAS がイベント引数を渡してもスプレッドシート引数と取り違えない専用ラッパー）
 */
function openOrCreateManualSheetMenu() {
  return openOrCreateManualSheet();
}

/**
 * 確認画面（YES/NO）を出したうえで、既存の「📖 使い方マニュアル」を日付付き控えタブへコピーしてから
 * 最新版の内容に書き換える本体関数。
 * UI が使えない場合・YES 以外の返答・控え作成失敗時は元のタブを一切変更しない。
 *
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet=} ssArg
 * @param {Date=} nowDateArg テスト用日時（省略時は現在日時）
 * @return {{
 *   recreated: boolean,
 *   createdNew: boolean,
 *   backupSheetName: string,
 *   reason: string
 * }}
 */
function recreateManualSheetWithBackup(ssArg, nowDateArg) {
  const spreadsheet = resolveSpreadsheetArgForManual(ssArg);
  if (!spreadsheet) {
    return { recreated: false, createdNew: false, backupSheetName: '', reason: 'NO_SPREADSHEET' };
  }

  // 確認画面（SpreadsheetApp.getUi().alert）が使えない場合は一切変更せず停止
  let ui = null;
  try {
    if (typeof SpreadsheetApp !== 'undefined' && typeof SpreadsheetApp.getUi === 'function') {
      ui = SpreadsheetApp.getUi();
    }
  } catch (_) {
    ui = null;
  }
  if (!ui || typeof ui.alert !== 'function' || !ui.ButtonSet || !ui.Button) {
    spreadsheet.toast(
      '確認画面を表示できないため、マニュアルの再作成を中止しました（シートは変更していません）。',
      '⚠️ マニュアル再作成中止',
      6
    );
    return { recreated: false, createdNew: false, backupSheetName: '', reason: 'UI_UNAVAILABLE' };
  }

  const manualSheetName = getManualSheetName();
  const existingSheet = spreadsheet.getSheetByName(manualSheetName);
  const promptText = existingSheet
    ? `現在の「${manualSheetName}」を日付付きの控えタブ（${getManualBackupSheetPrefix()}YYYYMMDD-HHMM）として保存してから、元のタブを最新版に書き換えます。\n\n実行してもよろしいですか？（控えタブは自動で削除されません）`
    : `「${manualSheetName}」タブが見つかりません。最新版の内容で新しく作成しますか？（既存タブがないため控えタブは作成されません）`;

  const response = ui.alert(
    '📖 使い方マニュアルの最新版再作成確認',
    promptText,
    ui.ButtonSet.YES_NO
  );
  if (response !== ui.Button.YES) {
    spreadsheet.toast(
      'マニュアルの再作成をキャンセルしました（シートは変更していません）。',
      'ℹ️ キャンセル',
      5
    );
    return { recreated: false, createdNew: false, backupSheetName: '', reason: 'CANCELLED' };
  }

  // 既存タブがある場合は、書き換える前に必ず copyTo で控えを保存し、失敗時は元タブを一切変更せず停止する
  let backupSheetName = '';
  if (existingSheet) {
    const getSheetIdentity = (sh) => {
      if (!sh || typeof sh !== 'object') return null;
      if (typeof sh.getSheetId === 'function') {
        try {
          const sid = sh.getSheetId();
          if (sid !== undefined && sid !== null && sid !== '') {
            return { hasId: true, id: sid, ref: sh };
          }
        } catch (_) {
          // getSheetId() が使えない場合は参照比較へフォールバック
        }
      }
      return { hasId: false, id: null, ref: sh };
    };
    const isSameSheetIdentity = (a, b) => {
      if (!a || !b) return false;
      if (a.ref === b.ref) return true;
      if (a.hasId && b.hasId && a.id === b.id) return true;
      return false;
    };

    const preExistingIdentities = [];
    const existingIdentity = getSheetIdentity(existingSheet);
    if (existingIdentity) {
      preExistingIdentities.push(existingIdentity);
    }
    if (typeof spreadsheet.getSheets === 'function') {
      const beforeSheets = spreadsheet.getSheets() || [];
      beforeSheets.forEach((sh) => {
        const ident = getSheetIdentity(sh);
        if (ident) preExistingIdentities.push(ident);
      });
    }

    let createdBackupSheet = null;
    try {
      if (typeof existingSheet.copyTo !== 'function') {
        throw new Error('シートのコピー機能（copyTo）を利用できません。');
      }
      backupSheetName = buildUniqueManualBackupSheetName(spreadsheet, nowDateArg);
      createdBackupSheet = existingSheet.copyTo(spreadsheet);
      if (!createdBackupSheet || typeof createdBackupSheet.setName !== 'function') {
        throw new Error('控えタブの作成結果を取得できませんでした。');
      }
      createdBackupSheet.setName(backupSheetName);
      if (!spreadsheet.getSheetByName(backupSheetName)) {
        throw new Error('控えタブの保存確認に失敗しました。');
      }
    } catch (backupErr) {
      let cleanupStatus = 'NONE'; // 'NONE' | 'DELETED' | 'FAILED'
      if (createdBackupSheet) {
        const createdIdentity = getSheetIdentity(createdBackupSheet);
        const isPreExisting = preExistingIdentities.some((pre) =>
          isSameSheetIdentity(pre, createdIdentity)
        );
        if (!isPreExisting) {
          try {
            if (typeof spreadsheet.deleteSheet !== 'function') {
              throw new Error('シート削除機能（deleteSheet）を利用できません。');
            }
            spreadsheet.deleteSheet(createdBackupSheet);
            cleanupStatus = 'DELETED';
          } catch (_) {
            cleanupStatus = 'FAILED';
            Logger.log('[マニュアル再作成中止] 控え作成失敗時に作成したコピーの削除にも失敗しました。');
          }
        }
      }
      const safeMsg =
        backupErr && backupErr.message ? String(backupErr.message) : '控えタブの保存に失敗しました。';
      Logger.log(`[マニュアル再作成中止] 控え保存失敗: ${safeMsg}`);
      let toastMsg = `現在のマニュアルの控え保存に失敗したため、「${manualSheetName}」は書き換えずに停止しました。`;
      if (cleanupStatus === 'DELETED') {
        toastMsg += '（今回作成途中のコピーのタブは削除しました）';
      } else if (cleanupStatus === 'FAILED') {
        toastMsg += ' 作成途中のコピーのタブが残っている可能性があります。内容を確認してください。';
      }
      spreadsheet.toast(toastMsg, '🚨 マニュアル再作成中止', 10);
      return { recreated: false, createdNew: false, backupSheetName: '', reason: 'BACKUP_FAILED' };
    }
  }

  let targetSheet = existingSheet;
  let createdNew = false;
  if (!targetSheet) {
    const rightmostIndex =
      typeof spreadsheet.getSheets === 'function' ? spreadsheet.getSheets().length : undefined;
    targetSheet =
      rightmostIndex !== undefined
        ? spreadsheet.insertSheet(manualSheetName, rightmostIndex)
        : spreadsheet.insertSheet(manualSheetName);
    createdNew = true;
  }

  if (typeof targetSheet.showSheet === 'function') {
    targetSheet.showSheet();
  }
  writeManualSheetContent(targetSheet);

  if (typeof spreadsheet.setActiveSheet === 'function') {
    spreadsheet.setActiveSheet(targetSheet);
  }

  const doneMsg = backupSheetName
    ? `控えタブ「${backupSheetName}」を保存したうえで、「${manualSheetName}」を最新版に再作成しました。`
    : `「${manualSheetName}」を最新版で新しく作成しました。`;
  spreadsheet.toast(doneMsg, '📖 マニュアル再作成完了', 8);

  return {
    recreated: true,
    createdNew: createdNew,
    backupSheetName: backupSheetName,
    reason: 'OK',
  };
}

/**
 * メニュー「⚙️ 初期設定・メンテナンス ＞ 📖 使い方マニュアルを最新版で再作成」用エントリポイント
 * （GAS がイベント引数を渡しても引数を取り違えない専用ラッパー）
 */
function recreateManualSheetMenu() {
  return recreateManualSheetWithBackup();
}

// ============================================================================
// 🔄 台帳→kintone 手動同期（L・M・N・R列）・差分プレビュー・基準作成・項目定義チェック
// ============================================================================

const LEDGER_SYNC_HOLD_NOTE_PREFIX = '[台帳同期保留] ';

const LEDGER_SYNC_META_HEADERS = Object.freeze([
  'kintoneレコードID',
  '台帳シート名',
  '基準_当院担当診療科',
  '基準_担当医師',
  '基準_返書ステータス',
  '基準_備考・連絡事項',
  '基準_$revision',
  '最終同期日時',
  '状態',
  '保留理由',
]);

const LEDGER_SYNC_PREVIEW_HEADERS = Object.freeze([
  '実行日時',
  '台帳シート名',
  'kintoneレコードID',
  '項目（フィールドコード）',
  '分類',
  '理由',
]);

const LEDGER_SYNC_AUDIT_HEADERS = Object.freeze([
  '日時',
  'kintoneレコードID',
  'フィールドコード',
  '操作',
  '実行方法',
]);

const LEDGER_SYNC_CATEGORY = Object.freeze({
  SEND_PLANNED: '送信予定',
  HOLD_KINTONE_CHANGED: 'kintone側変更で保留',
  HOLD_BOTH_CHANGED: '両側変更で保留',
  NO_BASELINE_MATCH: '基準未作成（一致→基準登録候補）',
  NO_BASELINE_DIFF: '基準未作成（不一致→要確認）',
  OPTION_ERROR: '選択肢エラー',
  NEEDS_REVIEW: '要確認（ID重複・ID不正・kintoneにレコードなし）',
  UNVERIFIED: 'UNVERIFIED',
  BASELINE_UPDATE_CANDIDATE: '基準更新の候補',
  HOLD_RULE: 'ルール保留（要確認）',
  UNCHANGED: '変更なし',
});

const LEDGER_SYNC_META_STATUS = Object.freeze({
  SYNCED: '同期済',
  HELD: '保留',
  UNVERIFIED: 'UNVERIFIED',
});

const LEDGER_SYNC_AUDIT_OP = Object.freeze({
  SEND: '送信',
  HOLD: '保留',
  CONFLICT: '競合',
  UNVERIFIED: 'UNVERIFIED',
  BASELINE_CREATE: '基準作成',
  BASELINE_UPDATE: '基準更新',
  HOLD_RESOLVED: '保留解消',
  OPTION_ERROR: '選択肢エラー',
  STOPPED_OVER_LIMIT: '停止（件数超過）',
});

const LEDGER_SYNC_AUDIT_METHOD = Object.freeze({
  MANUAL: '手動',
  NIGHTLY: '夜間自動',
});

// UNVERIFIED 由来の保留を他の保留と区別するための定型短文（値は一切含めない）
const LEDGER_SYNC_UNVERIFIED_HOLD_REASON = '送信結果未確認（要確認）';
const LEDGER_SYNC_UNVERIFIED_MISSING_HOLD_REASON = '送信結果未確認（レコード確認不可・要確認）';

/**
 * 同期メタの行が「UNVERIFIED（送信結果未確認）から移行した保留」かを判定する
 * @param {Object|null} metaEntry
 * @return {boolean}
 */
function isUnverifiedDerivedHoldMeta(metaEntry) {
  if (!metaEntry || metaEntry.status !== LEDGER_SYNC_META_STATUS.HELD) {
    return false;
  }
  const reason = String(metaEntry.holdReason || '').trim();
  return (
    reason === LEDGER_SYNC_UNVERIFIED_HOLD_REASON ||
    reason === LEDGER_SYNC_UNVERIFIED_MISSING_HOLD_REASON ||
    reason.startsWith('送信結果未確認') ||
    reason.startsWith('前回送信結果未確認')
  );
}

/**
 * メニューイベント引数とテスト用引数（Spreadsheet または options オブジェクト）を安全に判別する
 * @param {*=} arg
 * @return {{ss: GoogleAppsScript.Spreadsheet.Spreadsheet|null, nowFn: function(): number, timeBudgetMs: number, chunkSize: number}}
 */
function resolveLedgerSyncOptions(arg) {
  let ss = null;
  let opts = {};
  if (arg && typeof arg === 'object') {
    if (typeof arg.getSheetByName === 'function') {
      ss = arg;
    } else if (
      (arg.ss && typeof arg.ss.getSheetByName === 'function') ||
      typeof arg.nowFn === 'function' ||
      Number(arg.timeBudgetMs) > 0 ||
      Number(arg.chunkSize) > 0
    ) {
      opts = arg;
      ss = arg.ss || null;
    }
  }
  if (!ss && typeof SpreadsheetApp !== 'undefined' && typeof SpreadsheetApp.getActiveSpreadsheet === 'function') {
    try {
      ss = SpreadsheetApp.getActiveSpreadsheet();
    } catch (_) {
      ss = null;
    }
  }
  const nowFn = typeof opts.nowFn === 'function' ? opts.nowFn : () => Date.now();
  const timeBudgetMs =
    Number(opts.timeBudgetMs) > 0
      ? Number(opts.timeBudgetMs)
      : SANTE_CONFIG.BATCH_LIMITS.TIME_BUDGET_MS || 270000;
  const chunkSize =
    Number(opts.chunkSize) > 0
      ? Math.min(Number(opts.chunkSize), SANTE_CONFIG.KINTONE.BATCH_LIMIT || 100)
      : Math.min(SANTE_CONFIG.KINTONE.BATCH_LIMIT || 100, 100);
  return {
    ss: ss,
    nowFn: nowFn,
    timeBudgetMs: timeBudgetMs,
    chunkSize: chunkSize,
  };
}

/**
 * SpreadsheetApp.getUi() を安全に取得する（UI不可または例外時は null）
 * @return {GoogleAppsScript.Base.Ui|null}
 */
function getLedgerSyncUiSafe() {
  let ui = null;
  try {
    if (typeof SpreadsheetApp !== 'undefined' && typeof SpreadsheetApp.getUi === 'function') {
      ui = SpreadsheetApp.getUi();
    }
  } catch (_) {
    ui = null;
  }
  if (!ui || typeof ui.alert !== 'function' || !ui.ButtonSet || !ui.Button) {
    return null;
  }
  return ui;
}

/**
 * Asia/Tokyo の現在日時文字列（yyyy-MM-dd HH:mm:ss）を返す
 * @param {number=} epochMs
 * @return {string}
 */
function formatLedgerSyncTimestampJst(epochMs) {
  const dt = typeof epochMs === 'number' && !isNaN(epochMs) ? new Date(epochMs) : new Date();
  return Utilities.formatDate(dt, 'Asia/Tokyo', 'yyyy-MM-dd HH:mm:ss');
}

/**
 * 名前が「年度_連携台帳」で終わるすべての台帳シートを取得する
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} spreadsheet
 * @return {Array<GoogleAppsScript.Spreadsheet.Sheet>}
 */
function getAllFiscalLedgerSheets(spreadsheet) {
  if (!spreadsheet || typeof spreadsheet.getSheets !== 'function') return [];
  const suffix = SANTE_CONFIG.SHEETS.LEDGER_SUFFIX;
  return spreadsheet.getSheets().filter((sh) => {
    const name = typeof sh.getName === 'function' ? String(sh.getName() || '') : '';
    return Boolean(name) && name.endsWith(suffix);
  });
}

/**
 * 台帳および kintone の L・M・N・R の4項目を新規登録（POST）と同一ロジックで正規化する
 * （既存の normalizeOurDeptAndDoctor / mergeExtraNoteIntoRemarks を変更せずそのまま利用）
 *
 * @param {*} rawDept
 * @param {*} rawDoctor
 * @param {*} rawReplyStatus
 * @param {*} rawRemarks
 * @return {{
 *   ourDept: string,
 *   ourDoctor: string,
 *   replyStatus: string,
 *   remarks: string,
 *   extraNote: string,
 *   hasDoctorFallbackToBlank: boolean,
 *   hasDeptFallbackToBlank: boolean
 * }}
 */
function normalizeLedgerSyncFields(rawDept, rawDoctor, rawReplyStatus, rawRemarks) {
  const deptStr = String(rawDept !== undefined && rawDept !== null ? rawDept : '').trim();
  const docStr = String(rawDoctor !== undefined && rawDoctor !== null ? rawDoctor : '').trim();
  const remarksStr = String(rawRemarks !== undefined && rawRemarks !== null ? rawRemarks : '').trim();
  const replyStatusStr = String(
    rawReplyStatus !== undefined && rawReplyStatus !== null ? rawReplyStatus : ''
  ).trim();

  const normalizedOur = normalizeOurDeptAndDoctor(deptStr, docStr, '', remarksStr);
  const finalRemarks = mergeExtraNoteIntoRemarks(remarksStr, normalizedOur.extraNote);
  const extraNoteStr = String(normalizedOur.extraNote || '');

  return {
    ourDept: String(normalizedOur.dept || ''),
    ourDoctor: String(normalizedOur.doctor || ''),
    replyStatus: replyStatusStr,
    remarks: finalRemarks,
    extraNote: extraNoteStr,
    hasDoctorFallbackToBlank:
      Boolean(docStr) && !normalizedOur.doctor && extraNoteStr.includes('旧/他担当医:'),
    hasDeptFallbackToBlank:
      Boolean(deptStr) && !normalizedOur.dept && extraNoteStr.includes('当院科:'),
  };
}

/**
 * すべての「〜年度_連携台帳」シートからデータ行を読み取り、A列IDの妥当性・重複を判定する
 *
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} spreadsheet
 * @return {{
 *   ledgerSheetCount: number,
 *   rows: Array<{
 *     sheet: GoogleAppsScript.Spreadsheet.Sheet,
 *     sheetName: string,
 *     rowNumber: number,
 *     recordId: string,
 *     isValidId: boolean,
 *     isDuplicateId: boolean,
 *     rawDept: string,
 *     rawDoctor: string,
 *     rawReplyStatus: string,
 *     rawRemarks: string,
 *     norm: {ourDept: string, ourDoctor: string, replyStatus: string, remarks: string, extraNote: string, hasDoctorFallbackToBlank: boolean, hasDeptFallbackToBlank: boolean}
 *   }>,
 *   validUniqueIds: Array<string>,
 *   rowByIdMap: Map<string, Object>
 * }}
 */
function scanAllLedgerSyncRows(spreadsheet) {
  const ledgerSheets = getAllFiscalLedgerSheets(spreadsheet);
  const colNum = SANTE_CONFIG.LEDGER_COLUMNS.COL_NUM;
  const maxHeaderCol = SANTE_CONFIG.LEDGER_COLUMNS.HEADERS.length;
  const rawRows = [];
  const idCountMap = new Map();

  ledgerSheets.forEach((sheet) => {
    const sheetName = sheet.getName();
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) return;
    const readCols = Math.max(sheet.getLastColumn(), colNum.REMARKS, maxHeaderCol);
    const safeReadCols =
      typeof sheet.getMaxColumns === 'function' ? Math.min(readCols, sheet.getMaxColumns()) : readCols;
    if (safeReadCols < colNum.KINTONE_RECORD_ID) return;

    const values = sheet.getRange(2, 1, lastRow - 1, safeReadCols).getValues();
    for (let i = 0; i < values.length; i++) {
      const rowArr = values[i];
      const hasAnyValue = rowArr.some(
        (v) => v !== undefined && v !== null && String(v).trim() !== ''
      );
      if (!hasAnyValue) continue;

      const recordId = String(rowArr[colNum.KINTONE_RECORD_ID - 1] !== undefined && rowArr[colNum.KINTONE_RECORD_ID - 1] !== null ? rowArr[colNum.KINTONE_RECORD_ID - 1] : '').trim();
      const isValidId = /^\d+$/.test(recordId);
      if (isValidId) {
        idCountMap.set(recordId, (idCountMap.get(recordId) || 0) + 1);
      }

      const rawDept =
        safeReadCols >= colNum.OUR_DEPT ? rowArr[colNum.OUR_DEPT - 1] : '';
      const rawDoctor =
        safeReadCols >= colNum.OUR_DOCTOR ? rowArr[colNum.OUR_DOCTOR - 1] : '';
      const rawReplyStatus =
        safeReadCols >= colNum.REPLY_STATUS ? rowArr[colNum.REPLY_STATUS - 1] : '';
      const rawRemarks =
        safeReadCols >= colNum.REMARKS ? rowArr[colNum.REMARKS - 1] : '';

      rawRows.push({
        sheet: sheet,
        sheetName: sheetName,
        rowNumber: i + 2,
        recordId: recordId,
        isValidId: isValidId,
        isDuplicateId: false,
        rawDept: String(rawDept !== undefined && rawDept !== null ? rawDept : ''),
        rawDoctor: String(rawDoctor !== undefined && rawDoctor !== null ? rawDoctor : ''),
        rawReplyStatus: String(rawReplyStatus !== undefined && rawReplyStatus !== null ? rawReplyStatus : ''),
        rawRemarks: String(rawRemarks !== undefined && rawRemarks !== null ? rawRemarks : ''),
        norm: normalizeLedgerSyncFields(rawDept, rawDoctor, rawReplyStatus, rawRemarks),
      });
    }
  });

  const validUniqueIds = [];
  const rowByIdMap = new Map();
  rawRows.forEach((entry) => {
    if (entry.isValidId && (idCountMap.get(entry.recordId) || 0) > 1) {
      entry.isDuplicateId = true;
    } else if (entry.isValidId) {
      validUniqueIds.push(entry.recordId);
      rowByIdMap.set(entry.recordId, entry);
    }
  });

  validUniqueIds.sort((a, b) => Number(a) - Number(b));

  return {
    ledgerSheetCount: ledgerSheets.length,
    rows: rawRows,
    validUniqueIds: validUniqueIds,
    rowByIdMap: rowByIdMap,
  };
}

/**
 * 送信直前のチャンク対象行だけをシート名・行番号でピンポイント読み直しする。
 * - ずれがない場合は対象行（連続区間まとめ）のみ全列読取・正規化し、全年度シートの A列（ID列）だけで重複 ID 増加がないか確認する。
 * - シート消失・行番号範囲外・A列レコードID不一致（行ずれ）・同一IDの他行/他シート重複増加を検知した場合は、
 *   安全のため scanAllLedgerSyncRows(spreadsheet) の全件読み直しへフォールバックする。
 *
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} spreadsheet
 * @param {Array<{rowEntry: {sheetName: string, rowNumber: number, recordId: string}}>} chunkItems
 * @return {{
 *   rowByIdMap: Map<string, Object>,
 *   usedFullScanFallback: boolean,
 *   fallbackReason: string
 * }}
 */
function readFreshLedgerSyncRowsForChunk(spreadsheet, chunkItems) {
  const items = Array.isArray(chunkItems) ? chunkItems : [];
  if (items.length === 0) {
    return {
      rowByIdMap: new Map(),
      usedFullScanFallback: false,
      fallbackReason: '',
    };
  }

  const fallbackFullScan = (reason) => {
    const fullScan = scanAllLedgerSyncRows(spreadsheet);
    return {
      rowByIdMap: fullScan.rowByIdMap,
      usedFullScanFallback: true,
      fallbackReason: reason,
    };
  };

  const colNum = SANTE_CONFIG.LEDGER_COLUMNS.COL_NUM;
  const maxHeaderCol = SANTE_CONFIG.LEDGER_COLUMNS.HEADERS.length;
  const chunkIdSet = new Set();
  const bySheetName = new Map();

  for (let i = 0; i < items.length; i++) {
    const rowEntry = items[i] && items[i].rowEntry ? items[i].rowEntry : null;
    const recId = rowEntry && rowEntry.recordId ? String(rowEntry.recordId).trim() : '';
    const sheetName = rowEntry && rowEntry.sheetName ? String(rowEntry.sheetName) : '';
    const rowNumber = rowEntry ? Number(rowEntry.rowNumber) : 0;

    if (!recId || !sheetName || !Number.isInteger(rowNumber) || rowNumber < 2) {
      return fallbackFullScan('INVALID_TARGET_METADATA');
    }
    if (chunkIdSet.has(recId)) {
      return fallbackFullScan('DUPLICATE_IN_CHUNK');
    }
    chunkIdSet.add(recId);

    if (!bySheetName.has(sheetName)) {
      bySheetName.set(sheetName, []);
    }
    bySheetName.get(sheetName).push({ recordId: recId, rowNumber: rowNumber });
  }

  const rowByIdMap = new Map();

  // (1) 対象行だけをシート別・連続行区間まとめで読み直し、A列レコードIDの一致を検証
  for (const [sheetName, targetList] of bySheetName.entries()) {
    const sheet = spreadsheet ? spreadsheet.getSheetByName(sheetName) : null;
    if (!sheet) {
      return fallbackFullScan('SHEET_MISSING');
    }
    const lastRow = sheet.getLastRow();
    const readCols = Math.max(sheet.getLastColumn(), colNum.REMARKS, maxHeaderCol);
    const safeReadCols =
      typeof sheet.getMaxColumns === 'function' ? Math.min(readCols, sheet.getMaxColumns()) : readCols;
    if (safeReadCols < colNum.KINTONE_RECORD_ID) {
      return fallbackFullScan('INSUFFICIENT_COLUMNS');
    }

    targetList.sort((a, b) => a.rowNumber - b.rowNumber);
    for (let i = 0; i < targetList.length; i++) {
      if (targetList[i].rowNumber > lastRow) {
        return fallbackFullScan('ROW_OUT_OF_RANGE');
      }
    }

    // 連続する行番号を1回の getRange().getValues() にまとめて RPC と読取行数を最小化
    let runStartIdx = 0;
    while (runStartIdx < targetList.length) {
      let runEndIdx = runStartIdx;
      while (
        runEndIdx + 1 < targetList.length &&
        targetList[runEndIdx + 1].rowNumber === targetList[runEndIdx].rowNumber + 1
      ) {
        runEndIdx++;
      }

      const startRow = targetList[runStartIdx].rowNumber;
      const runCount = runEndIdx - runStartIdx + 1;
      const values = sheet.getRange(startRow, 1, runCount, safeReadCols).getValues();

      for (let j = 0; j < runCount; j++) {
        const expected = targetList[runStartIdx + j];
        const rowArr = values[j] || [];
        const actualId = String(
          rowArr[colNum.KINTONE_RECORD_ID - 1] !== undefined && rowArr[colNum.KINTONE_RECORD_ID - 1] !== null
            ? rowArr[colNum.KINTONE_RECORD_ID - 1]
            : ''
        ).trim();

        if (actualId !== expected.recordId) {
          // 行ずれまたは行消失を検知 → 誤送信防止のため全件読み直しへ切替
          return fallbackFullScan('ROW_ID_MISMATCH');
        }

        const rawDept = safeReadCols >= colNum.OUR_DEPT ? rowArr[colNum.OUR_DEPT - 1] : '';
        const rawDoctor = safeReadCols >= colNum.OUR_DOCTOR ? rowArr[colNum.OUR_DOCTOR - 1] : '';
        const rawReplyStatus = safeReadCols >= colNum.REPLY_STATUS ? rowArr[colNum.REPLY_STATUS - 1] : '';
        const rawRemarks = safeReadCols >= colNum.REMARKS ? rowArr[colNum.REMARKS - 1] : '';

        rowByIdMap.set(actualId, {
          sheet: sheet,
          sheetName: sheetName,
          rowNumber: expected.rowNumber,
          recordId: actualId,
          isValidId: true,
          isDuplicateId: false,
          rawDept: String(rawDept !== undefined && rawDept !== null ? rawDept : ''),
          rawDoctor: String(rawDoctor !== undefined && rawDoctor !== null ? rawDoctor : ''),
          rawReplyStatus: String(rawReplyStatus !== undefined && rawReplyStatus !== null ? rawReplyStatus : ''),
          rawRemarks: String(rawRemarks !== undefined && rawRemarks !== null ? rawRemarks : ''),
          norm: normalizeLedgerSyncFields(rawDept, rawDoctor, rawReplyStatus, rawRemarks),
        });
      }

      runStartIdx = runEndIdx + 1;
    }
  }

  // (2) 全年度台帳シートの A列（1列のみ）で対象IDの重複増加がないか軽量確認
  const ledgerSheets = getAllFiscalLedgerSheets(spreadsheet);
  const idCountMap = new Map();
  for (let s = 0; s < ledgerSheets.length; s++) {
    const sh = ledgerSheets[s];
    const lastRow = sh.getLastRow();
    if (lastRow < 2) continue;
    const colAValues = sh.getRange(2, colNum.KINTONE_RECORD_ID, lastRow - 1, 1).getValues();
    for (let r = 0; r < colAValues.length; r++) {
      const cellVal = colAValues[r] && colAValues[r][0] !== undefined && colAValues[r][0] !== null
        ? String(colAValues[r][0]).trim()
        : '';
      if (cellVal && chunkIdSet.has(cellVal)) {
        idCountMap.set(cellVal, (idCountMap.get(cellVal) || 0) + 1);
      }
    }
  }

  for (const id of chunkIdSet) {
    if ((idCountMap.get(id) || 0) !== 1) {
      return fallbackFullScan('DUPLICATE_OR_MISSING_ID');
    }
  }

  return {
    rowByIdMap: rowByIdMap,
    usedFullScanFallback: false,
    fallbackReason: '',
  };
}

/**
 * 「🔒 同期メタ」シートから現在の基準レコードと270秒中断再開カーソルを読み取る（未作成でもシートは作らない）
 *
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} spreadsheet
 * @return {{
 *   exists: boolean,
 *   metaMap: Map<string, {
 *     recordId: string,
 *     ledgerSheetName: string,
 *     ourDept: string,
 *     ourDoctor: string,
 *     replyStatus: string,
 *     remarks: string,
 *     revision: string,
 *     syncedAt: string,
 *     status: string,
 *     holdReason: string
 *   }>,
 *   resumeAfterId: string,
 *   resumeTimestamp: string
 * }}
 */
function readSyncMetaState(spreadsheet) {
  const metaSheetName = SANTE_CONFIG.SHEETS.SYNC_META || '🔒 同期メタ';
  const sheet = spreadsheet ? spreadsheet.getSheetByName(metaSheetName) : null;
  const metaMap = new Map();
  if (!sheet) {
    return { exists: false, metaMap: metaMap, resumeAfterId: '', resumeTimestamp: '' };
  }

  const lastRow = sheet.getLastRow();
  if (lastRow >= 2) {
    const numCols = Math.min(LEDGER_SYNC_META_HEADERS.length, typeof sheet.getMaxColumns === 'function' ? sheet.getMaxColumns() : 10);
    const values = sheet.getRange(2, 1, lastRow - 1, numCols).getValues();
    values.forEach((row) => {
      const id = String(row[0] !== undefined && row[0] !== null ? row[0] : '').trim();
      if (!id) return;
      metaMap.set(id, {
        recordId: id,
        ledgerSheetName: String(row[1] || ''),
        ourDept: String(row[2] !== undefined && row[2] !== null ? row[2] : ''),
        ourDoctor: String(row[3] !== undefined && row[3] !== null ? row[3] : ''),
        replyStatus: String(row[4] !== undefined && row[4] !== null ? row[4] : ''),
        remarks: String(row[5] !== undefined && row[5] !== null ? row[5] : ''),
        revision: String(row[6] !== undefined && row[6] !== null ? row[6] : '').trim(),
        syncedAt: String(row[7] || ''),
        status: String(row[8] || '').trim(),
        holdReason: String(row[9] || ''),
      });
    });
  }

  let resumeAfterId = '';
  let resumeTimestamp = '';
  const maxCols = typeof sheet.getMaxColumns === 'function' ? sheet.getMaxColumns() : 13;
  if (maxCols >= 13 && lastRow >= 2) {
    const cursorVals = sheet.getRange(2, 12, 1, 2).getValues()[0];
    resumeAfterId = String(cursorVals[0] !== undefined && cursorVals[0] !== null ? cursorVals[0] : '').trim();
    resumeTimestamp = String(cursorVals[1] || '').trim();
  }

  return {
    exists: true,
    metaMap: metaMap,
    resumeAfterId: resumeAfterId,
    resumeTimestamp: resumeTimestamp,
  };
}

/**
 * 「🔒 同期メタ」シートを取得または新規作成（必ず非表示・既存アクティブタブは維持）する
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} spreadsheet
 * @return {GoogleAppsScript.Spreadsheet.Sheet}
 */
function getOrCreateSyncMetaSheet(spreadsheet) {
  const metaSheetName = SANTE_CONFIG.SHEETS.SYNC_META || '🔒 同期メタ';
  let sheet = spreadsheet.getSheetByName(metaSheetName);
  if (!sheet) {
    const prevActive =
      typeof spreadsheet.getActiveSheet === 'function' ? spreadsheet.getActiveSheet() : null;
    const rightmostIndex =
      typeof spreadsheet.getSheets === 'function' ? spreadsheet.getSheets().length : undefined;
    sheet =
      rightmostIndex !== undefined
        ? spreadsheet.insertSheet(metaSheetName, rightmostIndex)
        : spreadsheet.insertSheet(metaSheetName);
    if (typeof sheet.hideSheet === 'function') {
      sheet.hideSheet();
    }
    if (prevActive && typeof spreadsheet.setActiveSheet === 'function') {
      spreadsheet.setActiveSheet(prevActive);
    }
  } else if (typeof sheet.hideSheet === 'function') {
    sheet.hideSheet();
  }

  if (typeof ensureSheetMinColumns === 'function') {
    ensureSheetMinColumns(sheet, 13);
  }
  sheet.getRange(1, 1, 1, LEDGER_SYNC_META_HEADERS.length).setNumberFormat('@').setValues([LEDGER_SYNC_META_HEADERS]);
  sheet.getRange(1, 12, 1, 2).setNumberFormat('@').setValues([['中断再開カーソル', '中断記録日時']]);
  sheet.setFrozenRows(1);
  return sheet;
}

/**
 * 「🔒 同期メタ」シートへ全基準レコードと270秒中断カーソル（L2:M2）を一括保存する
 * （行や列の削除は行わず、余剰旧行は clearContent() でクリアする）
 *
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} spreadsheet
 * @param {Map<string, Object>} metaMap
 * @param {string} resumeAfterId
 * @param {string} resumeTimestamp
 */
function writeSyncMetaRecordsAndCursor(spreadsheet, metaMap, resumeAfterId, resumeTimestamp) {
  const sheet = getOrCreateSyncMetaSheet(spreadsheet);
  const prevLastRow = sheet.getLastRow();
  const sortedEntries = Array.from(metaMap.values()).sort(
    (a, b) => Number(a.recordId) - Number(b.recordId)
  );
  const neededRows = Math.max(sortedEntries.length + 1, 2);
  if (typeof sheet.getMaxRows === 'function' && typeof sheet.insertRowsAfter === 'function') {
    const maxRows = sheet.getMaxRows();
    if (maxRows < neededRows && maxRows >= 1) {
      sheet.insertRowsAfter(maxRows, neededRows - maxRows);
    }
  }

  if (prevLastRow >= 2) {
    sheet.getRange(2, 1, prevLastRow - 1, LEDGER_SYNC_META_HEADERS.length).clearContent();
  }
  if (sortedEntries.length > 0) {
    const matrix = sortedEntries.map((e) => [
      String(e.recordId || ''),
      String(e.ledgerSheetName || ''),
      String(e.ourDept !== undefined && e.ourDept !== null ? e.ourDept : ''),
      String(e.ourDoctor !== undefined && e.ourDoctor !== null ? e.ourDoctor : ''),
      String(e.replyStatus !== undefined && e.replyStatus !== null ? e.replyStatus : ''),
      String(e.remarks !== undefined && e.remarks !== null ? e.remarks : ''),
      String(e.revision !== undefined && e.revision !== null ? e.revision : ''),
      String(e.syncedAt || ''),
      String(e.status || ''),
      String(e.holdReason || ''),
    ]);
    sheet
      .getRange(2, 1, matrix.length, LEDGER_SYNC_META_HEADERS.length)
      .setNumberFormat('@')
      .setValues(matrix);
  }

  sheet
    .getRange(2, 12, 1, 2)
    .setNumberFormat('@')
    .setValues([[String(resumeAfterId || ''), String(resumeTimestamp || '')]]);

  if (typeof sheet.hideSheet === 'function') {
    sheet.hideSheet();
  }
}

/**
 * 「🔎 同期プレビュー」シートを作成（未作成時のみ）し、前回内容をクリアして結果を書き出す
 * ※値（医師名・備考等）は一切書き込まない。シート・行・列の削除も行わない。
 *
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} spreadsheet
 * @param {Array<Array<string>>} previewRows [実行日時, 台帳シート名, kintoneレコードID, 項目, 分類, 理由]
 * @return {GoogleAppsScript.Spreadsheet.Sheet}
 */
function writeSyncPreviewSheet(spreadsheet, previewRows) {
  const sheetName = SANTE_CONFIG.SHEETS.SYNC_PREVIEW || '🔎 同期プレビュー';
  let sheet = spreadsheet.getSheetByName(sheetName);
  if (!sheet) {
    const rightmostIndex =
      typeof spreadsheet.getSheets === 'function' ? spreadsheet.getSheets().length : undefined;
    sheet =
      rightmostIndex !== undefined
        ? spreadsheet.insertSheet(sheetName, rightmostIndex)
        : spreadsheet.insertSheet(sheetName);
  }
  if (typeof sheet.showSheet === 'function') {
    sheet.showSheet();
  }
  if (typeof ensureSheetMinColumns === 'function') {
    ensureSheetMinColumns(sheet, LEDGER_SYNC_PREVIEW_HEADERS.length);
  }

  const prevLastRow = sheet.getLastRow();
  const prevLastCol = Math.max(sheet.getLastColumn(), LEDGER_SYNC_PREVIEW_HEADERS.length);
  if (prevLastRow >= 1) {
    const safeClearCols =
      typeof sheet.getMaxColumns === 'function' ? Math.min(prevLastCol, sheet.getMaxColumns()) : prevLastCol;
    sheet.getRange(1, 1, prevLastRow, safeClearCols).clearContent();
  }

  const totalRows = previewRows.length + 1;
  if (typeof sheet.getMaxRows === 'function' && typeof sheet.insertRowsAfter === 'function') {
    const maxRows = sheet.getMaxRows();
    if (maxRows < totalRows && maxRows >= 1) {
      sheet.insertRowsAfter(maxRows, totalRows - maxRows);
    }
  }

  const headerRange = sheet.getRange(1, 1, 1, LEDGER_SYNC_PREVIEW_HEADERS.length);
  headerRange
    .setNumberFormat('@')
    .setValues([LEDGER_SYNC_PREVIEW_HEADERS])
    .setBackground('#1F4E78')
    .setFontColor('#FFFFFF')
    .setFontWeight('bold');
  sheet.setFrozenRows(1);

  if (previewRows.length > 0) {
    sheet
      .getRange(2, 1, previewRows.length, LEDGER_SYNC_PREVIEW_HEADERS.length)
      .setNumberFormat('@')
      .setValues(previewRows);
  }
  return sheet;
}

/**
 * 「📜 変更監査ログ」シートを作成（未作成時のみ）し、1操作につき1行を追記する
 * ※変更前・変更後の値は一切書き込まない。
 *
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} spreadsheet
 * @param {Array<{timestamp: string, recordId: string, fieldCodes: string, operation: string, method?: string}>} logEntries
 */
function appendSyncAuditLogRows(spreadsheet, logEntries) {
  if (!Array.isArray(logEntries) || logEntries.length === 0) return;
  const sheetName = SANTE_CONFIG.SHEETS.AUDIT_LOG || '📜 変更監査ログ';
  let sheet = spreadsheet.getSheetByName(sheetName);
  if (!sheet) {
    const prevActive =
      typeof spreadsheet.getActiveSheet === 'function' ? spreadsheet.getActiveSheet() : null;
    const rightmostIndex =
      typeof spreadsheet.getSheets === 'function' ? spreadsheet.getSheets().length : undefined;
    sheet =
      rightmostIndex !== undefined
        ? spreadsheet.insertSheet(sheetName, rightmostIndex)
        : spreadsheet.insertSheet(sheetName);
    if (typeof sheet.showSheet === 'function') {
      sheet.showSheet();
    }
    if (prevActive && typeof spreadsheet.setActiveSheet === 'function') {
      spreadsheet.setActiveSheet(prevActive);
    }
  }
  if (typeof ensureSheetMinColumns === 'function') {
    ensureSheetMinColumns(sheet, LEDGER_SYNC_AUDIT_HEADERS.length);
  }

  if (sheet.getLastRow() < 1) {
    sheet
      .getRange(1, 1, 1, LEDGER_SYNC_AUDIT_HEADERS.length)
      .setNumberFormat('@')
      .setValues([LEDGER_SYNC_AUDIT_HEADERS])
      .setBackground('#0F4C5C')
      .setFontColor('#FFFFFF')
      .setFontWeight('bold');
    sheet.setFrozenRows(1);
  }

  const startRow = Math.max(sheet.getLastRow() + 1, 2);
  const neededEndRow = startRow + logEntries.length - 1;
  if (typeof sheet.getMaxRows === 'function' && typeof sheet.insertRowsAfter === 'function') {
    const maxRows = sheet.getMaxRows();
    if (maxRows < neededEndRow && maxRows >= 1) {
      sheet.insertRowsAfter(maxRows, neededEndRow - maxRows);
    }
  }

  const matrix = logEntries.map((entry) => [
    String(entry.timestamp || ''),
    String(entry.recordId || ''),
    String(entry.fieldCodes || ''),
    String(entry.operation || ''),
    String(entry.method || '手動'),
  ]);
  sheet
    .getRange(startRow, 1, matrix.length, LEDGER_SYNC_AUDIT_HEADERS.length)
    .setNumberFormat('@')
    .setValues(matrix);
}

/**
 * 保留となった台帳行の A列セルへ薄黄色（#FFF2CC）と固定理由メモを付ける。
 * もともと別のメモまたは背景色がある場合は上書きせずスキップする。値は一切書かない。
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} ledgerSheet
 * @param {number} rowNumber
 * @param {string} reason
 * @return {boolean} A列を更新したか
 */
function applyLedgerSyncHoldWarningToCellA(ledgerSheet, rowNumber, reason) {
  if (!ledgerSheet || rowNumber < 2) return false;
  const cellA = ledgerSheet.getRange(rowNumber, 1);
  const curNote = String(cellA.getNote() || '').trim();
  const curBg = String(cellA.getBackground() || '').trim().toLowerCase();
  const isOwnedBySync = curNote.startsWith(LEDGER_SYNC_HOLD_NOTE_PREFIX);
  const hasExistingUserNote = Boolean(curNote) && !isOwnedBySync;
  const hasExistingUserBg =
    Boolean(curBg) && curBg !== '#ffffff' && curBg !== 'white' && !isOwnedBySync;

  if (hasExistingUserNote || hasExistingUserBg) {
    return false;
  }
  cellA.setBackground(TARGET_WARNING_BG);
  cellA.setNote(`${LEDGER_SYNC_HOLD_NOTE_PREFIX}${String(reason || '保留')}`);
  return true;
}

/**
 * 保留解消時に、この同期が付与した A列のメモ（[台帳同期保留] 始まり）と薄黄色背景だけを元に戻す。
 * 利用者が付けたメモや別の背景色は変更しない。
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} ledgerSheet
 * @param {number} rowNumber
 * @return {boolean} A列を解除したか
 */
function clearLedgerSyncHoldWarningFromCellA(ledgerSheet, rowNumber) {
  if (!ledgerSheet || rowNumber < 2) return false;
  const cellA = ledgerSheet.getRange(rowNumber, 1);
  const curNote = String(cellA.getNote() || '').trim();
  if (!curNote.startsWith(LEDGER_SYNC_HOLD_NOTE_PREFIX)) {
    return false;
  }
  const curBg = String(cellA.getBackground() || '').trim().toLowerCase();
  cellA.clearNote();
  if (curBg === TARGET_WARNING_BG.toLowerCase()) {
    cellA.setBackground(null);
  }
  return true;
}

/**
 * 台帳1行・基準メタ・kintone現在レコードの3者を突き合わせ、1-5 / 1-7 の差分判定ルールで分類する純粋評価関数
 *
 * @param {Object} rowEntry scanAllLedgerSyncRows の1要素
 * @param {Object|null} metaEntry readSyncMetaState の1要素（なければ null）
 * @param {Object|null} kintoneRec fetchAppBRecordsByIdsFromKintone の1要素（なければ null）
 * @return {{
 *   category: string,
 *   reason: string,
 *   fieldCodes: Array<string>,
 *   sendLmr: boolean,
 *   sendReplyStatus: boolean,
 *   kintoneNorm: Object|null,
 *   ledgerNorm: Object,
 *   convergedAll: boolean,
 *   wasPreviouslyHeld: boolean
 * }}
 */
function evaluateLedgerSyncRow(rowEntry, metaEntry, kintoneRec) {
  const CAT = LEDGER_SYNC_CATEGORY;
  const fc = SANTE_CONFIG.KINTONE.FIELD_CODES;
  const RS = SANTE_CONFIG.REPLY_STATUS;
  const validOurDepts = SANTE_CONFIG.KINTONE.OUR_DEPT_OPTIONS || [];
  const validOurDoctors = SANTE_CONFIG.KINTONE.OUR_DOCTOR_OPTIONS || [];
  const validReplyStatuses = [RS.UNCREATED, RS.COMPLETED, RS.NOT_REQUIRED, RS.NOT_APPLICABLE];
  const allowedAutoN = new Set(['', RS.UNCREATED, RS.NOT_REQUIRED]);
  const allFourCodes = [fc.OUR_DEPT, fc.OUR_DOCTOR, fc.REPLY_STATUS, fc.REMARKS];
  const wasPreviouslyHeld = Boolean(metaEntry && metaEntry.status === LEDGER_SYNC_META_STATUS.HELD);

  // 1. ID不正・ID重複
  if (!rowEntry.isValidId) {
    return {
      category: CAT.NEEDS_REVIEW,
      reason: 'ID不正（数値レコードIDなし）',
      fieldCodes: [],
      sendLmr: false,
      sendReplyStatus: false,
      kintoneNorm: null,
      ledgerNorm: rowEntry.norm,
      convergedAll: false,
      wasPreviouslyHeld: wasPreviouslyHeld,
    };
  }
  if (rowEntry.isDuplicateId) {
    return {
      category: CAT.NEEDS_REVIEW,
      reason: 'ID重複（台帳内に同一ID複数行）',
      fieldCodes: [],
      sendLmr: false,
      sendReplyStatus: false,
      kintoneNorm: null,
      ledgerNorm: rowEntry.norm,
      convergedAll: false,
      wasPreviouslyHeld: wasPreviouslyHeld,
    };
  }

  // 2. kintoneにレコードなし
  if (!kintoneRec) {
    return {
      category: CAT.NEEDS_REVIEW,
      reason: 'kintoneにレコードなし',
      fieldCodes: [],
      sendLmr: false,
      sendReplyStatus: false,
      kintoneNorm: null,
      ledgerNorm: rowEntry.norm,
      convergedAll: false,
      wasPreviouslyHeld: wasPreviouslyHeld,
    };
  }

  const kintoneNorm = normalizeLedgerSyncFields(
    kintoneRec.ourDept,
    kintoneRec.ourDoctor,
    kintoneRec.replyStatus,
    kintoneRec.remarks
  );
  const ledgerNorm = rowEntry.norm;

  // 3. UNVERIFIED（前回送信結果未確認）
  if (metaEntry && metaEntry.status === LEDGER_SYNC_META_STATUS.UNVERIFIED) {
    return {
      category: CAT.UNVERIFIED,
      reason: '前回送信結果未確認（kintone再確認要）',
      fieldCodes: allFourCodes,
      sendLmr: false,
      sendReplyStatus: false,
      kintoneNorm: kintoneNorm,
      ledgerNorm: ledgerNorm,
      convergedAll: false,
      wasPreviouslyHeld: false,
    };
  }

  // 3.5. UNVERIFIED 由来の保留（台帳と kintone の L・M・N・R が4項目すべて一致し基準を作り直せるまで送信しない）
  if (isUnverifiedDerivedHoldMeta(metaEntry)) {
    const diffCodes = [];
    if (ledgerNorm.ourDept !== kintoneNorm.ourDept) diffCodes.push(fc.OUR_DEPT);
    if (ledgerNorm.ourDoctor !== kintoneNorm.ourDoctor) diffCodes.push(fc.OUR_DOCTOR);
    if (ledgerNorm.replyStatus !== kintoneNorm.replyStatus) diffCodes.push(fc.REPLY_STATUS);
    if (ledgerNorm.remarks !== kintoneNorm.remarks) diffCodes.push(fc.REMARKS);

    if (diffCodes.length === 0) {
      return {
        category: CAT.BASELINE_UPDATE_CANDIDATE,
        reason: '送信結果未確認保留の解消候補（4項目一致により基準更新可）',
        fieldCodes: allFourCodes,
        sendLmr: false,
        sendReplyStatus: false,
        kintoneNorm: kintoneNorm,
        ledgerNorm: ledgerNorm,
        convergedAll: true,
        wasPreviouslyHeld: true,
      };
    }

    return {
      category: CAT.HOLD_RULE,
      reason: LEDGER_SYNC_UNVERIFIED_HOLD_REASON,
      fieldCodes: diffCodes,
      sendLmr: false,
      sendReplyStatus: false,
      kintoneNorm: kintoneNorm,
      ledgerNorm: ledgerNorm,
      convergedAll: false,
      wasPreviouslyHeld: true,
    };
  }

  // 4. 基準未作成
  if (!metaEntry) {
    const diffCodes = [];
    if (ledgerNorm.ourDept !== kintoneNorm.ourDept) diffCodes.push(fc.OUR_DEPT);
    if (ledgerNorm.ourDoctor !== kintoneNorm.ourDoctor) diffCodes.push(fc.OUR_DOCTOR);
    if (ledgerNorm.replyStatus !== kintoneNorm.replyStatus) diffCodes.push(fc.REPLY_STATUS);
    if (ledgerNorm.remarks !== kintoneNorm.remarks) diffCodes.push(fc.REMARKS);

    if (diffCodes.length === 0) {
      return {
        category: CAT.NO_BASELINE_MATCH,
        reason: '4項目一致（基準登録候補）',
        fieldCodes: allFourCodes,
        sendLmr: false,
        sendReplyStatus: false,
        kintoneNorm: kintoneNorm,
        ledgerNorm: ledgerNorm,
        convergedAll: false,
        wasPreviouslyHeld: false,
      };
    }
    return {
      category: CAT.NO_BASELINE_DIFF,
      reason: '基準未作成かつ台帳とkintoneが不一致',
      fieldCodes: diffCodes,
      sendLmr: false,
      sendReplyStatus: false,
      kintoneNorm: kintoneNorm,
      ledgerNorm: ledgerNorm,
      convergedAll: false,
      wasPreviouslyHeld: false,
    };
  }

  // 5. 基準あり: 4項目ごとに 3者比較（台帳・kintone・基準）
  const fieldSpecs = [
    { key: 'ourDept', code: fc.OUR_DEPT },
    { key: 'ourDoctor', code: fc.OUR_DOCTOR },
    { key: 'replyStatus', code: fc.REPLY_STATUS },
    { key: 'remarks', code: fc.REMARKS },
  ];

  const ledgerOnlyChanged = [];
  const kintoneOnlyChanged = [];
  const bothDiffChanged = [];
  const convergedChanged = [];

  fieldSpecs.forEach((spec) => {
    const baseVal = String(metaEntry[spec.key] !== undefined && metaEntry[spec.key] !== null ? metaEntry[spec.key] : '');
    const lVal = String(ledgerNorm[spec.key] !== undefined && ledgerNorm[spec.key] !== null ? ledgerNorm[spec.key] : '');
    const kVal = String(kintoneNorm[spec.key] !== undefined && kintoneNorm[spec.key] !== null ? kintoneNorm[spec.key] : '');

    const lChanged = lVal !== baseVal;
    const kChanged = kVal !== baseVal;

    if (!lChanged && !kChanged) {
      return;
    }
    if (lChanged && !kChanged) {
      ledgerOnlyChanged.push(spec);
    } else if (!lChanged && kChanged) {
      kintoneOnlyChanged.push(spec);
    } else if (lVal === kVal) {
      convergedChanged.push(spec);
    } else {
      bothDiffChanged.push(spec);
    }
  });

  // 4項目すべて変更なし
  if (
    ledgerOnlyChanged.length === 0 &&
    kintoneOnlyChanged.length === 0 &&
    bothDiffChanged.length === 0 &&
    convergedChanged.length === 0
  ) {
    return {
      category: CAT.UNCHANGED,
      reason: '変更なし',
      fieldCodes: [],
      sendLmr: false,
      sendReplyStatus: false,
      kintoneNorm: kintoneNorm,
      ledgerNorm: ledgerNorm,
      convergedAll: false,
      wasPreviouslyHeld: wasPreviouslyHeld,
    };
  }

  // 両側が異なる値へ変更された項目が1つでもあれば行全体を保留
  if (bothDiffChanged.length > 0) {
    return {
      category: CAT.HOLD_BOTH_CHANGED,
      reason: '台帳・kintone両側で異なる値に変更',
      fieldCodes: bothDiffChanged.map((s) => s.code),
      sendLmr: false,
      sendReplyStatus: false,
      kintoneNorm: kintoneNorm,
      ledgerNorm: ledgerNorm,
      convergedAll: false,
      wasPreviouslyHeld: wasPreviouslyHeld,
    };
  }

  // kintone側だけが変わった項目が1つでもあれば行全体を保留
  if (kintoneOnlyChanged.length > 0) {
    const hasAlsoLedger = ledgerOnlyChanged.length > 0;
    return {
      category: CAT.HOLD_KINTONE_CHANGED,
      reason: hasAlsoLedger
        ? 'kintone側変更と台帳側変更が混在するため行全体を保留'
        : 'kintone側のみ変更あり',
      fieldCodes: Array.from(
        new Set([...kintoneOnlyChanged.map((s) => s.code), ...ledgerOnlyChanged.map((s) => s.code)])
      ),
      sendLmr: false,
      sendReplyStatus: false,
      kintoneNorm: kintoneNorm,
      ledgerNorm: ledgerNorm,
      convergedAll: false,
      wasPreviouslyHeld: wasPreviouslyHeld,
    };
  }

  // 変更があった項目がすべて「両側が同じ値に変化」のみ → 競合にせず基準更新候補
  if (ledgerOnlyChanged.length === 0 && convergedChanged.length > 0) {
    return {
      category: CAT.BASELINE_UPDATE_CANDIDATE,
      reason: '両側が同じ値へ変更（基準更新候補）',
      fieldCodes: convergedChanged.map((s) => s.code),
      sendLmr: false,
      sendReplyStatus: false,
      kintoneNorm: kintoneNorm,
      ledgerNorm: ledgerNorm,
      convergedAll: true,
      wasPreviouslyHeld: wasPreviouslyHeld,
    };
  }

  // 台帳側のみ変更あり → L/M/R グループと N 列の個別ルール・選択肢チェックを行う
  const changedKeys = new Set(ledgerOnlyChanged.map((s) => s.key));
  const lmrChanged =
    changedKeys.has('ourDept') || changedKeys.has('ourDoctor') || changedKeys.has('remarks');
  const nChanged = changedKeys.has('replyStatus');

  const optionErrorFields = [];
  const holdRuleFields = [];
  const holdRuleReasons = [];

  if (lmrChanged) {
    // M列特別ルール: 正規化後に担当医師が空欄になり退避メモ（旧/他担当医:）が出る場合は送信せず保留
    if (ledgerNorm.hasDoctorFallbackToBlank) {
      holdRuleFields.push(fc.OUR_DOCTOR);
      holdRuleReasons.push('担当医師が選択肢外（退避発生）のため保留');
    } else if (ledgerNorm.ourDoctor !== '' && !validOurDoctors.includes(ledgerNorm.ourDoctor)) {
      optionErrorFields.push(fc.OUR_DOCTOR);
    }

    // L列選択肢チェック（空欄は選択肢エラーにしない。ただし無効診療科が当院科:へ退避された場合は選択肢エラー）
    if (
      ledgerNorm.hasDeptFallbackToBlank ||
      (ledgerNorm.ourDept !== '' && !validOurDepts.includes(ledgerNorm.ourDept))
    ) {
      optionErrorFields.push(fc.OUR_DEPT);
    }
  }

  if (nChanged) {
    const baseN = String(metaEntry.replyStatus || '');
    const nextN = String(ledgerNorm.replyStatus || '');
    // N列選択肢チェック（4択または空欄以外は選択肢エラー）
    if (nextN !== '' && !validReplyStatuses.includes(nextN)) {
      optionErrorFields.push(fc.REPLY_STATUS);
    } else if (baseN === RS.COMPLETED || nextN === RS.COMPLETED) {
      holdRuleFields.push(fc.REPLY_STATUS);
      holdRuleReasons.push('返書ステータス（作成・送付完了関係）のため保留');
    } else if (baseN === RS.NOT_APPLICABLE || nextN === RS.NOT_APPLICABLE) {
      holdRuleFields.push(fc.REPLY_STATUS);
      holdRuleReasons.push('返書ステータス（対象外関係）のため保留');
    } else if (!allowedAutoN.has(baseN) || !allowedAutoN.has(nextN)) {
      holdRuleFields.push(fc.REPLY_STATUS);
      holdRuleReasons.push('返書ステータス自動同期対象外のため保留');
    }
  }

  // 1行内に選択肢エラーまたはルール保留が1つでもあれば行全体を送信しない
  if (optionErrorFields.length > 0) {
    return {
      category: CAT.OPTION_ERROR,
      reason: '選択肢にない値が含まれるため送信不可',
      fieldCodes: Array.from(new Set(optionErrorFields)),
      sendLmr: false,
      sendReplyStatus: false,
      kintoneNorm: kintoneNorm,
      ledgerNorm: ledgerNorm,
      convergedAll: false,
      wasPreviouslyHeld: wasPreviouslyHeld,
    };
  }

  if (holdRuleFields.length > 0) {
    return {
      category: CAT.HOLD_RULE,
      reason: Array.from(new Set(holdRuleReasons)).join(' / '),
      fieldCodes: Array.from(new Set(holdRuleFields)),
      sendLmr: false,
      sendReplyStatus: false,
      kintoneNorm: kintoneNorm,
      ledgerNorm: ledgerNorm,
      convergedAll: false,
      wasPreviouslyHeld: wasPreviouslyHeld,
    };
  }

  const sendFieldCodes = [];
  if (lmrChanged) {
    sendFieldCodes.push(fc.OUR_DEPT, fc.OUR_DOCTOR, fc.REMARKS);
  }
  if (nChanged) {
    sendFieldCodes.push(fc.REPLY_STATUS);
  }

  return {
    category: CAT.SEND_PLANNED,
    reason: '台帳側のみ変更あり（送信予定）',
    fieldCodes: sendFieldCodes,
    sendLmr: lmrChanged,
    sendReplyStatus: nChanged,
    kintoneNorm: kintoneNorm,
    ledgerNorm: ledgerNorm,
    convergedAll: false,
    wasPreviouslyHeld: wasPreviouslyHeld,
  };
}

/**
 * 1-10. メニュー「🔍 kintone項目定義チェック（読み取り専用）」
 * GET /k/v1/app/form/fields.json を呼び出し、SANTE_CONFIG.KINTONE.FIELD_CODES の全項目について
 * 存在・種類・選択肢を照合して ui.alert に表示する（レコードは一切読まない）。
 *
 * @param {*=} arg
 * @return {{
 *   ok: boolean,
 *   permissionDenied: boolean,
 *   httpStatus: number,
 *   errorCode: string,
 *   matchedCount: number,
 *   mismatchedCount: number,
 *   details: Array<{fieldCode: string, isSyncTarget: boolean, matched: boolean, actualType: string, summary: string}>,
 *   reportText: string
 * }}
 */
function checkKintoneFormFieldsManual(arg) {
  const { ss } = resolveLedgerSyncOptions(arg);
  const ui = getLedgerSyncUiSafe();
  const fc = SANTE_CONFIG.KINTONE.FIELD_CODES;
  const RS = SANTE_CONFIG.REPLY_STATUS;
  const FS = SANTE_CONFIG.FAX_STATUS;
  const VT = SANTE_CONFIG.VISIT_TYPES;
  const PH = SANTE_CONFIG.PHASES;
  const syncTargetCodes = new Set([fc.OUR_DEPT, fc.OUR_DOCTOR, fc.REPLY_STATUS, fc.REMARKS]);

  let fetchRes;
  try {
    fetchRes = fetchAppBFormFieldsFromKintone();
  } catch (cfgErr) {
    const safeMsg = cfgErr && cfgErr.message ? String(cfgErr.message) : '接続設定エラー';
    if (ui) {
      ui.alert('🔍 kintone項目定義チェック', safeMsg, ui.ButtonSet.OK);
    } else if (ss) {
      ss.toast(safeMsg, '🔍 項目定義チェック', 8);
    }
    return {
      ok: false,
      permissionDenied: false,
      httpStatus: 0,
      errorCode: 'CONFIG_ERROR',
      matchedCount: 0,
      mismatchedCount: 0,
      details: [],
      reportText: safeMsg,
    };
  }

  const editPermNotice =
    '※APIトークンにレコード編集権限があるかはこのメニューでは判定できません。編集権限は最初の手動同期で確かめてください。';

  if (!fetchRes.ok) {
    const errLines = [];
    if (fetchRes.permissionDenied) {
      errLines.push(
        `App ${fetchRes.appId} の項目定義を取得できませんでした（HTTP ${fetchRes.httpStatus}, code: ${fetchRes.errorCode}）。`
      );
      errLines.push('項目定義を読む権限がない可能性があります（レコード権限のみのトークンでは取得できない場合があります）。');
    } else {
      errLines.push(
        `App ${fetchRes.appId} の項目定義取得に失敗しました（HTTP ${fetchRes.httpStatus}, code: ${fetchRes.errorCode}）。`
      );
    }
    errLines.push('');
    errLines.push(editPermNotice);
    const errText = errLines.join('\n');
    Logger.log(
      `[kintone項目定義チェック] 取得不可 HTTP ${fetchRes.httpStatus} code=${fetchRes.errorCode} permissionDenied=${fetchRes.permissionDenied}`
    );
    if (ui) {
      ui.alert('🔍 kintone項目定義チェック（読み取り専用）', errText, ui.ButtonSet.OK);
    } else if (ss) {
      ss.toast(errText, '🔍 項目定義チェック', 8);
    }
    return {
      ok: false,
      permissionDenied: Boolean(fetchRes.permissionDenied),
      httpStatus: fetchRes.httpStatus,
      errorCode: fetchRes.errorCode,
      matchedCount: 0,
      mismatchedCount: 0,
      details: [],
      reportText: errText,
    };
  }

  const phaseOptions = Object.values(PH);
  const replyStatusOptions = Object.values(RS);
  const visitTypeOptions = Object.values(VT);
  const faxStatusOptions = Object.values(FS);

  const expectedSpecs = [
    {
      code: fc.OUR_DEPT,
      types: ['DROP_DOWN', 'RADIO_BUTTON'],
      options: SANTE_CONFIG.KINTONE.OUR_DEPT_OPTIONS,
    },
    {
      code: fc.OUR_DOCTOR,
      types: ['DROP_DOWN', 'RADIO_BUTTON'],
      options: SANTE_CONFIG.KINTONE.OUR_DOCTOR_OPTIONS,
    },
    {
      code: fc.REPLY_STATUS,
      types: ['DROP_DOWN', 'RADIO_BUTTON'],
      options: replyStatusOptions,
    },
    {
      code: fc.REMARKS,
      types: ['MULTI_LINE_TEXT', 'SINGLE_LINE_TEXT'],
      options: null,
    },
    { code: fc.VISIT_DATE, types: ['DATE'], options: null },
    { code: fc.PATIENT_ID, types: ['SINGLE_LINE_TEXT', 'NUMBER'], options: null },
    { code: fc.PATIENT_NAME, types: ['SINGLE_LINE_TEXT'], options: null },
    {
      code: fc.PHASE,
      types: ['DROP_DOWN', 'RADIO_BUTTON'],
      options: phaseOptions,
    },
    {
      code: fc.DIRECTION,
      types: ['DROP_DOWN', 'RADIO_BUTTON'],
      options: phaseOptions,
    },
    {
      code: fc.VISIT_TYPE,
      types: ['DROP_DOWN', 'RADIO_BUTTON'],
      options: visitTypeOptions,
    },
    { code: fc.LOOKUP_KEY, types: ['SINGLE_LINE_TEXT', 'NUMBER'], options: null },
    { code: fc.FACILITY_NAME, types: ['SINGLE_LINE_TEXT'], options: null },
    { code: fc.FACILITY_DEPT, types: ['SINGLE_LINE_TEXT'], options: null },
    {
      code: fc.REFERRAL_DEPT,
      types: ['DROP_DOWN', 'RADIO_BUTTON'],
      options: SANTE_CONFIG.KINTONE.REFERRAL_DEPT_OPTIONS,
    },
    { code: fc.FACILITY_DOCTOR, types: ['SINGLE_LINE_TEXT'], options: null },
    { code: fc.REPLY_DATE, types: ['DATE'], options: null },
    { code: fc.FIRST_REPORT_URL, types: ['LINK', 'SINGLE_LINE_TEXT'], options: null },
    {
      code: fc.FAX_STATUS,
      types: ['DROP_DOWN', 'RADIO_BUTTON'],
      options: faxStatusOptions,
    },
  ];

  const props = fetchRes.properties || {};
  const details = [];
  let matchedCount = 0;
  let mismatchedCount = 0;

  expectedSpecs.forEach((spec) => {
    const prop = props[spec.code];
    const isSyncTarget = syncTargetCodes.has(spec.code);
    if (!prop) {
      mismatchedCount++;
      details.push({
        fieldCode: spec.code,
        isSyncTarget: isSyncTarget,
        matched: false,
        actualType: '（未存在）',
        summary: 'フィールド未存在',
      });
      return;
    }

    const actualType = String(prop.type || '');
    const issues = [];
    if (spec.types && !spec.types.includes(actualType)) {
      issues.push(`種類不一致（kintone: ${actualType} / 想定: ${spec.types.join(' または ')}）`);
    }
    if (Array.isArray(spec.options)) {
      const actualOptKeys =
        prop.options && typeof prop.options === 'object' ? Object.keys(prop.options) : [];
      const missing = spec.options.filter((opt) => !actualOptKeys.includes(opt));
      const extra = actualOptKeys.filter((opt) => !spec.options.includes(opt));
      if (missing.length > 0) {
        issues.push(`kintone側不足選択肢: [${missing.join(' / ')}]`);
      }
      if (extra.length > 0) {
        issues.push(`kintone側追加選択肢: [${extra.join(' / ')}]`);
      }
    }

    if (issues.length === 0) {
      matchedCount++;
      details.push({
        fieldCode: spec.code,
        isSyncTarget: isSyncTarget,
        matched: true,
        actualType: actualType,
        summary: `一致（${actualType}）`,
      });
    } else {
      mismatchedCount++;
      details.push({
        fieldCode: spec.code,
        isSyncTarget: isSyncTarget,
        matched: false,
        actualType: actualType,
        summary: issues.join(' / '),
      });
    }
  });

  const syncDetails = details.filter((d) => d.isSyncTarget);
  const otherMismatchDetails = details.filter((d) => !d.isSyncTarget && !d.matched);
  const lines = [
    `App ${fetchRes.appId} 項目定義チェック結果（対象 ${details.length}項目）`,
    `一致: ${matchedCount}項目 / 不一致: ${mismatchedCount}項目`,
    '',
    '【同期対象 4項目（L・M・N・R）】',
    ...syncDetails.map(
      (d) => `${d.matched ? '✅' : '⚠'} ${d.fieldCode}（${d.actualType}）: ${d.summary}`
    ),
  ];
  if (otherMismatchDetails.length > 0) {
    lines.push('');
    lines.push('【その他 POST 送信項目の不一致】');
    otherMismatchDetails.forEach((d) => {
      lines.push(`⚠ ${d.fieldCode}（${d.actualType}）: ${d.summary}`);
    });
  } else {
    lines.push('');
    lines.push('【その他 POST 送信項目】すべて一致');
  }
  lines.push('');
  lines.push(editPermNotice);

  const reportText = lines.join('\n');
  Logger.log(
    `[kintone項目定義チェック] App=${fetchRes.appId} matched=${matchedCount} mismatched=${mismatchedCount} mismatchFields=${details
      .filter((d) => !d.matched)
      .map((d) => d.fieldCode)
      .join(',') || 'なし'}`
  );

  if (ui) {
    ui.alert('🔍 kintone項目定義チェック（読み取り専用）', reportText, ui.ButtonSet.OK);
  } else if (ss) {
    ss.toast(`項目定義チェック完了: 一致 ${matchedCount} / 不一致 ${mismatchedCount}`, '🔍 項目定義チェック', 8);
  }

  return {
    ok: true,
    permissionDenied: false,
    httpStatus: fetchRes.httpStatus,
    errorCode: '',
    matchedCount: matchedCount,
    mismatchedCount: mismatchedCount,
    details: details,
    reportText: reportText,
  };
}

/**
 * 全台帳・メタ・kintone を読み取り、各行の差分評価と分類件数集計を行う共通スキャン（書き込みなし）
 *
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} spreadsheet
 * @return {{
 *   ok: boolean,
 *   httpStatus: number,
 *   errorCode: string,
 *   ledgerSheetCount: number,
 *   metaState: Object,
 *   evaluations: Array<{rowEntry: Object, metaEntry: Object|null, kintoneRec: Object|null, evalResult: Object}>,
 *   counts: Object<string, number>
 * }}
 */
function runLedgerSyncAnalysisReadOnly(spreadsheet) {
  const CAT = LEDGER_SYNC_CATEGORY;
  const counts = {
    [CAT.SEND_PLANNED]: 0,
    [CAT.HOLD_KINTONE_CHANGED]: 0,
    [CAT.HOLD_BOTH_CHANGED]: 0,
    [CAT.NO_BASELINE_MATCH]: 0,
    [CAT.NO_BASELINE_DIFF]: 0,
    [CAT.OPTION_ERROR]: 0,
    [CAT.NEEDS_REVIEW]: 0,
    [CAT.UNVERIFIED]: 0,
    [CAT.BASELINE_UPDATE_CANDIDATE]: 0,
    [CAT.HOLD_RULE]: 0,
    [CAT.UNCHANGED]: 0,
  };

  const scan = scanAllLedgerSyncRows(spreadsheet);
  const metaState = readSyncMetaState(spreadsheet);

  let kintoneMap = new Map();
  try {
    kintoneMap = fetchAppBRecordsByIdsFromKintone(scan.validUniqueIds);
  } catch (readErr) {
    return {
      ok: false,
      httpStatus: readErr && readErr.httpStatus !== undefined ? readErr.httpStatus : 0,
      errorCode: readErr && readErr.errorCode ? String(readErr.errorCode) : 'READ_ERROR',
      ledgerSheetCount: scan.ledgerSheetCount,
      metaState: metaState,
      evaluations: [],
      counts: counts,
    };
  }

  const evaluations = scan.rows.map((rowEntry) => {
    const metaEntry =
      rowEntry.isValidId && !rowEntry.isDuplicateId
        ? metaState.metaMap.get(rowEntry.recordId) || null
        : null;
    const kintoneRec =
      rowEntry.isValidId && !rowEntry.isDuplicateId
        ? kintoneMap.get(rowEntry.recordId) || null
        : null;
    const evalResult = evaluateLedgerSyncRow(rowEntry, metaEntry, kintoneRec);
    counts[evalResult.category] = (counts[evalResult.category] || 0) + 1;
    return {
      rowEntry: rowEntry,
      metaEntry: metaEntry,
      kintoneRec: kintoneRec,
      evalResult: evalResult,
    };
  });

  return {
    ok: true,
    httpStatus: 200,
    errorCode: '',
    ledgerSheetCount: scan.ledgerSheetCount,
    metaState: metaState,
    evaluations: evaluations,
    counts: counts,
  };
}

/**
 * プレビュー結果行配列（値を含まない6列配列）を生成する
 * @param {string} runAt
 * @param {Array<{rowEntry: Object, evalResult: Object}>} evaluations
 * @return {Array<Array<string>>}
 */
function buildSyncPreviewRowMatrix(runAt, evaluations) {
  const CAT = LEDGER_SYNC_CATEGORY;
  const rows = [];
  evaluations.forEach(({ rowEntry, evalResult }) => {
    if (evalResult.category === CAT.UNCHANGED) return;
    rows.push([
      runAt,
      rowEntry.sheetName,
      rowEntry.recordId || '（IDなし）',
      evalResult.fieldCodes.join(', ') || '（対象なし）',
      evalResult.category,
      evalResult.reason,
    ]);
  });
  return rows;
}

/**
 * 分類ごとの件数サマリー文字列を構築する（値は一切含まない）
 * @param {Object<string, number>} counts
 * @return {Array<string>}
 */
function formatSyncCategoryCountLines(counts) {
  const CAT = LEDGER_SYNC_CATEGORY;
  return [
    `・${CAT.SEND_PLANNED}: ${counts[CAT.SEND_PLANNED] || 0}件`,
    `・${CAT.HOLD_KINTONE_CHANGED}: ${counts[CAT.HOLD_KINTONE_CHANGED] || 0}件`,
    `・${CAT.HOLD_BOTH_CHANGED}: ${counts[CAT.HOLD_BOTH_CHANGED] || 0}件`,
    `・${CAT.NO_BASELINE_MATCH}: ${counts[CAT.NO_BASELINE_MATCH] || 0}件`,
    `・${CAT.NO_BASELINE_DIFF}: ${counts[CAT.NO_BASELINE_DIFF] || 0}件`,
    `・${CAT.OPTION_ERROR}: ${counts[CAT.OPTION_ERROR] || 0}件`,
    `・${CAT.HOLD_RULE}: ${counts[CAT.HOLD_RULE] || 0}件`,
    `・${CAT.NEEDS_REVIEW}: ${counts[CAT.NEEDS_REVIEW] || 0}件`,
    `・${CAT.UNVERIFIED}: ${counts[CAT.UNVERIFIED] || 0}件`,
    `・${CAT.BASELINE_UPDATE_CANDIDATE}: ${counts[CAT.BASELINE_UPDATE_CANDIDATE] || 0}件`,
    `・${CAT.UNCHANGED}: ${counts[CAT.UNCHANGED] || 0}件`,
  ];
}

/**
 * 1-5. メニュー「👀 台帳→kintone差分プレビュー（書き込みなし）」
 * kintone・台帳・「🔒 同期メタ」・「📜 変更監査ログ」には一切書き込まず、
 * 「🔎 同期プレビュー」へ差分結果（値なし）を出力し、ui.alert に件数サマリーを表示する。
 *
 * @param {*=} arg
 * @return {{ok: boolean, previewRowCount: number, counts: Object<string, number>, summaryText: string}}
 */
function previewLedgerSyncManual(arg) {
  const { ss, nowFn } = resolveLedgerSyncOptions(arg);
  if (!ss) {
    return { ok: false, previewRowCount: 0, counts: {}, summaryText: '' };
  }
  const ui = getLedgerSyncUiSafe();
  const analysis = runLedgerSyncAnalysisReadOnly(ss);

  if (!analysis.ok) {
    const errMsg = `kintone の読み取りに失敗したため、差分プレビューを中止しました（HTTP ${analysis.httpStatus}, code: ${analysis.errorCode}）。シートは変更していません。`;
    Logger.log(`[台帳同期プレビュー中止] HTTP=${analysis.httpStatus} code=${analysis.errorCode}`);
    if (ui) {
      ui.alert('👀 台帳→kintone差分プレビュー', errMsg, ui.ButtonSet.OK);
    } else {
      ss.toast(errMsg, '⚠️ プレビュー中止', 8);
    }
    return { ok: false, previewRowCount: 0, counts: analysis.counts, summaryText: errMsg };
  }

  const runAt = formatLedgerSyncTimestampJst(nowFn());
  const previewRows = buildSyncPreviewRowMatrix(runAt, analysis.evaluations);
  writeSyncPreviewSheet(ss, previewRows);

  const summaryLines = [
    `台帳→kintone 差分プレビュー結果（対象台帳: ${analysis.ledgerSheetCount}シート / 全 ${analysis.evaluations.length}行）`,
    `詳細一覧は「${SANTE_CONFIG.SHEETS.SYNC_PREVIEW}」シートへ出力しました（値は記載していません）。`,
    '',
    ...formatSyncCategoryCountLines(analysis.counts),
    '',
    '※kintone・台帳・「🔒 同期メタ」・「📜 変更監査ログ」には一切書き込んでいません。',
  ];
  const summaryText = summaryLines.join('\n');

  if (ui) {
    ui.alert('👀 台帳→kintone差分プレビュー（書き込みなし）', summaryText, ui.ButtonSet.OK);
  } else {
    ss.toast(`差分プレビュー完了（表示対象 ${previewRows.length}件）`, '👀 同期プレビュー', 6);
  }

  return {
    ok: true,
    previewRowCount: previewRows.length,
    counts: analysis.counts,
    summaryText: summaryText,
  };
}

/**
 * 1-6. メニュー「📌 同期の基準を作成（一致した行のみ）」
 * 最初に YES/NO 確認を出し、YES のときだけ分類4（基準未作成かつ4項目一致）の行を
 * 「🔒 同期メタ」へ登録して「📜 変更監査ログ」へ「基準作成」を追記する。
 * 既存基準は上書きせず、分類5（不一致）は登録せずプレビューへ残す。kintone・台帳の値は変更しない。
 *
 * @param {*=} arg
 * @return {{created: boolean, createdCount: number, mismatchCount: number, reason: string}}
 */
function createLedgerSyncBaselineManual(arg) {
  const { ss, nowFn } = resolveLedgerSyncOptions(arg);
  if (!ss) {
    return { created: false, createdCount: 0, mismatchCount: 0, reason: 'NO_SPREADSHEET' };
  }

  const ui = getLedgerSyncUiSafe();
  if (!ui) {
    ss.toast(
      '確認画面を表示できないため、同期の基準作成を中止しました（シートは変更していません）。',
      '⚠️ 基準作成中止',
      6
    );
    return { created: false, createdCount: 0, mismatchCount: 0, reason: 'UI_UNAVAILABLE' };
  }

  // 読み取りだけの事前確認と YES/NO 確認画面はロック取得前に実施する
  const preAnalysis = runLedgerSyncAnalysisReadOnly(ss);
  if (!preAnalysis.ok) {
    const errMsg = `kintone の読み取りに失敗したため、同期の基準作成を中止しました（HTTP ${preAnalysis.httpStatus}, code: ${preAnalysis.errorCode}）。シートは変更していません。`;
    Logger.log(`[台帳同期基準作成中止] HTTP=${preAnalysis.httpStatus} code=${preAnalysis.errorCode}`);
    ui.alert('📌 同期の基準を作成', errMsg, ui.ButtonSet.OK);
    return { created: false, createdCount: 0, mismatchCount: 0, reason: 'KINTONE_READ_ERROR' };
  }

  const CAT = LEDGER_SYNC_CATEGORY;
  const fc = SANTE_CONFIG.KINTONE.FIELD_CODES;
  const allFourCodesStr = [fc.OUR_DEPT, fc.OUR_DOCTOR, fc.REPLY_STATUS, fc.REMARKS].join(',');
  const preCandidates = preAnalysis.evaluations.filter(
    (e) => e.evalResult.category === CAT.NO_BASELINE_MATCH
  );
  const preMismatchRows = preAnalysis.evaluations.filter(
    (e) => e.evalResult.category === CAT.NO_BASELINE_DIFF
  );

  if (preCandidates.length === 0) {
    const noMsg =
      `基準登録候補（基準未作成かつ4項目一致）の行はありませんでした。\n` +
      `（基準未作成・不一致の要確認行: ${preMismatchRows.length}件）\n` +
      '※kintone・台帳の値は変更していません。';
    ui.alert('📌 同期の基準を作成', noMsg, ui.ButtonSet.OK);
    return {
      created: false,
      createdCount: 0,
      mismatchCount: preMismatchRows.length,
      reason: 'NO_CANDIDATES',
    };
  }

  const promptText = [
    `基準登録候補（基準未作成かつ L・M・N・R の4項目が一致している行）: ${preCandidates.length}件`,
    `基準未作成（不一致→要確認・今回登録しない行）: ${preMismatchRows.length}件`,
    '',
    `一致している ${preCandidates.length}件 を非表示シート「${SANTE_CONFIG.SHEETS.SYNC_META}」へ同期の基準として登録しますか？`,
    '※すでに基準がある行は書き換えません。',
    '※不一致の行は登録せず、送信もしません。',
    '※kintone と年度別連携台帳の値は一切変更しません。',
  ].join('\n');

  let response;
  try {
    response = ui.alert('📌 同期の基準作成確認', promptText, ui.ButtonSet.YES_NO);
  } catch (_) {
    Logger.log('[台帳同期基準作成中止] 確認画面の表示中に例外が発生しました。');
    ss.toast('確認画面の表示に失敗したため、基準作成を中止しました。', '⚠️ 基準作成中止', 6);
    return { created: false, createdCount: 0, mismatchCount: preMismatchRows.length, reason: 'ALERT_ERROR' };
  }

  if (response !== ui.Button.YES) {
    ss.toast('同期の基準作成をキャンセルしました（シートは変更していません）。', 'ℹ️ キャンセル', 5);
    return { created: false, createdCount: 0, mismatchCount: preMismatchRows.length, reason: 'CANCELLED' };
  }

  // YES のあとでスクリプトロックを取得し、最新状態を読み直してから書き込む
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) {
    ss.toast(
      '現在別のプロセスが一括処理または同期を実行中です。しばらく待ってから再実行してください。',
      '⏳ 処理中',
      5
    );
    return { created: false, createdCount: 0, mismatchCount: preMismatchRows.length, reason: 'LOCK_BUSY' };
  }

  try {
    const analysis = runLedgerSyncAnalysisReadOnly(ss);
    if (!analysis.ok) {
      const errMsg = `kintone の再読み取りに失敗したため、同期の基準作成を中止しました（HTTP ${analysis.httpStatus}, code: ${analysis.errorCode}）。シートは変更していません。`;
      Logger.log(`[台帳同期基準作成中止] ロック後再読取失敗 HTTP=${analysis.httpStatus} code=${analysis.errorCode}`);
      ui.alert('📌 同期の基準を作成', errMsg, ui.ButtonSet.OK);
      return { created: false, createdCount: 0, mismatchCount: 0, reason: 'KINTONE_READ_ERROR' };
    }

    const candidates = analysis.evaluations.filter(
      (e) => e.evalResult.category === CAT.NO_BASELINE_MATCH
    );
    const mismatchRows = analysis.evaluations.filter(
      (e) => e.evalResult.category === CAT.NO_BASELINE_DIFF
    );

    if (candidates.length === 0) {
      ss.toast(
        `最新状態を再確認したところ、基準登録候補（一致行）は 0件 でした（不一致の要確認: ${mismatchRows.length}件）。シートは変更していません。`,
        'ℹ️ 基準作成対象なし',
        8
      );
      return {
        created: false,
        createdCount: 0,
        mismatchCount: mismatchRows.length,
        reason: 'NO_CANDIDATES',
      };
    }

    const runAt = formatLedgerSyncTimestampJst(nowFn());
    const nextMetaMap = new Map(analysis.metaState.metaMap);
    const auditLogs = [];
    let createdCount = 0;

    candidates.forEach(({ rowEntry, kintoneRec, evalResult }) => {
      if (nextMetaMap.has(rowEntry.recordId)) return; // 既存基準は上書きしない
      nextMetaMap.set(rowEntry.recordId, {
        recordId: rowEntry.recordId,
        ledgerSheetName: rowEntry.sheetName,
        ourDept: evalResult.ledgerNorm.ourDept,
        ourDoctor: evalResult.ledgerNorm.ourDoctor,
        replyStatus: evalResult.ledgerNorm.replyStatus,
        remarks: evalResult.ledgerNorm.remarks,
        revision: kintoneRec ? String(kintoneRec.revision || '') : '',
        syncedAt: runAt,
        status: LEDGER_SYNC_META_STATUS.SYNCED,
        holdReason: '',
      });
      auditLogs.push({
        timestamp: runAt,
        recordId: rowEntry.recordId,
        fieldCodes: allFourCodesStr,
        operation: LEDGER_SYNC_AUDIT_OP.BASELINE_CREATE,
        method: '手動',
      });
      createdCount++;
    });

    writeSyncMetaRecordsAndCursor(
      ss,
      nextMetaMap,
      analysis.metaState.resumeAfterId,
      analysis.metaState.resumeTimestamp
    );
    appendSyncAuditLogRows(ss, auditLogs);

    // 分類5（不一致）などの残存対象をプレビュー一覧へ残す（基準作成済みの分類4は除外）
    const remainingForPreview = analysis.evaluations.filter(
      (e) => e.evalResult.category !== CAT.NO_BASELINE_MATCH
    );
    writeSyncPreviewSheet(ss, buildSyncPreviewRowMatrix(runAt, remainingForPreview));

    ss.toast(
      `同期の基準を ${createdCount}件 登録しました（不一致の要確認 ${mismatchRows.length}件 は未登録のままプレビューへ残しました）。`,
      '📌 基準作成完了',
      8
    );

    return {
      created: true,
      createdCount: createdCount,
      mismatchCount: mismatchRows.length,
      reason: 'OK',
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * 1-8. メニュー「🔄 台帳の修正をkintoneへ同期（担当医・返書ステータス・備考）」
 * - LockService.getScriptLock() を取得し、必ず finally で解放する
 * - 最初に ui.alert（YES/NO）で送信予定件数と対象項目（L・M・N・R のみ）を確認する（値は表示しない）
 * - PUT 直前に台帳と kintone を再読み取りし、1-7 ルールを再評価する（Auto-Recovery 不使用）
 * - 270秒超過時は「🔒 同期メタ」の L2:M2 へ再開カーソルを保存して安全中断する
 *
 * @param {*=} arg
 * @return {{
 *   executed: boolean,
 *   reason: string,
 *   syncedCount: number,
 *   baselineUpdatedCount: number,
 *   unverifiedResolvedCount: number,
 *   heldCount: number,
 *   conflictCount: number,
 *   optionErrorCount: number,
 *   unverifiedCount: number,
 *   deferredLedgerChangedCount: number,
 *   interrupted: boolean,
 *   remainingCount: number,
 *   resumeCursor: string
 * }}
 */
/**
 * 同期実行結果の空テンプレートを作成する（手動・夜間自動の共通フォーマット）
 * @param {string} reason
 * @return {Object}
 */
function createEmptyLedgerSyncResult(reason) {
  return {
    executed: false,
    reason: reason,
    syncedCount: 0,
    baselineUpdatedCount: 0,
    unverifiedResolvedCount: 0,
    heldCount: 0,
    conflictCount: 0,
    optionErrorCount: 0,
    unverifiedCount: 0,
    deferredLedgerChangedCount: 0,
    interrupted: false,
    remainingCount: 0,
    resumeCursor: '',
  };
}

/**
 * 事前判定結果（runLedgerSyncAnalysisReadOnly）を処理区分ごとに仕分ける（手動・夜間自動の共通処理）
 * ※基準未作成（NO_BASELINE_MATCH / NO_BASELINE_DIFF）や要確認（NEEDS_REVIEW）は含めず、自動登録・送信しない
 *
 * @param {Object} analysis
 * @return {{
 *   resumeAfterId: string,
 *   hasResumeCursor: boolean,
 *   sendCandidates: Array<Object>,
 *   unverifiedItems: Array<Object>,
 *   convergedItems: Array<Object>,
 *   holdItems: Array<Object>,
 *   resolvedHoldItems: Array<Object>,
 *   hasAnyAction: boolean
 * }}
 */
function partitionLedgerSyncEvaluations(analysis) {
  const CAT = LEDGER_SYNC_CATEGORY;
  const resumeAfterId = analysis.metaState.resumeAfterId;
  const hasResumeCursor = /^\d+$/.test(resumeAfterId);
  const resumeAfterNum = hasResumeCursor ? Number(resumeAfterId) : 0;

  const sendCandidatesAll = analysis.evaluations
    .filter((e) => e.evalResult.category === CAT.SEND_PLANNED)
    .sort((a, b) => Number(a.rowEntry.recordId) - Number(b.rowEntry.recordId));
  const sendCandidates = hasResumeCursor
    ? sendCandidatesAll.filter((e) => Number(e.rowEntry.recordId) > resumeAfterNum)
    : sendCandidatesAll;

  const unverifiedItems = analysis.evaluations.filter(
    (e) => e.evalResult.category === CAT.UNVERIFIED
  );
  const convergedItems = analysis.evaluations.filter(
    (e) => e.evalResult.category === CAT.BASELINE_UPDATE_CANDIDATE
  );
  const holdItems = analysis.evaluations.filter(
    (e) =>
      e.evalResult.category === CAT.HOLD_KINTONE_CHANGED ||
      e.evalResult.category === CAT.HOLD_BOTH_CHANGED ||
      e.evalResult.category === CAT.HOLD_RULE ||
      e.evalResult.category === CAT.OPTION_ERROR
  );
  const resolvedHoldItems = analysis.evaluations.filter(
    (e) => e.evalResult.category === CAT.UNCHANGED && e.evalResult.wasPreviouslyHeld
  );

  const hasAnyAction =
    sendCandidates.length > 0 ||
    unverifiedItems.length > 0 ||
    convergedItems.length > 0 ||
    holdItems.length > 0 ||
    resolvedHoldItems.length > 0 ||
    hasResumeCursor;

  return {
    resumeAfterId: resumeAfterId,
    hasResumeCursor: hasResumeCursor,
    sendCandidates: sendCandidates,
    unverifiedItems: unverifiedItems,
    convergedItems: convergedItems,
    holdItems: holdItems,
    resolvedHoldItems: resolvedHoldItems,
    hasAnyAction: hasAnyAction,
  };
}

/**
 * 台帳→kintone 同期の共通実行本体（手動同期の YES 確認後・夜間自動同期の両方から呼ばれる）
 * - 差分の再判定（evaluateLedgerSyncRow）、送信直前の再読取、最新 $revision 付与、
 *   専用 PUT（putLedgerSyncRecordsToKintone、Auto-Recovery 不使用）、UNVERIFIED 保護、
 *   270秒境界中断＆「🔒 同期メタ」L2:M2 再開カーソル保存、監査ログ追記を単一実装に統一する。
 * - enableUi: false のとき（夜間自動）は ss.toast / ui.alert / getUi を一切呼ばない。
 * - skipUnchangedHolds: true のとき（夜間自動）は、すでに同じ理由で保留済みの行を毎晩監査ログへ重複記録しない。
 *
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @param {Object} analysis runLedgerSyncAnalysisReadOnly の戻り値
 * @param {Object} partitioned partitionLedgerSyncEvaluations の戻り値
 * @param {{
 *   executionMethod: string,
 *   enableUi: boolean,
 *   skipUnchangedHolds: boolean,
 *   nowFn: function(): number,
 *   startTimeMs: number,
 *   timeBudgetMs: number,
 *   chunkSize: number,
 *   errorOut?: Object,
 *   approvedSendNormMap?: Map<string, Object>
 * }} coreOptions
 * @return {Object}
 */
function executeLedgerSyncCore(ss, analysis, partitioned, coreOptions) {
  const opts = coreOptions || {};
  const executionMethod = opts.executionMethod || LEDGER_SYNC_AUDIT_METHOD.MANUAL;
  const enableUi = Boolean(opts.enableUi);
  const skipUnchangedHolds = Boolean(opts.skipUnchangedHolds);
  const nowFn = typeof opts.nowFn === 'function' ? opts.nowFn : () => Date.now();
  const startTimeMs = typeof opts.startTimeMs === 'number' ? opts.startTimeMs : nowFn();
  const timeBudgetMs =
    Number(opts.timeBudgetMs) > 0
      ? Number(opts.timeBudgetMs)
      : SANTE_CONFIG.BATCH_LIMITS.TIME_BUDGET_MS || 270000;
  const chunkSize =
    Number(opts.chunkSize) > 0
      ? Math.min(Number(opts.chunkSize), SANTE_CONFIG.KINTONE.BATCH_LIMIT || 100)
      : Math.min(SANTE_CONFIG.KINTONE.BATCH_LIMIT || 100, 100);
  const errorOut = opts.errorOut && typeof opts.errorOut === 'object' ? opts.errorOut : null;
  const approvedSendNormMap =
    opts.approvedSendNormMap instanceof Map ? opts.approvedSendNormMap : null;

  const isTimeExceeded = () => nowFn() - startTimeMs >= timeBudgetMs;

  const CAT = LEDGER_SYNC_CATEGORY;
  const OP = LEDGER_SYNC_AUDIT_OP;
  const fc = SANTE_CONFIG.KINTONE.FIELD_CODES;
  const allFourCodesStr = [fc.OUR_DEPT, fc.OUR_DOCTOR, fc.REPLY_STATUS, fc.REMARKS].join(',');

  const {
    resumeAfterId,
    hasResumeCursor,
    sendCandidates,
    unverifiedItems,
    convergedItems,
    holdItems,
    resolvedHoldItems,
  } = partitioned;

  const metaMap = new Map(analysis.metaState.metaMap);
  const auditLogs = [];
  let syncedCount = 0;
  let baselineUpdatedCount = 0;
  let unverifiedResolvedCount = 0;
  let heldCount = 0;
  let conflictCount = 0;
  let optionErrorCount = 0;
  let unverifiedCount = 0;
  let deferredLedgerChangedCount = 0;
  let metaDirty = false;
  let nextResumeAfterId = hasResumeCursor ? resumeAfterId : '';
  let nextResumeTimestamp = analysis.metaState.resumeTimestamp || '';

  const runTs = () => formatLedgerSyncTimestampJst(nowFn());

  // (1) UNVERIFIED の再確認（送信はせず、kintone を読み直して一致なら基準更新・不一致なら保留）
  if (unverifiedItems.length > 0) {
    const freshScanU = scanAllLedgerSyncRows(ss);
    let freshKintoneU;
    try {
      freshKintoneU = fetchAppBRecordsByIdsFromKintone(
        unverifiedItems.map((item) => item.rowEntry.recordId)
      );
    } catch (uErr) {
      const errStatus = uErr && uErr.httpStatus ? uErr.httpStatus : 0;
      const errCode = uErr && uErr.errorCode ? uErr.errorCode : 'READ_ERROR';
      if (errorOut) {
        errorOut.httpStatus = errStatus;
        errorOut.errorCode = errCode;
        errorOut.stage = 'UNVERIFIED_REREAD';
      }
      Logger.log(`[台帳同期中止] UNVERIFIED再読取失敗 HTTP=${errStatus} code=${errCode}`);
      if (enableUi) {
        const msg = `UNVERIFIED 再確認の kintone 読み取りに失敗しました（HTTP ${errStatus}, code: ${errCode}）。`;
        ss.toast(msg, '⚠️ 同期中止', 8);
      }
      return createEmptyLedgerSyncResult('KINTONE_REREAD_ERROR');
    }

    unverifiedItems.forEach(({ rowEntry }) => {
      const recId = rowEntry.recordId;
      const freshRow = freshScanU.rowByIdMap.get(recId);
      const freshRec = freshKintoneU.get(recId);
      const curMeta = metaMap.get(recId);
      if (!curMeta) return;
      const ts = runTs();

      if (!freshRow || !freshRec) {
        metaMap.set(recId, {
          ...curMeta,
          syncedAt: ts,
          status: LEDGER_SYNC_META_STATUS.HELD,
          holdReason: LEDGER_SYNC_UNVERIFIED_MISSING_HOLD_REASON,
        });
        if (freshRow) {
          applyLedgerSyncHoldWarningToCellA(
            freshRow.sheet,
            freshRow.rowNumber,
            LEDGER_SYNC_UNVERIFIED_MISSING_HOLD_REASON
          );
        }
        auditLogs.push({
          timestamp: ts,
          recordId: recId,
          fieldCodes: allFourCodesStr,
          operation: OP.HOLD,
          method: executionMethod,
        });
        heldCount++;
        metaDirty = true;
        return;
      }

      const kNorm = normalizeLedgerSyncFields(
        freshRec.ourDept,
        freshRec.ourDoctor,
        freshRec.replyStatus,
        freshRec.remarks
      );
      const lNorm = freshRow.norm;
      const allMatch =
        kNorm.ourDept === lNorm.ourDept &&
        kNorm.ourDoctor === lNorm.ourDoctor &&
        kNorm.replyStatus === lNorm.replyStatus &&
        kNorm.remarks === lNorm.remarks;

      if (allMatch) {
        metaMap.set(recId, {
          recordId: recId,
          ledgerSheetName: freshRow.sheetName,
          ourDept: kNorm.ourDept,
          ourDoctor: kNorm.ourDoctor,
          replyStatus: kNorm.replyStatus,
          remarks: kNorm.remarks,
          revision: String(freshRec.revision || ''),
          syncedAt: ts,
          status: LEDGER_SYNC_META_STATUS.SYNCED,
          holdReason: '',
        });
        const clearedWarn = clearLedgerSyncHoldWarningFromCellA(freshRow.sheet, freshRow.rowNumber);
        auditLogs.push({
          timestamp: ts,
          recordId: recId,
          fieldCodes: allFourCodesStr,
          operation: OP.BASELINE_UPDATE,
          method: executionMethod,
        });
        if (clearedWarn) {
          auditLogs.push({
            timestamp: ts,
            recordId: recId,
            fieldCodes: allFourCodesStr,
            operation: OP.HOLD_RESOLVED,
            method: executionMethod,
          });
        }
        unverifiedResolvedCount++;
        baselineUpdatedCount++;
        metaDirty = true;
      } else {
        const reason = LEDGER_SYNC_UNVERIFIED_HOLD_REASON;
        metaMap.set(recId, {
          ...curMeta,
          syncedAt: ts,
          status: LEDGER_SYNC_META_STATUS.HELD,
          holdReason: reason,
        });
        applyLedgerSyncHoldWarningToCellA(freshRow.sheet, freshRow.rowNumber, reason);
        auditLogs.push({
          timestamp: ts,
          recordId: recId,
          fieldCodes: allFourCodesStr,
          operation: OP.HOLD,
          method: executionMethod,
        });
        heldCount++;
        metaDirty = true;
      }
    });
  }

  // (2) 両側が同じ値に変わった行（競合にせず基準更新）
  convergedItems.forEach(({ rowEntry, kintoneRec, evalResult }) => {
    const recId = rowEntry.recordId;
    const ts = runTs();
    const wasHeld = evalResult.wasPreviouslyHeld;
    metaMap.set(recId, {
      recordId: recId,
      ledgerSheetName: rowEntry.sheetName,
      ourDept: evalResult.ledgerNorm.ourDept,
      ourDoctor: evalResult.ledgerNorm.ourDoctor,
      replyStatus: evalResult.ledgerNorm.replyStatus,
      remarks: evalResult.ledgerNorm.remarks,
      revision: kintoneRec ? String(kintoneRec.revision || '') : '',
      syncedAt: ts,
      status: LEDGER_SYNC_META_STATUS.SYNCED,
      holdReason: '',
    });
    const clearedWarn = clearLedgerSyncHoldWarningFromCellA(rowEntry.sheet, rowEntry.rowNumber);
    auditLogs.push({
      timestamp: ts,
      recordId: recId,
      fieldCodes: evalResult.fieldCodes.join(',') || allFourCodesStr,
      operation: OP.BASELINE_UPDATE,
      method: executionMethod,
    });
    if (wasHeld || clearedWarn) {
      auditLogs.push({
        timestamp: ts,
        recordId: recId,
        fieldCodes: evalResult.fieldCodes.join(',') || allFourCodesStr,
        operation: OP.HOLD_RESOLVED,
        method: executionMethod,
      });
    }
    baselineUpdatedCount++;
    metaDirty = true;
  });

  // (3) 以前の保留が解消されて変更なしに戻った行
  resolvedHoldItems.forEach(({ rowEntry, metaEntry }) => {
    const recId = rowEntry.recordId;
    const ts = runTs();
    metaMap.set(recId, {
      ...metaEntry,
      syncedAt: ts,
      status: LEDGER_SYNC_META_STATUS.SYNCED,
      holdReason: '',
    });
    clearLedgerSyncHoldWarningFromCellA(rowEntry.sheet, rowEntry.rowNumber);
    auditLogs.push({
      timestamp: ts,
      recordId: recId,
      fieldCodes: allFourCodesStr,
      operation: OP.HOLD_RESOLVED,
      method: executionMethod,
    });
    metaDirty = true;
  });

  // (4) 事前スキャン時点で保留・選択肢エラーの行（基準は変えず状態・A列警告・監査ログを記録）
  holdItems.forEach(({ rowEntry, metaEntry, evalResult }) => {
    const recId = rowEntry.recordId;
    const nextReason = String(evalResult.reason || '').trim();
    if (
      skipUnchangedHolds &&
      metaEntry &&
      metaEntry.status === LEDGER_SYNC_META_STATUS.HELD &&
      String(metaEntry.holdReason || '').trim() === nextReason
    ) {
      // 夜間自動同期: すでに同じ理由で保留済みの行は毎晩重複記録・再通知しない
      return;
    }

    const ts = runTs();
    if (metaEntry) {
      metaMap.set(recId, {
        ...metaEntry,
        syncedAt: ts,
        status: LEDGER_SYNC_META_STATUS.HELD,
        holdReason: evalResult.reason,
      });
      metaDirty = true;
    }
    applyLedgerSyncHoldWarningToCellA(rowEntry.sheet, rowEntry.rowNumber, evalResult.reason);
    let op = OP.HOLD;
    if (evalResult.category === CAT.OPTION_ERROR) {
      op = OP.OPTION_ERROR;
      optionErrorCount++;
    } else if (evalResult.category === CAT.HOLD_BOTH_CHANGED) {
      op = OP.CONFLICT;
      conflictCount++;
    } else {
      heldCount++;
    }
    auditLogs.push({
      timestamp: ts,
      recordId: recId,
      fieldCodes: evalResult.fieldCodes.join(',') || allFourCodesStr,
      operation: op,
      method: executionMethod,
    });
  });

  // (5) 送信予定行を最大100件チャンクで再読み取り＆PUT（270秒境界で安全中断・再開対応）
  let interrupted = false;
  let processedSendCount = 0;

  for (let offset = 0; offset < sendCandidates.length; offset += chunkSize) {
    if (isTimeExceeded()) {
      interrupted = true;
      nextResumeTimestamp = runTs();
      metaDirty = true;
      break;
    }

    const chunkItems = sendCandidates.slice(offset, offset + chunkSize);
    const chunkIds = chunkItems.map((item) => item.rowEntry.recordId);

    // 送る直前に台帳（対象チャンク行のみ。ずれ・重複検知時は全件フォールバック）と kintone を再読み取り
    const freshScan = readFreshLedgerSyncRowsForChunk(ss, chunkItems);
    let freshKintoneMap;
    try {
      freshKintoneMap = fetchAppBRecordsByIdsFromKintone(chunkIds);
    } catch (rereadErr) {
      const errStatus = rereadErr && rereadErr.httpStatus ? rereadErr.httpStatus : 0;
      const errCode = rereadErr && rereadErr.errorCode ? rereadErr.errorCode : 'READ_ERROR';
      if (errorOut) {
        errorOut.httpStatus = errStatus;
        errorOut.errorCode = errCode;
        errorOut.stage = 'PRE_PUT_REREAD';
      }
      Logger.log(`[台帳同期中止] 送信直前再読取失敗 HTTP=${errStatus} code=${errCode}`);
      if (metaDirty) {
        writeSyncMetaRecordsAndCursor(ss, metaMap, nextResumeAfterId, nextResumeTimestamp);
      }
      appendSyncAuditLogRows(ss, auditLogs);
      if (enableUi) {
        ss.toast(
          `送信直前の kintone 読み取りに失敗したため中断しました（HTTP ${errStatus}, code: ${errCode}）。`,
          '⚠️ 同期中断',
          8
        );
      }
      return {
        executed: true,
        reason: 'KINTONE_REREAD_ERROR',
        syncedCount: syncedCount,
        baselineUpdatedCount: baselineUpdatedCount,
        unverifiedResolvedCount: unverifiedResolvedCount,
        heldCount: heldCount,
        conflictCount: conflictCount,
        optionErrorCount: optionErrorCount,
        unverifiedCount: unverifiedCount,
        deferredLedgerChangedCount: deferredLedgerChangedCount,
        interrupted: true,
        remainingCount: sendCandidates.length - processedSendCount,
        resumeCursor: nextResumeAfterId,
      };
    }

    const putEntries = [];

    chunkItems.forEach((origItem) => {
      const recId = origItem.rowEntry.recordId;
      const freshRow = freshScan.rowByIdMap.get(recId);
      const curMeta = metaMap.get(recId) || null;
      const freshKintone = freshKintoneMap.get(recId) || null;
      const ts = runTs();

      // 台帳行が消えた・重複IDになった
      if (!freshRow) {
        if (curMeta) {
          metaMap.set(recId, {
            ...curMeta,
            syncedAt: ts,
            status: LEDGER_SYNC_META_STATUS.HELD,
            holdReason: '送信直前に台帳行が確認不可またはID重複',
          });
          metaDirty = true;
        }
        auditLogs.push({
          timestamp: ts,
          recordId: recId,
          fieldCodes: allFourCodesStr,
          operation: OP.HOLD,
          method: executionMethod,
        });
        heldCount++;
        return;
      }

      // 台帳の値がプレビュー/確認時から変わっていた場合（または確認後に新規出現した場合）は今回送らず次回へ回す
      const origNorm = approvedSendNormMap
        ? approvedSendNormMap.get(recId) || null
        : origItem.evalResult.ledgerNorm;
      const freshNorm = freshRow.norm;
      const ledgerChangedSincePreview =
        !origNorm ||
        freshNorm.ourDept !== origNorm.ourDept ||
        freshNorm.ourDoctor !== origNorm.ourDoctor ||
        freshNorm.replyStatus !== origNorm.replyStatus ||
        freshNorm.remarks !== origNorm.remarks;
      if (ledgerChangedSincePreview) {
        deferredLedgerChangedCount++;
        return;
      }

      // 最新 kintone 値で 1-7 ルールを再判定
      const reEval = evaluateLedgerSyncRow(freshRow, curMeta, freshKintone);
      if (reEval.category === CAT.BASELINE_UPDATE_CANDIDATE) {
        metaMap.set(recId, {
          recordId: recId,
          ledgerSheetName: freshRow.sheetName,
          ourDept: freshNorm.ourDept,
          ourDoctor: freshNorm.ourDoctor,
          replyStatus: freshNorm.replyStatus,
          remarks: freshNorm.remarks,
          revision: freshKintone ? String(freshKintone.revision || '') : '',
          syncedAt: ts,
          status: LEDGER_SYNC_META_STATUS.SYNCED,
          holdReason: '',
        });
        const clearedWarn = clearLedgerSyncHoldWarningFromCellA(freshRow.sheet, freshRow.rowNumber);
        auditLogs.push({
          timestamp: ts,
          recordId: recId,
          fieldCodes: reEval.fieldCodes.join(',') || allFourCodesStr,
          operation: OP.BASELINE_UPDATE,
          method: executionMethod,
        });
        if (reEval.wasPreviouslyHeld || clearedWarn) {
          auditLogs.push({
            timestamp: ts,
            recordId: recId,
            fieldCodes: reEval.fieldCodes.join(',') || allFourCodesStr,
            operation: OP.HOLD_RESOLVED,
            method: executionMethod,
          });
        }
        baselineUpdatedCount++;
        metaDirty = true;
        return;
      }

      if (reEval.category !== CAT.SEND_PLANNED) {
        // 送信直前に kintone 側変更・競合・レコード消失・選択肢エラー等が発生 → 送信せず保留
        if (curMeta) {
          metaMap.set(recId, {
            ...curMeta,
            syncedAt: ts,
            status: LEDGER_SYNC_META_STATUS.HELD,
            holdReason: reEval.reason,
          });
          metaDirty = true;
        }
        applyLedgerSyncHoldWarningToCellA(freshRow.sheet, freshRow.rowNumber, reEval.reason);
        let op = OP.HOLD;
        if (reEval.category === CAT.HOLD_BOTH_CHANGED || reEval.category === CAT.HOLD_KINTONE_CHANGED) {
          op = OP.CONFLICT;
          conflictCount++;
        } else if (reEval.category === CAT.OPTION_ERROR) {
          op = OP.OPTION_ERROR;
          optionErrorCount++;
        } else {
          heldCount++;
        }
        auditLogs.push({
          timestamp: ts,
          recordId: recId,
          fieldCodes: reEval.fieldCodes.join(',') || allFourCodesStr,
          operation: op,
          method: executionMethod,
        });
        return;
      }

      // 送信ペイロード構築: L・M・R は1つでも変われば3項目まとめて送信、N は別扱い
      const recordPayload = {};
      const sentFieldCodes = [];
      if (reEval.sendLmr) {
        recordPayload[fc.OUR_DEPT] = { value: freshNorm.ourDept };
        recordPayload[fc.OUR_DOCTOR] = { value: freshNorm.ourDoctor };
        recordPayload[fc.REMARKS] = { value: freshNorm.remarks };
        sentFieldCodes.push(fc.OUR_DEPT, fc.OUR_DOCTOR, fc.REMARKS);
      }
      if (reEval.sendReplyStatus) {
        recordPayload[fc.REPLY_STATUS] = { value: freshNorm.replyStatus };
        sentFieldCodes.push(fc.REPLY_STATUS);
      }

      putEntries.push({
        recordId: recId,
        freshRow: freshRow,
        curMeta: curMeta,
        freshNorm: freshNorm,
        wasPreviouslyHeld: reEval.wasPreviouslyHeld,
        sentFieldCodes: sentFieldCodes,
        payload: {
          id: recId,
          revision: String(freshKintone.revision || ''),
          record: recordPayload,
        },
      });
    });

    if (putEntries.length > 0) {
      const putRes = putLedgerSyncRecordsToKintone(putEntries.map((p) => p.payload));
      const ts = runTs();

      if (putRes.ok) {
        const revMap = new Map();
        (putRes.records || []).forEach((r) => {
          if (r && r.id !== undefined && r.revision !== undefined && String(r.revision).trim() !== '') {
            revMap.set(String(r.id).trim(), String(r.revision).trim());
          }
        });
        const missingRevIds = putEntries
          .map((p) => p.recordId)
          .filter((id) => !revMap.has(id));
        if (missingRevIds.length > 0) {
          try {
            const refetched = fetchAppBRecordsByIdsFromKintone(missingRevIds);
            refetched.forEach((rec, id) => {
              if (rec && rec.revision) {
                revMap.set(id, String(rec.revision));
              }
            });
          } catch (_) {
            // 再取得に失敗しても送信成功済みの値で基準を更新し、revisionは空で記録
          }
        }

        putEntries.forEach((entry) => {
          metaMap.set(entry.recordId, {
            recordId: entry.recordId,
            ledgerSheetName: entry.freshRow.sheetName,
            ourDept: entry.freshNorm.ourDept,
            ourDoctor: entry.freshNorm.ourDoctor,
            replyStatus: entry.freshNorm.replyStatus,
            remarks: entry.freshNorm.remarks,
            revision: revMap.get(entry.recordId) || '',
            syncedAt: ts,
            status: LEDGER_SYNC_META_STATUS.SYNCED,
            holdReason: '',
          });
          const clearedWarn = clearLedgerSyncHoldWarningFromCellA(
            entry.freshRow.sheet,
            entry.freshRow.rowNumber
          );
          auditLogs.push({
            timestamp: ts,
            recordId: entry.recordId,
            fieldCodes: entry.sentFieldCodes.join(','),
            operation: OP.SEND,
            method: executionMethod,
          });
          if (entry.wasPreviouslyHeld || clearedWarn) {
            auditLogs.push({
              timestamp: ts,
              recordId: entry.recordId,
              fieldCodes: entry.sentFieldCodes.join(','),
              operation: OP.HOLD_RESOLVED,
              method: executionMethod,
            });
          }
          syncedCount++;
          metaDirty = true;
        });
      } else if (putRes.outcomeType === 'UNVERIFIED') {
        const reason = `送信結果未確認（HTTP ${putRes.httpStatus}, code: ${putRes.errorCode}）`;
        putEntries.forEach((entry) => {
          if (entry.curMeta) {
            metaMap.set(entry.recordId, {
              ...entry.curMeta,
              syncedAt: ts,
              status: LEDGER_SYNC_META_STATUS.UNVERIFIED,
              holdReason: reason,
            });
            metaDirty = true;
          }
          applyLedgerSyncHoldWarningToCellA(entry.freshRow.sheet, entry.freshRow.rowNumber, reason);
          auditLogs.push({
            timestamp: ts,
            recordId: entry.recordId,
            fieldCodes: entry.sentFieldCodes.join(','),
            operation: OP.UNVERIFIED,
            method: executionMethod,
          });
          unverifiedCount++;
        });
        Logger.log(
          `[台帳同期UNVERIFIED] count=${putEntries.length} HTTP=${putRes.httpStatus} code=${putRes.errorCode}`
        );
      } else if (putRes.outcomeType === 'CONFLICT') {
        const reason = `kintoneリビジョン競合（HTTP ${putRes.httpStatus}, code: ${putRes.errorCode}）`;
        putEntries.forEach((entry) => {
          if (entry.curMeta) {
            metaMap.set(entry.recordId, {
              ...entry.curMeta,
              syncedAt: ts,
              status: LEDGER_SYNC_META_STATUS.HELD,
              holdReason: reason,
            });
            metaDirty = true;
          }
          applyLedgerSyncHoldWarningToCellA(entry.freshRow.sheet, entry.freshRow.rowNumber, reason);
          auditLogs.push({
            timestamp: ts,
            recordId: entry.recordId,
            fieldCodes: entry.sentFieldCodes.join(','),
            operation: OP.CONFLICT,
            method: executionMethod,
          });
          conflictCount++;
        });
        Logger.log(
          `[台帳同期競合] count=${putEntries.length} HTTP=${putRes.httpStatus} code=${putRes.errorCode}`
        );
      } else {
        // OPTION_ERROR またはその他 4xx SEND_ERROR: 項目を外した再送も1件ずつの自動再送もしない
        const errIndexSet = new Set(putRes.errorRecordIndices || []);
        const isOptionErr = putRes.outcomeType === 'OPTION_ERROR';
        putEntries.forEach((entry, idx) => {
          const isIdentifiedOptionErr =
            isOptionErr && (errIndexSet.size === 0 || errIndexSet.has(idx));
          const reason = isIdentifiedOptionErr
            ? `kintone選択肢エラー（HTTP ${putRes.httpStatus}, code: ${putRes.errorCode}）`
            : `kintone送信エラー（HTTP ${putRes.httpStatus}, code: ${putRes.errorCode}）`;
          if (entry.curMeta) {
            metaMap.set(entry.recordId, {
              ...entry.curMeta,
              syncedAt: ts,
              status: LEDGER_SYNC_META_STATUS.HELD,
              holdReason: reason,
            });
            metaDirty = true;
          }
          applyLedgerSyncHoldWarningToCellA(entry.freshRow.sheet, entry.freshRow.rowNumber, reason);
          auditLogs.push({
            timestamp: ts,
            recordId: entry.recordId,
            fieldCodes:
              (putRes.errorFields && putRes.errorFields.length > 0 && isIdentifiedOptionErr
                ? putRes.errorFields.join(',')
                : entry.sentFieldCodes.join(',')),
            operation: isIdentifiedOptionErr ? OP.OPTION_ERROR : OP.HOLD,
            method: executionMethod,
          });
          if (isIdentifiedOptionErr) {
            optionErrorCount++;
          } else {
            heldCount++;
          }
        });
        Logger.log(
          `[台帳同期エラー保留] type=${putRes.outcomeType} count=${putEntries.length} HTTP=${putRes.httpStatus} code=${putRes.errorCode}`
        );
      }
    }

    processedSendCount += chunkItems.length;
    const lastIdInChunk = chunkItems[chunkItems.length - 1].rowEntry.recordId;
    nextResumeAfterId = lastIdInChunk;

    // チャンク完了後に 270秒 経過していれば残りチャンクを残して安全中断
    if (offset + chunkSize < sendCandidates.length && isTimeExceeded()) {
      interrupted = true;
      nextResumeTimestamp = runTs();
      metaDirty = true;
      break;
    }
  }

  const remainingCount = sendCandidates.length - processedSendCount;
  if (!interrupted) {
    nextResumeAfterId = '';
    nextResumeTimestamp = '';
    if (hasResumeCursor) {
      metaDirty = true;
    }
  }

  if (metaDirty) {
    writeSyncMetaRecordsAndCursor(ss, metaMap, nextResumeAfterId, nextResumeTimestamp);
  }
  appendSyncAuditLogRows(ss, auditLogs);

  if (enableUi) {
    const doneSummary = interrupted
      ? `270秒安全上限のため途中保存して中断しました（今回送信 ${syncedCount}件 / 残り ${remainingCount}件）。もう一度同じメニューを実行すると続きから再開します。`
      : `手動同期完了: 送信 ${syncedCount}件 / 基準更新 ${baselineUpdatedCount}件 / 保留 ${heldCount}件 / 競合 ${conflictCount}件 / 選択肢エラー ${optionErrorCount}件 / UNVERIFIED ${unverifiedCount}件` +
        (deferredLedgerChangedCount > 0 ? ` / 確認中変更で次回回し ${deferredLedgerChangedCount}件` : '');
    ss.toast(doneSummary, interrupted ? '⏳ 台帳同期中断（再開可）' : '🔄 台帳同期完了', 10);
  }

  return {
    executed: true,
    reason: interrupted ? 'INTERRUPTED_TIME_BUDGET' : 'OK',
    syncedCount: syncedCount,
    baselineUpdatedCount: baselineUpdatedCount,
    unverifiedResolvedCount: unverifiedResolvedCount,
    heldCount: heldCount,
    conflictCount: conflictCount,
    optionErrorCount: optionErrorCount,
    unverifiedCount: unverifiedCount,
    deferredLedgerChangedCount: deferredLedgerChangedCount,
    interrupted: interrupted,
    remainingCount: remainingCount,
    resumeCursor: nextResumeAfterId,
  };
}

function runLedgerSyncManual(arg) {
  const { ss, nowFn, timeBudgetMs, chunkSize } = resolveLedgerSyncOptions(arg);

  if (!ss) {
    return createEmptyLedgerSyncResult('NO_SPREADSHEET');
  }

  const ui = getLedgerSyncUiSafe();
  if (!ui) {
    ss.toast(
      '確認画面を表示できないため、台帳→kintone同期を中止しました（何も送信していません）。',
      '⚠️ 同期中止',
      6
    );
    return createEmptyLedgerSyncResult('UI_UNAVAILABLE');
  }

  // 読み取りだけの事前確認と YES/NO 確認画面はロック取得前に実施する
  const preAnalysis = runLedgerSyncAnalysisReadOnly(ss);
  if (!preAnalysis.ok) {
    const errMsg = `kintone の読み取りに失敗したため、手動同期を中止しました（HTTP ${preAnalysis.httpStatus}, code: ${preAnalysis.errorCode}）。何も書き込んでいません。`;
    Logger.log(`[台帳同期中止] 事前読取失敗 HTTP=${preAnalysis.httpStatus} code=${preAnalysis.errorCode}`);
    ui.alert('🔄 台帳→kintone手動同期', errMsg, ui.ButtonSet.OK);
    return createEmptyLedgerSyncResult('KINTONE_READ_ERROR');
  }

  const prePartitioned = partitionLedgerSyncEvaluations(preAnalysis);
  const {
    resumeAfterId,
    hasResumeCursor,
    sendCandidates,
    unverifiedItems,
    convergedItems,
    holdItems,
    hasAnyAction,
  } = prePartitioned;

  if (!hasAnyAction) {
    ss.toast('同期または状態更新が必要な行はありませんでした。', 'ℹ️ 台帳→kintone同期', 5);
    return createEmptyLedgerSyncResult('NO_ACTION_NEEDED');
  }

  const promptLines = [
    `台帳の修正内容を kintone App ${SANTE_CONFIG.KINTONE.DEFAULT_APP_ID} へ手動同期しますか？`,
    '',
    `・送信予定: ${sendCandidates.length}件`,
    `・基準更新候補（両側一致）: ${convergedItems.length}件`,
    `・UNVERIFIED 再確認: ${unverifiedItems.length}件`,
    `・保留・選択肢エラー記録: ${holdItems.length}件`,
    '',
    '【同期対象項目】L列（当院担当診療科）・M列（担当医師）・N列（返書ステータス）・R列（備考・連絡事項）の4項目のみ',
    '※送信直前に台帳と kintone を再読み取りし、変更・競合がある行は送信せず保留にします。',
  ];
  if (hasResumeCursor) {
    promptLines.push(`※前回の270秒中断の続き（レコードID > ${resumeAfterId}）から処理します。`);
  }

  let response;
  try {
    response = ui.alert(
      '🔄 台帳→kintone 手動同期の確認',
      promptLines.join('\n'),
      ui.ButtonSet.YES_NO
    );
  } catch (_) {
    Logger.log('[台帳同期中止] 確認画面の表示中に例外が発生しました。');
    ss.toast('確認画面の表示に失敗したため、手動同期を中止しました。', '⚠️ 同期中止', 6);
    return createEmptyLedgerSyncResult('ALERT_ERROR');
  }

  if (response !== ui.Button.YES) {
    ss.toast('台帳→kintone手動同期をキャンセルしました（何も送信していません）。', 'ℹ️ キャンセル', 5);
    return createEmptyLedgerSyncResult('CANCELLED');
  }

  const approvedSendNormMap = new Map();
  sendCandidates.forEach((item) => {
    if (item && item.rowEntry && item.rowEntry.recordId && item.evalResult && item.evalResult.ledgerNorm) {
      approvedSendNormMap.set(item.rowEntry.recordId, item.evalResult.ledgerNorm);
    }
  });

  // YES のあとでスクリプトロックを取得し、270秒計測開始と最新状態の読み直しを行ってから実行する
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) {
    ss.toast(
      '現在別のプロセスが一括処理または同期を実行中です。しばらく待ってから再実行してください。',
      '⏳ 処理中',
      5
    );
    return createEmptyLedgerSyncResult('LOCK_BUSY');
  }

  try {
    const startTimeMs = nowFn();
    const freshAnalysis = runLedgerSyncAnalysisReadOnly(ss);
    if (!freshAnalysis.ok) {
      const errMsg = `kintone の再読み取りに失敗したため、手動同期を中止しました（HTTP ${freshAnalysis.httpStatus}, code: ${freshAnalysis.errorCode}）。何も書き込んでいません。`;
      Logger.log(`[台帳同期中止] ロック後再読取失敗 HTTP=${freshAnalysis.httpStatus} code=${freshAnalysis.errorCode}`);
      ui.alert('🔄 台帳→kintone手動同期', errMsg, ui.ButtonSet.OK);
      return createEmptyLedgerSyncResult('KINTONE_READ_ERROR');
    }

    const freshPartitioned = partitionLedgerSyncEvaluations(freshAnalysis);
    if (!freshPartitioned.hasAnyAction) {
      ss.toast('最新状態を再確認したところ、同期または状態更新が必要な行はありませんでした。', 'ℹ️ 台帳→kintone同期', 5);
      return createEmptyLedgerSyncResult('NO_ACTION_NEEDED');
    }

    return executeLedgerSyncCore(ss, freshAnalysis, freshPartitioned, {
      executionMethod: LEDGER_SYNC_AUDIT_METHOD.MANUAL,
      enableUi: true,
      skipUnchangedHolds: false,
      nowFn: nowFn,
      startTimeMs: startTimeMs,
      timeBudgetMs: timeBudgetMs,
      chunkSize: chunkSize,
      approvedSendNormMap: approvedSendNormMap,
    });
  } finally {
    lock.releaseLock();
  }
}

// ============================================================================
// 🌙 台帳→kintone 夜間自動同期（毎日1時台・件数上限・応答本文非出力Slack通知・ON/OFF）
// ============================================================================

/**
 * 夜間自動同期専用の安全な Slack 通知関数
 * - 既存の sendSlackNotification は変更せず、エラー時も応答本文（responseText）・スタック・PHI を
 *   ログにも Slack にも一切出力しない。
 * - 件数と状態のみを送る前提で呼び出すこと。
 *
 * @param {string} title
 * @param {string} message
 * @param {'INFO'|'SUCCESS'|'WARNING'|'ERROR'} level
 * @param {Object=} extraFields
 * @return {boolean}
 */
function sendLedgerSyncNightlySlackSafe(title, message, level, extraFields) {
  let slackWebhookUrl = '';
  try {
    const cfg = getSecretConfig();
    slackWebhookUrl = cfg && cfg.slackWebhookUrl ? String(cfg.slackWebhookUrl).trim() : '';
  } catch (_) {
    Logger.log('[台帳夜間同期Slack通知スキップ] 設定読取エラー');
    return false;
  }

  if (!slackWebhookUrl) {
    Logger.log(
      `[台帳夜間同期Slack通知スキップ(URL未設定)] [${level || 'INFO'}] ${title} (length: ${String(message || '').length})`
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
        text: String(message || ''),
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
      // 応答本文（getContentText）は絶対にログへ出力しない
      Logger.log(`[台帳夜間同期Slack通知エラー] HTTP ${code}`);
      return false;
    }
    return true;
  } catch (err) {
    const errName = err && err.name ? String(err.name) : 'Error';
    Logger.log(`[台帳夜間同期Slack通知例外] ${errName}`);
    return false;
  }
}

/**
 * 毎日1時台の定期トリガーから呼び出される台帳→kintone 夜間自動同期エントリポイント
 * - UI（SpreadsheetApp.getUi / ui.alert / ss.toast）を一切使用しない
 * - LockService.getScriptLock() を取得し、取れなければ何もせず見送り通知、必ず finally で解放する
 * - 送信予定（カーソル以降）が SANTE_CONFIG.LEDGER_SYNC.NIGHTLY_MAX_SEND_COUNT を超えた場合は
 *   1件も送らず、台帳・kintone・同期メタを変更せず「停止（件数超過）」として終了・通知する
 * - 基準未作成行は自動登録も送信もしない
 * - 270秒超過時は L2:M2 へ再開位置を保存して終了（続き用トリガーは作成せず翌日夜間に再開）
 * - 知らせることがある夜だけ Slack へ件数・状態のみ通知する（値・レコードID・PHI・応答本文は一切出力しない）
 *
 * @param {*=} arg GAS時間トリガーイベントまたはテスト用 options
 * @return {Object}
 */
function runScheduledLedgerSyncNightly(arg) {
  const { ss, nowFn, timeBudgetMs, chunkSize } = resolveLedgerSyncOptions(arg);
  const maxSendCount =
    SANTE_CONFIG.LEDGER_SYNC && Number(SANTE_CONFIG.LEDGER_SYNC.NIGHTLY_MAX_SEND_COUNT) > 0
      ? Number(SANTE_CONFIG.LEDGER_SYNC.NIGHTLY_MAX_SEND_COUNT)
      : 20;

  if (!ss) {
    Logger.log('[台帳夜間自動同期中止] アクティブなスプレッドシートを取得できませんでした。');
    sendLedgerSyncNightlySlackSafe(
      '台帳→kintone 夜間自動同期: 中止（スプレッドシート取得不可）',
      'スプレッドシートを取得できなかったため、今回の夜間自動同期を中止しました（何も書き込んでいません）。',
      'ERROR',
      { 状態: 'スプレッドシート取得不可' }
    );
    return {
      ...createEmptyLedgerSyncResult('NO_SPREADSHEET'),
      notified: true,
    };
  }

  const startTimeMs = nowFn();
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) {
    Logger.log('[台帳夜間自動同期見送り] ロック使用中のため見送り');
    sendLedgerSyncNightlySlackSafe(
      '台帳→kintone 夜間自動同期: ロック使用中のため見送り',
      '別の処理が一括実行または同期を実行中のため、今回の夜間自動同期は見送りました（何も送信・更新していません）。',
      'WARNING',
      { 状態: 'ロック使用中のため見送り' }
    );
    return {
      ...createEmptyLedgerSyncResult('LOCK_BUSY'),
      notified: true,
    };
  }

  try {
    const analysis = runLedgerSyncAnalysisReadOnly(ss);
    if (!analysis.ok) {
      Logger.log(
        `[台帳夜間自動同期中止] kintone事前読取失敗 HTTP=${analysis.httpStatus} code=${analysis.errorCode}`
      );
      sendLedgerSyncNightlySlackSafe(
        '台帳→kintone 夜間自動同期: kintone読み取り失敗',
        'kintone の読み取りに失敗したため、今回の夜間自動同期を中止しました（何も書き込んでいません）。',
        'ERROR',
        {
          状態: 'kintone読み取り失敗',
          HTTPステータス: String(analysis.httpStatus || 0),
          エラーコード: String(analysis.errorCode || 'READ_ERROR'),
        }
      );
      return {
        ...createEmptyLedgerSyncResult('KINTONE_READ_ERROR'),
        notified: true,
      };
    }

    const partitioned = partitionLedgerSyncEvaluations(analysis);

    // 1-3. 安全装置: カーソルより後ろの送信予定件数が上限を超えた場合は 1件も送らず停止
    if (partitioned.sendCandidates.length > maxSendCount) {
      const plannedCount = partitioned.sendCandidates.length;
      const ts = formatLedgerSyncTimestampJst(nowFn());
      Logger.log(
        `[台帳夜間自動同期停止] 件数超過 planned=${plannedCount} max=${maxSendCount}`
      );
      appendSyncAuditLogRows(ss, [
        {
          timestamp: ts,
          recordId: '-',
          fieldCodes: '-',
          operation: LEDGER_SYNC_AUDIT_OP.STOPPED_OVER_LIMIT,
          method: LEDGER_SYNC_AUDIT_METHOD.NIGHTLY,
        },
      ]);
      sendLedgerSyncNightlySlackSafe(
        '台帳→kintone 夜間自動同期: 停止（件数超過）',
        `送信予定件数が夜間自動同期の上限（${maxSendCount}件）を超えたため、1件も送信せずに停止しました（kintone・台帳・同期メタは変更していません）。差分プレビューを確認のうえ手動同期してください。`,
        'WARNING',
        {
          状態: '停止（件数超過）',
          送信予定件数: `${plannedCount}件`,
          上限件数: `${maxSendCount}件`,
        }
      );
      return {
        ...createEmptyLedgerSyncResult('STOPPED_OVER_LIMIT'),
        status: LEDGER_SYNC_AUDIT_OP.STOPPED_OVER_LIMIT,
        plannedSendCount: plannedCount,
        maxSendCount: maxSendCount,
        notified: true,
      };
    }

    if (!partitioned.hasAnyAction) {
      return {
        ...createEmptyLedgerSyncResult('NO_ACTION_NEEDED'),
        notified: false,
      };
    }

    const errorOut = {};
    const res = executeLedgerSyncCore(ss, analysis, partitioned, {
      executionMethod: LEDGER_SYNC_AUDIT_METHOD.NIGHTLY,
      enableUi: false,
      skipUnchangedHolds: true,
      nowFn: nowFn,
      startTimeMs: startTimeMs,
      timeBudgetMs: timeBudgetMs,
      chunkSize: chunkSize,
      errorOut: errorOut,
    });

    if (res.reason === 'KINTONE_REREAD_ERROR') {
      sendLedgerSyncNightlySlackSafe(
        '台帳→kintone 夜間自動同期: kintone読み取り失敗',
        '処理途中の kintone 読み取りに失敗したため、夜間自動同期を中断しました。',
        'ERROR',
        {
          状態: 'kintone読み取り失敗',
          HTTPステータス: String(errorOut.httpStatus || 0),
          エラーコード: String(errorOut.errorCode || 'READ_ERROR'),
          今回送信: `${res.syncedCount}件`,
          残り: `${res.remainingCount}件`,
        }
      );
      return { ...res, notified: true };
    }

    const hasNoticeableIssue =
      res.heldCount > 0 ||
      res.conflictCount > 0 ||
      res.optionErrorCount > 0 ||
      res.unverifiedCount > 0 ||
      res.interrupted;
    const shouldNotify = res.syncedCount > 0 || hasNoticeableIssue;

    if (shouldNotify) {
      const level = res.interrupted || hasNoticeableIssue ? 'WARNING' : 'SUCCESS';
      const title = res.interrupted
        ? '台帳→kintone 夜間自動同期: 270秒上限で中断（翌日夜間に続きから処理）'
        : hasNoticeableIssue
          ? '台帳→kintone 夜間自動同期完了（要確認あり）'
          : '台帳→kintone 夜間自動同期完了';
      const summary = res.interrupted
        ? `270秒安全上限のため途中位置を保存して中断しました。残り ${res.remainingCount}件 は翌日の夜間に続きから処理します（急ぎの場合は手動同期で再開できます）。`
        : '夜間の台帳→kintone 自動同期（L・M・N・R列）が完了しました。';
      const fields = {
        送信: `${res.syncedCount}件`,
        基準更新: `${res.baselineUpdatedCount}件`,
        保留: `${res.heldCount}件`,
        競合: `${res.conflictCount}件`,
        選択肢エラー: `${res.optionErrorCount}件`,
        UNVERIFIED: `${res.unverifiedCount}件`,
      };
      if (res.interrupted) {
        fields['状態'] = '270秒中断';
        fields['残り件数'] = `${res.remainingCount}件`;
      }
      sendLedgerSyncNightlySlackSafe(title, summary, level, fields);
    }

    return {
      ...res,
      notified: shouldNotify,
    };
  } catch (err) {
    const errName = err && err.name ? String(err.name) : 'Error';
    Logger.log(`[台帳夜間自動同期例外] ${errName}`);
    sendLedgerSyncNightlySlackSafe(
      '台帳→kintone 夜間自動同期: 異常終了',
      '夜間自動同期の処理中に予期せぬエラーが発生したため停止しました（詳細は管理者が確認してください）。',
      'ERROR',
      { 状態: '異常終了', エラー種別: errName }
    );
    return {
      ...createEmptyLedgerSyncResult('UNEXPECTED_ERROR'),
      notified: true,
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * メニュー「🔄 台帳→kintone同期 ＞ 🌙 夜間自動同期をON（毎日1時台）」本体
 * - 最初に ui.alert（YES/NO）で確認し、YES のときだけ同名トリガーを全削除してから 1件のみ作成する
 * - 既存の施設マスター同期・未返書リマインドのトリガーには触れない
 *
 * @param {*=} arg
 * @return {{enabled: boolean, reason: string, triggerCount: number}}
 */
function enableLedgerSyncNightlyTrigger(arg) {
  const { ss } = resolveLedgerSyncOptions(arg);
  const ui = getLedgerSyncUiSafe();
  const maxSendCount =
    SANTE_CONFIG.LEDGER_SYNC && Number(SANTE_CONFIG.LEDGER_SYNC.NIGHTLY_MAX_SEND_COUNT) > 0
      ? Number(SANTE_CONFIG.LEDGER_SYNC.NIGHTLY_MAX_SEND_COUNT)
      : 20;
  const triggerHour =
    SANTE_CONFIG.LEDGER_SYNC && typeof SANTE_CONFIG.LEDGER_SYNC.NIGHTLY_TRIGGER_HOUR === 'number'
      ? SANTE_CONFIG.LEDGER_SYNC.NIGHTLY_TRIGGER_HOUR
      : 1;

  const getCurrentCount = () => {
    try {
      return ScriptApp.getProjectTriggers().filter(
        (t) => t.getHandlerFunction() === LEDGER_SYNC_NIGHTLY_TRIGGER_HANDLER
      ).length;
    } catch (_) {
      return 0;
    }
  };

  if (!ui) {
    if (ss) {
      ss.toast(
        '確認画面を表示できないため、夜間自動同期トリガーの登録を中止しました（トリガーは変更していません）。',
        '⚠️ 登録中止',
        6
      );
    }
    return { enabled: false, reason: 'UI_UNAVAILABLE', triggerCount: getCurrentCount() };
  }

  const promptText = [
    `台帳→kintone 夜間自動同期を ON（毎日 ${triggerHour}時台・Asia/Tokyo）にしますか？`,
    '',
    '・同期対象は年度別連携台帳の L列（当院担当診療科）・M列（担当医師）・N列（返書ステータス）・R列（備考・連絡事項）の4列だけです。',
    `・1回の送信予定が上限（${maxSendCount}件）を超えた夜は、1件も送らずに停止して Slack へ件数のみ通知します。`,
    '・同期の基準がない行（基準未作成）は自動で登録も送信もしません。',
    '・重複防止のため、既存の夜間自動同期トリガーを整理してから1件だけ登録します（施設マスター同期・未返書リマインドのトリガーには影響しません）。',
  ].join('\n');

  let response;
  try {
    response = ui.alert('🌙 夜間自動同期をONにする確認', promptText, ui.ButtonSet.YES_NO);
  } catch (_) {
    Logger.log('[台帳夜間トリガーON中止] 確認画面の表示中に例外が発生しました。');
    if (ss) {
      ss.toast('確認画面の表示に失敗したため、トリガー登録を中止しました。', '⚠️ 登録中止', 6);
    }
    return { enabled: false, reason: 'ALERT_ERROR', triggerCount: getCurrentCount() };
  }

  if (response !== ui.Button.YES) {
    if (ss) {
      ss.toast('夜間自動同期の ON をキャンセルしました（トリガーは変更していません）。', 'ℹ️ キャンセル', 5);
    }
    return { enabled: false, reason: 'CANCELLED', triggerCount: getCurrentCount() };
  }

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) {
    Logger.log('[台帳夜間トリガーON中断] ロック使用中のため中断');
    if (ss) {
      ss.toast(
        '現在別の処理が実行中のため、夜間自動同期トリガーの ON を中止しました（トリガーは変更していません）。しばらく待ってから再実行してください。',
        '⏳ 処理中',
        6
      );
    }
    return { enabled: false, reason: 'LOCK_BUSY', triggerCount: getCurrentCount() };
  }

  try {
    const existingTriggers = ScriptApp.getProjectTriggers();
    existingTriggers.forEach((trigger) => {
      if (trigger.getHandlerFunction() === LEDGER_SYNC_NIGHTLY_TRIGGER_HANDLER) {
        ScriptApp.deleteTrigger(trigger);
      }
    });

    ScriptApp.newTrigger(LEDGER_SYNC_NIGHTLY_TRIGGER_HANDLER)
      .timeBased()
      .everyDays(1)
      .atHour(triggerHour)
      .create();

    if (ss) {
      ss.toast(
        `毎日 ${triggerHour}時台に台帳→kintone（L・M・N・R列）を自動同期するトリガーを ON（1件）にしました。`,
        '🌙 夜間自動同期 ON',
        6
      );
    }
    return { enabled: true, reason: 'OK', triggerCount: 1 };
  } finally {
    lock.releaseLock();
  }
}

/**
 * メニュー専用ラッパー（GAS が渡すイベント引数をテスト引数と取り違えないため）
 */
function enableLedgerSyncNightlyTriggerMenu() {
  return enableLedgerSyncNightlyTrigger();
}

/**
 * メニュー「🔄 台帳→kintone同期 ＞ 🌙 夜間自動同期をOFF」本体
 * - 夜間自動同期（runScheduledLedgerSyncNightly）のトリガーのみを削除する
 * - 施設マスター同期・未返書リマインドのトリガーには一切触れない
 *
 * @param {*=} arg
 * @return {{disabled: boolean, deletedCount: number, reason: string}}
 */
function disableLedgerSyncNightlyTrigger(arg) {
  const { ss } = resolveLedgerSyncOptions(arg);
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) {
    Logger.log('[台帳夜間トリガーOFF中断] ロック使用中のため中断');
    if (ss) {
      ss.toast(
        '現在別の処理が実行中のため、夜間自動同期トリガーの OFF を中止しました（トリガーは変更していません）。しばらく待ってから再実行してください。',
        '⏳ 処理中',
        6
      );
    }
    return {
      disabled: false,
      deletedCount: 0,
      reason: 'LOCK_BUSY',
    };
  }

  try {
    const existingTriggers = ScriptApp.getProjectTriggers();
    let deletedCount = 0;

    existingTriggers.forEach((trigger) => {
      if (trigger.getHandlerFunction() === LEDGER_SYNC_NIGHTLY_TRIGGER_HANDLER) {
        ScriptApp.deleteTrigger(trigger);
        deletedCount++;
      }
    });

    if (ss) {
      const msg =
        deletedCount > 0
          ? `台帳→kintone 夜間自動同期トリガーを OFF にしました（${deletedCount}件削除）。`
          : '台帳→kintone 夜間自動同期トリガーはすでに OFF（未登録）でした。';
      ss.toast(msg, '🌙 夜間自動同期 OFF', 6);
    }

    return {
      disabled: true,
      deletedCount: deletedCount,
      reason: 'OK',
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * メニュー専用ラッパー（GAS が渡すイベント引数をテスト引数と取り違えないため）
 */
function disableLedgerSyncNightlyTriggerMenu() {
  return disableLedgerSyncNightlyTrigger();
}
