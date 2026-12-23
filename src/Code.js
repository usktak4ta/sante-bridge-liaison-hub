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
  if (st === S.EXCLUDED_PENDING || st.startsWith('📌 消込先なし')) {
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

      // 同一消込先ID競合チェック（返書・後方共通。🔓重複確認済であっても絶対にバイパスしない）
      const isReplyOrBackward =
        colData.phase === SANTE_CONFIG.PHASES.REPLY ||
        colData.phase === SANTE_CONFIG.PHASES.BACKWARD;
      const isAlreadyRepliedByNote = String(colData.row18Note || '').includes('[消込完了]');
      if (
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

      // 重複・同日別科・バッチ内重複ガード（新規登録対象の前方・後方）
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

            chunk.forEach((item, idx) => {
              const colData = item._colData;
              const colNum = colData.colNumber;
              const recId = chunkIds[idx] || '';

              const visitNote = `kintone登録済: レコードID #${recId} (${nowStr})`;
              inputSheet.getRange(rows.VISIT_DATE, colNum).setNote(visitNote);
              colData.row5Note = visitNote;
              colData._alreadyPosted = true;

              if (colData._hasPendingReplyPut) {
                // 消込先がある後方（逆紹介）列は、返書消込PUT完了まで完了扱い・自動クリア対象にしない
                const awaitStatus = S.POSTED_AWAITING_REPLY_PUT;
                inputSheet
                  .getRange(statusRow, colNum)
                  .setValue(awaitStatus)
                  .setBackground(getInputStatusCellBackground(awaitStatus))
                  .clearNote();
                colData.syncStatus = awaitStatus;
              } else {
                inputSheet
                  .getRange(statusRow, colNum)
                  .setValue(S.SYNCED)
                  .setBackground('#d9ead3')
                  .clearNote();
                colData.syncStatus = S.SYNCED;
                if (item._matchType !== 'partial') {
                  syncedColNumbersSet.add(colNum);
                }
              }
            });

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

              chunk.forEach((item) => {
                const colNum = item.colData.colNumber;
                const targetCell = inputSheet.getRange(rows.TARGET_RECORD_INFO, colNum);
                const prevNote = targetCell.getNote();
                targetCell
                  .setNote(
                    `${prevNote ? prevNote + '\n' : ''}[消込完了] kintone#${item.kintoneRecordId} / 返書日:${item.replyDate} (${nowStr})`
                  )
                  .setBackground(null);

                inputSheet
                  .getRange(statusRow, colNum)
                  .setValue(S.SYNCED)
                  .setBackground('#d9ead3')
                  .clearNote();
                item.colData.syncStatus = S.SYNCED;

                const resolvedFacility = ledgerCache.resolveFacilityCached(item.colData.facilityName);
                if (resolvedFacility.matchType !== 'partial') {
                  syncedColNumbersSet.add(colNum);
                }
              });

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

  // 5. タブ⑤: 📥 大量JSON貼付（月次漏れチェック用）
  getOrCreateBulkJsonInputSheet(ss);

  ss.toast(
    '全タブ（紹介・逆紹介入力 / 📥 大量JSON貼付 / 年度別連携台帳 / 施設マスター / 未返書・FAX未送信一覧）の整備が完了しました。',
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
    reminderTriggerStatus = '登録済（2件・曜日は未確認）';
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
