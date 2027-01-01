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
 * 患者IDを索引比較用に正規化する（全角→半角・空白除去・先頭ゼロ除去。空欄は ''）
 * @param {string|number|null|undefined} rawId
 * @return {string}
 */
function normalizePatientIdForIndex(rawId) {
  const compact = normalizeCompactString(rawId);
  if (!compact) return '';
  const stripped = compact.replace(/^0+/, '');
  return stripped || '0';
}

/**
 * 自由入力の連携先診療科名を重複／同日別科比較用に表記統一する
 * （例: 「脳外」「脳外科」→「脳神経外科」、「リハ」「リハビリ」→「リハビリテーション科」）
 * @param {string|null|undefined} rawDept
 * @return {string}
 */
function normalizeFacilityDeptForCompare(rawDept) {
  if (rawDept === null || rawDept === undefined || rawDept === '') return '';
  let s = String(rawDept)
    .normalize('NFKC')
    .replace(/[\s\u3000]+/g, '')
    .trim();
  if (!s) return '';

  // 末尾の「外来」「病棟」「部門」を固有科名が残る場合のみ除去
  const strippedSuffix = s.replace(/(?:外来|病棟|部門)$/, '');
  if (strippedSuffix.length >= 2) {
    s = strippedSuffix;
  }

  const lower = s.toLowerCase();

  // 具体的な科名から順に正規化
  if (s === '脳神経内科外科' || s === '脳神経内外科') return '脳神経内科外科';
  if (s === '脳外' || s === '脳外科' || s === '脳神経外科' || lower === 'ns') return '脳神経外科';
  if (s === '脳内' || s === '脳内科' || s === '神経内科' || s === '脳神経内科') return '脳神経内科';
  if (s === '心血外' || s === '心臓血管外科') return '心臓血管外科';
  if (s === '血外' || s === '血管外科') return '血管外科';
  if (s === '整形' || s === '整外' || s === '整形外科') return '整形外科';
  if (
    s === 'リハ' ||
    s === 'リハ科' ||
    s === 'リハビリ' ||
    s === 'リハビリ科' ||
    s === 'リハビリテーション' ||
    s === 'リハビリテーション科'
  ) {
    return 'リハビリテーション科';
  }
  if (s === '循内' || s === '循環器' || s === '循環器科' || s === '循環器内科') return '循環器内科';
  if (s === '消内' || s === '消化器' || s === '消化器科' || s === '消化器内科') return '消化器内科';
  if (s === '呼内' || s === '呼吸器' || s === '呼吸器科' || s === '呼吸器内科') return '呼吸器内科';
  if (
    s === '糖尿病内科' ||
    s === '代謝内科' ||
    s === '内分泌内科' ||
    s === '内分泌代謝内科' ||
    s === '糖尿病・内分泌内科'
  ) {
    return '糖尿病・内分泌内科';
  }
  if (s === '腎内' || s === '腎臓内科') return '腎臓内科';
  if (s === '血内' || s === '血液内科') return '血液内科';
  if (s === '総診' || s === '総合内科' || s === '総合診療科') return '総合診療科';
  if (s === '消外' || s === '消化器外科') return '消化器外科';
  if (s === '一般内科' || s === '内科') return '内科';
  if (s === '一般外科' || s === '外科') return '外科';
  if (s === '放射線' || s === '放射線科' || s === '画像診断科' || s === '放射線診断科') return '放射線科';
  if (s === '泌尿器' || s === '泌尿器科') return '泌尿器科';
  if (s === '皮膚' || s === '皮膚科') return '皮膚科';
  if (s === '眼科') return '眼科';
  if (s === '耳鼻' || s === '耳鼻科' || s === '耳鼻咽喉科') return '耳鼻咽喉科';
  if (s === '産婦' || s === '産婦人科') return '産婦人科';
  if (s === '小児' || s === '小児科') return '小児科';
  if (s === '救急' || s === '救急科' || lower === 'er') return '救急科';

  return s;
}

/**
 * 当院担当診療科を比較用に正規化する
 * @param {string|null|undefined} rawOurDept
 * @return {string}
 */
function normalizeOurDeptForCompare(rawOurDept) {
  const trimmed = String(rawOurDept || '').trim();
  if (!trimmed) return '';
  if (typeof normalizeOurDeptAndDoctor === 'function') {
    const norm = normalizeOurDeptAndDoctor(trimmed, '');
    if (norm && norm.dept) return norm.dept;
  }
  return normalizeFacilityDeptForCompare(trimmed);
}

/**
 * 重複基本キーが一致した2レコード間で、詳細比較項目を比較し
 * - exact_duplicate（全比較項目が一致または双方空欄 → 月次一括除外対象）
 * - duplicate_partial_blank（異なる項目はないが、いずれかの比較項目で片方のみ空欄 → 要確認・一括除外しない）
 * - same_day_other_dept（両方に値があり異なる項目が1つ以上 → 同日別科・一括除外しない）
 * を判定する。
 *
 * 比較項目の組み合わせ:
 * - 前方（紹介・受入）: 連携先診療科 / 連携先医師名 / 紹介先診療科 / 当院担当診療科 の4項目
 * - 後方（逆紹介・送出）: 連携先診療科 / 連携先医師名 / 当院担当診療科 の3項目
 *   （※紹介先診療科は前方専用で後方では仕様上つねに空欄のため、後方比較には含めない）
 *
 * @param {Object} recA
 * @param {Object} recB
 * @param {string} phase
 * @return {{
 *   kind: 'exact_duplicate'|'duplicate_partial_blank'|'same_day_other_dept',
 *   differingFields: Array<string>,
 *   oneSideBlankFields: Array<string>
 * }}
 */
function compareDuplicateDetailFields(recA, recB, phase) {
  const phaseStr = String(phase || '').trim();
  const isForward =
    phaseStr === SANTE_CONFIG.PHASES.FORWARD || phaseStr.startsWith('前方');

  const differingFields = [];
  const oneSideBlankFields = [];

  const checkTextEqual = (label, normA, normB) => {
    const hasA = Boolean(normA);
    const hasB = Boolean(normB);
    if (hasA && hasB) {
      if (normA !== normB) {
        differingFields.push(label);
      }
    } else if (hasA !== hasB) {
      oneSideBlankFields.push(label);
    }
  };

  // 1. 連携先診療科（自由入力のため表記ゆれ統一後に比較）
  checkTextEqual(
    '連携先診療科',
    normalizeFacilityDeptForCompare(recA.facilityDept),
    normalizeFacilityDeptForCompare(recB.facilityDept)
  );

  // 2. 連携先医師名（敬称除去・連名分割ベースで比較）
  const docsA = splitAndNormalizeDoctors(recA.facilityDoctor);
  const docsB = splitAndNormalizeDoctors(recB.facilityDoctor);
  if (docsA.length > 0 && docsB.length > 0) {
    if (!isLock3DoctorMatched(recA.facilityDoctor, recB.facilityDoctor)) {
      differingFields.push('連携先医師名');
    }
  } else if (docsA.length !== docsB.length) {
    oneSideBlankFields.push('連携先医師名');
  }

  // 3. 紹介先診療科（前方のみ比較対象。後方では仕様上つねに空欄のため比較しない）
  if (isForward) {
    const normRefA =
      typeof normalizeReferralDeptOption === 'function'
        ? normalizeReferralDeptOption(recA.referralDept, phaseStr)
        : String(recA.referralDept || '').trim();
    const normRefB =
      typeof normalizeReferralDeptOption === 'function'
        ? normalizeReferralDeptOption(recB.referralDept, phaseStr)
        : String(recB.referralDept || '').trim();
    checkTextEqual('紹介先診療科', normRefA, normRefB);
  }

  // 4. 当院担当診療科
  checkTextEqual(
    '当院担当診療科',
    normalizeOurDeptForCompare(recA.ourDept),
    normalizeOurDeptForCompare(recB.ourDept)
  );

  let kind = 'exact_duplicate';
  if (differingFields.length > 0) {
    kind = 'same_day_other_dept';
  } else if (oneSideBlankFields.length > 0) {
    kind = 'duplicate_partial_blank';
  }

  return {
    kind: kind,
    differingFields: differingFields,
    oneSideBlankFields: oneSideBlankFields,
  };
}

/**
 * 年度別連携台帳を1シート1回のみ読み込み、患者ID索引と患者氏名索引の両方で高速検索できるキャッシュを生成する
 * （大量JSON展開・再照合・一括実行でシートI/Oを最小化し、片方の患者ID空欄ケースの見落としも防ぐ）
 *
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet=} ss
 * @param {Array<Object>=} facilityMasterList
 * @return {{
 *   resolveFacilityCached: function(string): Object,
 *   loadFiscalYear: function(number): Object,
 *   getCandidateRowsForVisitDate: function(string, string, string): Array<Object>,
 *   loadedSheetReads: number
 * }}
 */
function createLedgerLookupCache(ss, facilityMasterList) {
  const spreadsheet = ss || SpreadsheetApp.getActiveSpreadsheet();
  const masterList = facilityMasterList || loadFacilityMasterList(spreadsheet);
  const facilityResolveCache = new Map();
  const fyCache = new Map();
  let loadedSheetReads = 0;

  const resolveFacilityCached = (rawFacilityName) => {
    const key = String(rawFacilityName || '').trim();
    if (facilityResolveCache.has(key)) {
      return facilityResolveCache.get(key);
    }
    const resolved = resolveFacility(key, masterList);
    facilityResolveCache.set(key, resolved);
    return resolved;
  };

  const loadFiscalYear = (fy) => {
    const fiscalYear = Number(fy);
    if (fyCache.has(fiscalYear)) {
      return fyCache.get(fiscalYear);
    }

    const sheetName = getLedgerSheetName(fiscalYear);
    const sheet = spreadsheet ? spreadsheet.getSheetByName(sheetName) : null;
    const fyData = {
      fiscalYear: fiscalYear,
      sheetName: sheetName,
      exists: Boolean(sheet),
      rows: [],
      byPatientId: new Map(),
      byPatientName: new Map(),
      byKintoneId: new Map(),
    };

    if (!sheet) {
      fyCache.set(fiscalYear, fyData);
      return fyData;
    }

    const lastRow = sheet.getLastRow();
    const lastCol = typeof sheet.getLastColumn === 'function' ? sheet.getLastColumn() : SANTE_CONFIG.LEDGER_COLUMNS.HEADERS.length;
    if (lastRow < 2 || lastCol < 1) {
      fyCache.set(fiscalYear, fyData);
      return fyData;
    }

    const expectedCols = SANTE_CONFIG.LEDGER_COLUMNS.HEADERS.length;
    const readCols = Math.min(expectedCols, Math.max(1, lastCol));
    loadedSheetReads++;
    const values = sheet.getRange(2, 1, lastRow - 1, readCols).getValues();
    const idx = SANTE_CONFIG.LEDGER_COLUMNS.INDEX;

    for (let i = 0; i < values.length; i++) {
      const row = values[i];
      const ledgerFacilityName = String(row[idx.FACILITY_NAME] || '').trim();
      const ledgerResolved = resolveFacilityCached(ledgerFacilityName);
      const ledgerCoreFacility = normalizeFacilityName(
        ledgerResolved.matchType === 'partial'
          ? ledgerFacilityName
          : ledgerResolved.officialName || ledgerFacilityName
      );
      const ledgerLookupKey = String(row[idx.LOOKUP_KEY] || '').trim();
      const ledgerPatientId = String(row[idx.PATIENT_ID] || '').trim();
      const ledgerPatientName = String(row[idx.PATIENT_NAME] || '').trim();
      const normPatientId = normalizePatientIdForIndex(ledgerPatientId);
      const normPatientName = normalizeCompactString(ledgerPatientName);

      const entry = {
        kintoneRecordId: String(row[idx.KINTONE_RECORD_ID] || '').trim(),
        ledgerRowNumber: i + 2,
        ledgerSheetName: sheetName,
        fiscalYear: fiscalYear,
        visitDate: normalizeValidVisitDateYMD(row[idx.VISIT_DATE]) || formatDateYMD(row[idx.VISIT_DATE]),
        patientId: ledgerPatientId,
        patientName: ledgerPatientName,
        normPatientId: normPatientId,
        normPatientName: normPatientName,
        phase: String(row[idx.PHASE] || '').trim(),
        visitType: String(row[idx.VISIT_TYPE] || '').trim(),
        lookupKey: ledgerLookupKey,
        resolvedLookupKey: ledgerResolved.lookupKey || '',
        facilityName: ledgerFacilityName,
        coreFacility: ledgerCoreFacility,
        facilityDept: String(row[idx.FACILITY_DEPT] || '').trim(),
        facilityDoctor: String(row[idx.FACILITY_DOCTOR] || '').trim(),
        ourDept: String(row[idx.OUR_DEPT] || '').trim(),
        ourDoctor: String(row[idx.OUR_DOCTOR] || '').trim(),
        replyStatus: String(row[idx.REPLY_STATUS] || '').trim(),
        replyDate: normalizeValidVisitDateYMD(row[idx.REPLY_DATE]),
        referralDept:
          readCols > idx.REFERRAL_DEPT ? String(row[idx.REFERRAL_DEPT] || '').trim() : '',
      };

      fyData.rows.push(entry);

      // 患者ID索引・患者氏名索引の両方へ登録（片方ID空欄の組み合わせ見落としを防止）
      if (normPatientId) {
        if (!fyData.byPatientId.has(normPatientId)) {
          fyData.byPatientId.set(normPatientId, []);
        }
        fyData.byPatientId.get(normPatientId).push(entry);
      }
      if (normPatientName) {
        if (!fyData.byPatientName.has(normPatientName)) {
          fyData.byPatientName.set(normPatientName, []);
        }
        fyData.byPatientName.get(normPatientName).push(entry);
      }
      if (entry.kintoneRecordId) {
        fyData.byKintoneId.set(entry.kintoneRecordId, entry);
      }
    }

    fyCache.set(fiscalYear, fyData);
    return fyData;
  };

  const findByKintoneRecordId = (kintoneRecordId, hintVisitDate) => {
    const idKey = String(kintoneRecordId || '').trim();
    if (!idKey) return null;
    const fySet = new Set();
    if (hintVisitDate) {
      const hintFy = getFiscalYear(hintVisitDate);
      fySet.add(hintFy);
      fySet.add(hintFy - 1);
    }
    const currentFy = getFiscalYear(new Date());
    fySet.add(currentFy);
    fySet.add(currentFy - 1);

    for (const fy of fySet) {
      const fyData = loadFiscalYear(fy);
      if (fyData.exists && fyData.byKintoneId.has(idKey)) {
        return fyData.byKintoneId.get(idKey);
      }
    }
    return null;
  };

  const getCandidateRowsForVisitDate = (visitDate, inputPatientId, inputPatientName) => {
    const targetFy = getFiscalYear(visitDate);
    const fiscalYears = [targetFy, targetFy - 1];
    const normInputId = normalizePatientIdForIndex(inputPatientId);
    const normInputName = normalizeCompactString(inputPatientName);

    const seenKeys = new Set();
    const candidates = [];

    const collect = (list) => {
      if (!list || list.length === 0) return;
      for (let i = 0; i < list.length; i++) {
        const entry = list[i];
        const uniqueKey = `${entry.ledgerSheetName}:${entry.ledgerRowNumber}`;
        if (seenKeys.has(uniqueKey)) continue;
        seenKeys.add(uniqueKey);
        if (
          isLock1PatientMatched(
            inputPatientId,
            inputPatientName,
            entry.patientId,
            entry.patientName
          )
        ) {
          candidates.push(entry);
        }
      }
    };

    fiscalYears.forEach((fy) => {
      const fyData = loadFiscalYear(fy);
      if (!fyData.exists || fyData.rows.length === 0) return;
      if (normInputId) {
        collect(fyData.byPatientId.get(normInputId));
      }
      if (normInputName) {
        collect(fyData.byPatientName.get(normInputName));
      }
    });

    return candidates;
  };

  return {
    resolveFacilityCached: resolveFacilityCached,
    loadFiscalYear: loadFiscalYear,
    findByKintoneRecordId: findByKintoneRecordId,
    getCandidateRowsForVisitDate: getCandidateRowsForVisitDate,
    get loadedSheetReads() {
      return loadedSheetReads;
    },
  };
}

/**
 * キャッシュ済みの台帳エントリに対し、ロック2（施設特定）が一致するかを高速判定する
 * @param {{lookupKey: string, officialName: string}} inputFacility
 * @param {Object} ledgerEntry
 * @return {boolean}
 */
function isLock2FacilityMatchedCached(inputFacility, ledgerEntry) {
  const normInputKey = normalizeCompactString(inputFacility.lookupKey);
  const normLedgerKey = normalizeCompactString(ledgerEntry.lookupKey);
  if (normInputKey && normLedgerKey && normInputKey === normLedgerKey) {
    return true;
  }
  const normResolvedLedgerKey = normalizeCompactString(ledgerEntry.resolvedLookupKey);
  if (normInputKey && normResolvedLedgerKey && normInputKey === normResolvedLedgerKey) {
    return true;
  }
  const coreInput = normalizeFacilityName(inputFacility.officialName);
  const coreLedger = ledgerEntry.coreFacility || normalizeFacilityName(ledgerEntry.facilityName);
  if (!coreInput || !coreLedger) return false;
  return coreInput === coreLedger;
}

/**
 * 【要件A: 5重ロック自動照合】
 * 連携フェーズが「返書（経過・結果報告）」または「後方（逆紹介・送出）」のデータについて、
 * 入力受診日の年度＋前年度の台帳から5重ロック条件をすべて満たす未返書前方レコードを検索する。
 * - 該当候補がちょうど1件のときのみ自動一致（matched: true）を返す。
 * - 該当候補が2件以上ある場合は誤消込を防ぐため自動一致させず、
 *   unmatchedReason: 'multiple_candidates' と優先順ソート済み候補一覧（matchedCandidates）を返す。
 * - 完全一致0件の場合はロック1・4のみ一致した部分候補（candidate_mismatch）と前方不在（no_forward_record）を区別して返す。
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
 * @param {Object=} ledgerCache createLedgerLookupCache の戻り値（省略時は内部生成）
 * @return {{
 *   matched: boolean,
 *   kintoneRecordId: string,
 *   ledgerRowNumber: number,
 *   ledgerSheetName: string,
 *   visitDate: string,
 *   formattedTargetInfo: string,
 *   unmatchedReason: ''|'multiple_candidates'|'candidate_mismatch'|'no_forward_record',
 *   matchedCandidates: Array<{
 *     kintoneRecordId: string,
 *     ledgerRowNumber: number,
 *     ledgerSheetName: string,
 *     visitDate: string,
 *     facilityName: string,
 *     facilityDoctor: string,
 *     formattedTargetInfo: string
 *   }>,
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
function findFiveLockTarget(inputRecord, facilityMasterList, ss, ledgerCache) {
  const emptyResult = {
    matched: false,
    kintoneRecordId: '',
    ledgerRowNumber: 0,
    ledgerSheetName: '',
    visitDate: '',
    formattedTargetInfo: '',
    unmatchedReason: '',
    matchedCandidates: [],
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
  const cache = ledgerCache || createLedgerLookupCache(ss, masterList);
  const resolvedInputFacility = cache.resolveFacilityCached(inputRecord.facilityName);
  const inputFacilityObj = {
    lookupKey: inputRecord.lookupKey || resolvedInputFacility.lookupKey || '',
    officialName:
      resolvedInputFacility.matchType === 'partial'
        ? inputRecord.facilityName
        : resolvedInputFacility.officialName || inputRecord.facilityName,
  };

  const patientRows = cache.getCandidateRowsForVisitDate(
    validVisitDate,
    inputRecord.patientId,
    inputRecord.patientName
  );
  const matchedCandidates = [];
  const partialCandidates = [];

  for (let i = 0; i < patientRows.length; i++) {
    const entry = patientRows[i];

    // ロック4（未返書状態 ＆ 前方紹介レコード）
    if (!isLock4UnrepliedForward(entry.phase, entry.replyStatus, entry.replyDate)) {
      continue;
    }

    // ロック2（施設特定: lookupKey または normalizeFacilityName 完全一致）
    const lock2Matched = isLock2FacilityMatchedCached(inputFacilityObj, entry);

    // ロック3（医師名の「含む」部分一致・連名対応）
    const lock3Matched = isLock3DoctorMatched(inputRecord.facilityDoctor, entry.facilityDoctor);

    if (lock2Matched && lock3Matched) {
      matchedCandidates.push({
        kintoneRecordId: entry.kintoneRecordId,
        ledgerRowNumber: entry.ledgerRowNumber,
        ledgerSheetName: entry.ledgerSheetName,
        visitDate: entry.visitDate,
        facilityName: entry.facilityName,
        facilityDoctor: entry.facilityDoctor,
        formattedTargetInfo: formatTargetRecordInfo(
          entry.kintoneRecordId,
          entry.ledgerRowNumber,
          entry.visitDate
        ),
      });
    } else {
      partialCandidates.push({
        kintoneRecordId: entry.kintoneRecordId,
        ledgerRowNumber: entry.ledgerRowNumber,
        ledgerSheetName: entry.ledgerSheetName,
        visitDate: entry.visitDate,
        facilityName: entry.facilityName,
        facilityDoctor: entry.facilityDoctor,
        lock2Matched: lock2Matched,
        lock3Matched: lock3Matched,
      });
    }
  }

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

  // 優先順（返書日 >= 前方受診日優先 → 最新受診日優先）で候補を整列
  matchedCandidates.sort((a, b) => compareFiveLockCandidates(a, b, validVisitDate));

  // 候補が複数ある場合は自動消込を停止し、人による18行目ID指定を待つ
  if (matchedCandidates.length > 1) {
    return {
      ...emptyResult,
      unmatchedReason: 'multiple_candidates',
      matchedCandidates: matchedCandidates,
      partialCandidates: [],
    };
  }

  const best = matchedCandidates[0];
  return {
    matched: true,
    kintoneRecordId: best.kintoneRecordId,
    ledgerRowNumber: best.ledgerRowNumber,
    ledgerSheetName: best.ledgerSheetName,
    visitDate: best.visitDate,
    formattedTargetInfo: best.formattedTargetInfo,
    unmatchedReason: '',
    matchedCandidates: matchedCandidates,
    partialCandidates: [],
  };
}

/**
 * 返書について未返書の前方レコードが見つからない場合に、
 * 入力受診日の年度＋前年度の台帳から「作成・送付完了」または「返書不要（医師判断）」の前方レコードを検索する。
 *
 * 厳格な月次一括除外条件（canAutoExclude === true）:
 * 1. ロック1〜3に一致する既完了／返書不要の前方レコードがちょうど1件のみであること
 * 2. そのレコードの返書ステータスが「作成・送付完了」であること（「返書不要（医師判断）」は対象外）
 * 3. そのレコードの返書日が今回の返書日（validVisitDate）と完全に一致すること
 *
 * @param {Object} inputRecord
 * @param {Array<Object>=} facilityMasterList
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet=} ss
 * @param {Object=} ledgerCache
 * @return {{
 *   hasClosedMatches: boolean,
 *   canAutoExclude: boolean,
 *   matchedRecord: Object|null,
 *   closedMatches: Array<Object>,
 *   reviewReason: string
 * }}
 */
function findClosedForwardLedgerRecords(inputRecord, facilityMasterList, ss, ledgerCache) {
  const emptyResult = {
    hasClosedMatches: false,
    canAutoExclude: false,
    matchedRecord: null,
    closedMatches: [],
    reviewReason: '',
  };

  if (!inputRecord) return emptyResult;
  const validVisitDate = normalizeValidVisitDateYMD(inputRecord.visitDate);
  if (!validVisitDate) return emptyResult;

  const masterList = facilityMasterList || loadFacilityMasterList(ss);
  const cache = ledgerCache || createLedgerLookupCache(ss, masterList);
  const resolvedInputFacility = cache.resolveFacilityCached(inputRecord.facilityName);
  const inputFacilityObj = {
    lookupKey: inputRecord.lookupKey || resolvedInputFacility.lookupKey || '',
    officialName:
      resolvedInputFacility.matchType === 'partial'
        ? inputRecord.facilityName
        : resolvedInputFacility.officialName || inputRecord.facilityName,
  };

  const patientRows = cache.getCandidateRowsForVisitDate(
    validVisitDate,
    inputRecord.patientId,
    inputRecord.patientName
  );
  const closedMatches = [];

  for (let i = 0; i < patientRows.length; i++) {
    const entry = patientRows[i];
    const isForward =
      entry.phase === SANTE_CONFIG.PHASES.FORWARD || entry.phase.startsWith('前方');
    if (!isForward) continue;

    const isClosedStatus =
      entry.replyStatus === SANTE_CONFIG.REPLY_STATUS.COMPLETED ||
      entry.replyStatus === SANTE_CONFIG.REPLY_STATUS.NOT_REQUIRED ||
      Boolean(entry.replyDate);
    if (!isClosedStatus) continue;

    if (!isLock2FacilityMatchedCached(inputFacilityObj, entry)) continue;
    if (!isLock3DoctorMatched(inputRecord.facilityDoctor, entry.facilityDoctor)) continue;

    closedMatches.push({
      kintoneRecordId: entry.kintoneRecordId,
      ledgerRowNumber: entry.ledgerRowNumber,
      ledgerSheetName: entry.ledgerSheetName,
      visitDate: entry.visitDate,
      replyStatus: entry.replyStatus,
      replyDate: entry.replyDate,
      facilityName: entry.facilityName,
      facilityDoctor: entry.facilityDoctor,
    });
  }

  if (closedMatches.length === 0) {
    return emptyResult;
  }

  closedMatches.sort((a, b) => compareFiveLockCandidates(a, b, validVisitDate));

  if (closedMatches.length > 1) {
    return {
      hasClosedMatches: true,
      canAutoExclude: false,
      matchedRecord: null,
      closedMatches: closedMatches,
      reviewReason: '既消込／返書不要の前方候補が複数件あるため自動除外しません（2回目紹介の返書でないか確認してください）',
    };
  }

  const single = closedMatches[0];
  if (single.replyStatus === SANTE_CONFIG.REPLY_STATUS.NOT_REQUIRED) {
    return {
      hasClosedMatches: true,
      canAutoExclude: false,
      matchedRecord: null,
      closedMatches: closedMatches,
      reviewReason: '既存前方が「返書不要（医師判断）」のため自動除外しません（内容を確認してください）',
    };
  }

  if (
    single.replyStatus === SANTE_CONFIG.REPLY_STATUS.COMPLETED &&
    single.replyDate &&
    single.replyDate === validVisitDate
  ) {
    return {
      hasClosedMatches: true,
      canAutoExclude: true,
      matchedRecord: single,
      closedMatches: closedMatches,
      reviewReason: '',
    };
  }

  return {
    hasClosedMatches: true,
    canAutoExclude: false,
    matchedRecord: null,
    closedMatches: closedMatches,
    reviewReason: `既存前方の返書日（${single.replyDate || '空欄'}）が今回の返書日（${validVisitDate}）と一致しないため自動除外しません（2回目紹介の返書でないか確認してください）`,
  };
}

/**
 * 新規登録（前方・後方）の重複登録ガード（同日別科・片方空欄区別対応）:
 * 入力受診日の年度＋前年度の台帳に対し、患者ID索引・患者氏名索引の両方を用いて
 * 「患者（ID優先、空欄時は氏名） × 受診日 × 連携フェーズ × normalizeFacilityName(施設名)」
 * が一致する既存レコードを検索し、詳細項目（連携先診療科・連携先医師名・前方時紹介先診療科・当院担当診療科）
 * の比較結果（exact_duplicate / duplicate_partial_blank / same_day_other_dept）を返す。
 *
 * @param {{
 *   visitDate: string,
 *   patientId: string,
 *   patientName: string,
 *   phase: string,
 *   facilityName: string,
 *   facilityDept?: string,
 *   facilityDoctor?: string,
 *   ourDept?: string,
 *   referralDept?: string
 * }} record
 * @param {Array<Object>=} facilityMasterList
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet=} ss
 * @param {Object=} ledgerCache
 * @return {{
 *   isDuplicate: boolean,
 *   duplicateKind: 'none'|'exact_duplicate'|'duplicate_partial_blank'|'same_day_other_dept',
 *   kintoneRecordId: string,
 *   ledgerRowNumber: number,
 *   ledgerSheetName: string,
 *   differingFields: Array<string>,
 *   oneSideBlankFields: Array<string>
 * }}
 */
function findDuplicateLedgerRecord(record, facilityMasterList, ss, ledgerCache) {
  const emptyResult = {
    isDuplicate: false,
    duplicateKind: 'none',
    kintoneRecordId: '',
    ledgerRowNumber: 0,
    ledgerSheetName: '',
    differingFields: [],
    oneSideBlankFields: [],
  };

  if (!record) return emptyResult;

  const inputVisitDate = normalizeValidVisitDateYMD(record.visitDate);
  const inputPhase = String(record.phase || '').trim();
  if (!inputVisitDate || !inputPhase) {
    return emptyResult;
  }

  const masterList = facilityMasterList || loadFacilityMasterList(ss);
  const cache = ledgerCache || createLedgerLookupCache(ss, masterList);
  const resolvedInput = cache.resolveFacilityCached(record.facilityName);
  const inputCoreFacility = normalizeFacilityName(
    resolvedInput.matchType === 'partial'
      ? record.facilityName
      : resolvedInput.officialName || record.facilityName
  );
  if (!inputCoreFacility) {
    return emptyResult;
  }

  const patientRows = cache.getCandidateRowsForVisitDate(
    inputVisitDate,
    record.patientId,
    record.patientName
  );

  let exactMatch = null;
  let partialBlankMatch = null;
  let otherDeptMatch = null;

  for (let i = 0; i < patientRows.length; i++) {
    const entry = patientRows[i];
    if (entry.visitDate !== inputVisitDate) continue;
    if (entry.phase !== inputPhase) continue;
    if (!entry.coreFacility || entry.coreFacility !== inputCoreFacility) continue;

    const detail = compareDuplicateDetailFields(record, entry, inputPhase);
    const hit = {
      isDuplicate: true,
      duplicateKind: detail.kind,
      kintoneRecordId: entry.kintoneRecordId,
      ledgerRowNumber: entry.ledgerRowNumber,
      ledgerSheetName: entry.ledgerSheetName,
      differingFields: detail.differingFields,
      oneSideBlankFields: detail.oneSideBlankFields,
    };

    if (detail.kind === 'exact_duplicate') {
      exactMatch = hit;
      break;
    } else if (detail.kind === 'duplicate_partial_blank' && !partialBlankMatch) {
      partialBlankMatch = hit;
    } else if (detail.kind === 'same_day_other_dept' && !otherDeptMatch) {
      otherDeptMatch = hit;
    }
  }

  return exactMatch || partialBlankMatch || otherDeptMatch || emptyResult;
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

    ensureSheetMinColumns(sheet, SANTE_CONFIG.LEDGER_COLUMNS.HEADERS.length);
    if (typeof sheet.getMaxRows === 'function' && typeof sheet.insertRowsAfter === 'function') {
      const neededEndRow = startRow + rowValues.length - 1;
      const maxRows = sheet.getMaxRows();
      if (maxRows < neededEndRow && maxRows >= 1) {
        sheet.insertRowsAfter(maxRows, neededEndRow - maxRows);
      }
    }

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
  const extractVal = (v) => {
    if (v && typeof v === 'object' && Object.prototype.hasOwnProperty.call(v, 'value')) {
      return v.value !== null && v.value !== undefined ? String(v.value).trim() : '';
    }
    return v !== null && v !== undefined ? String(v).trim() : '';
  };
  const pick = (normalizedKey, kintoneFieldCode) => {
    if (!rawRec || typeof rawRec !== 'object') return '';
    if (normalizedKey && Object.prototype.hasOwnProperty.call(rawRec, normalizedKey)) {
      return extractVal(rawRec[normalizedKey]);
    }
    if (kintoneFieldCode && Object.prototype.hasOwnProperty.call(rawRec, kintoneFieldCode)) {
      return extractVal(rawRec[kintoneFieldCode]);
    }
    return '';
  };

  // kintone の数値システムID（$id）を最優先で取得し、アプリコード付きレコード番号（例: FAC-501）に依存しない
  const recordId =
    pick(null, '$id') ||
    pick('recordId', fc.RECORD_ID) ||
    pick(null, 'レコード番号');
  const parsedNum = /^\d+$/.test(recordId) ? Number(recordId) : 0;

  return {
    recordId: recordId,
    recordIdNum: parsedNum,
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
 * - ② 更新用キー空欄の手動仮登録行は末尾へ温存（kintone側に同一 normalizeFacilityName が存在する場合は別名に加え、kintone側が空の住所・FAXも引き継いで重複解消）
 * - ③ kintone 側の同一「更新用キー」重複時は $id が大きい方を採用（空キー／空施設名はスキップ）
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
 *     deletedCount: number,
 *     existingKeyedCount: number,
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
    deletedCount: 0,
    existingKeyedCount: 0,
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

  stats.existingKeyedCount = existingByKey.size;

  // ② kintone レコードの正規化・スキップ判定・同一更新用キー重複時は $id が大きい方を採用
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

  // kintone に存在せず消去される既存のキー付き施設数をカウント
  existingByKey.forEach((_, key) => {
    if (!kintoneByKey.has(key)) {
      stats.deletedCount++;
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

  // 空キー手動仮登録行のうち、kintone 側に同一 normalizeFacilityName(施設名) が存在する行は別名および住所・FAXを引き継いで重複解消
  const inheritedManualByKey = new Map();
  const preservedManualRows = [];

  manualBlankKeyRows.forEach((manualRow) => {
    const matchedKeys = manualRow.coreName ? kintoneCoreToKeys.get(manualRow.coreName) : null;
    if (matchedKeys && matchedKeys.length === 1) {
      const targetKey = matchedKeys[0];
      const prevInherited = inheritedManualByKey.get(targetKey) || {
        address: '',
        faxNumber: '',
        aliases: [],
      };
      if (!prevInherited.address && manualRow.address) {
        prevInherited.address = manualRow.address;
      }
      if (!prevInherited.faxNumber && manualRow.faxNumber) {
        prevInherited.faxNumber = manualRow.faxNumber;
      }
      prevInherited.aliases = mergeAliasListsDedup(prevInherited.aliases, manualRow.aliases);
      inheritedManualByKey.set(targetKey, prevInherited);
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
    const inheritedManual = inheritedManualByKey.get(key) || {
      address: '',
      faxNumber: '',
      aliases: [],
    };
    const inheritedAliases = inheritedManual.aliases;

    let finalAddress = kRec.address;
    let finalFax = kRec.faxNumber;
    let mergedAliases = [];

    if (existing) {
      stats.updatedCount++;
      finalAddress = kRec.address || existing.address || inheritedManual.address;
      finalFax = kRec.faxNumber || existing.faxNumber || inheritedManual.faxNumber;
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
      finalAddress = kRec.address || inheritedManual.address;
      finalFax = kRec.faxNumber || inheritedManual.faxNumber;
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
 * 施設マスター同期専用の安全な Slack 通知関数
 * - 既存の sendSlackNotification は変更せず、HTTP エラー時・例外時とも応答本文・エラーメッセージ・スタック・PHI を
 *   ログにも Slack にも一切出力しない。
 * - 件数と状態のみを送る前提で呼び出すこと。
 *
 * @param {string} title
 * @param {string} message
 * @param {'INFO'|'SUCCESS'|'WARNING'|'ERROR'} level
 * @param {Object=} extraFields
 * @return {boolean}
 */
function sendFacilityMasterSyncSlackSafe(title, message, level, extraFields) {
  let slackWebhookUrl = '';
  try {
    const cfg = getSecretConfig();
    slackWebhookUrl = cfg && cfg.slackWebhookUrl ? String(cfg.slackWebhookUrl).trim() : '';
  } catch (_) {
    Logger.log('[施設マスター同期Slack通知スキップ] 設定読取エラー');
    return false;
  }

  if (!slackWebhookUrl) {
    Logger.log(
      `[施設マスター同期Slack通知スキップ(URL未設定)] [${level || 'INFO'}] ${title} (length: ${String(message || '').length})`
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
      // 応答本文は絶対にログへ出力しない
      Logger.log(`[施設マスター同期Slack通知エラー] HTTP ${code}`);
      return false;
    }
    return true;
  } catch (err) {
    const errName = err && err.name ? String(err.name) : 'Error';
    Logger.log(`[施設マスター同期Slack通知例外] ${errName}`);
    return false;
  }
}

/**
 * kintone 施設マスター（App ID: 175）から全件取得し、スプレッドシートの `施設マスター` タブを安全に同期する
 * - 処理冒頭で LockService.getScriptLock().tryLock(10000) を取得し、finally で必ず解放する（同時実行防止）
 * - kintone 由来有効件数0件・取得件数急減（既存キー付き10件以上かつkintone有効件数が半分未満）・API エラー時は既存シートを一切書き換えず中断
 * - 定期トリガー実行時でも SpreadsheetApp.getUi() を呼ばず安全に完走し、異常時は件数・状態のみ Slack 通知（施設名・PHI・スタック非出力）
 * - 手動実行時（options.isManual === true）は toast で統計サマリーまたは中断理由を表示
 *
 * @param {{isManual?: boolean, ss?: GoogleAppsScript.Spreadsheet.Spreadsheet}=} options
 * @return {{
 *   synced: boolean,
 *   reason?: string,
 *   totalCount: number,
 *   addedCount: number,
 *   updatedCount: number,
 *   deletedCount: number,
 *   existingKeyedCount: number,
 *   renamedCount: number,
 *   archivedOldNameCount: number,
 *   duplicateMergedCount: number,
 *   preservedBlankKeyCount: number,
 *   skippedKintoneCount: number
 * }}
 */
function syncFacilityMasterFromKintone(options) {
  const opts = options || {};
  const isManual = Boolean(opts.isManual);
  const emptyStats = {
    totalCount: 0,
    addedCount: 0,
    updatedCount: 0,
    deletedCount: 0,
    existingKeyedCount: 0,
    renamedCount: 0,
    archivedOldNameCount: 0,
    duplicateMergedCount: 0,
    preservedBlankKeyCount: 0,
    skippedKintoneCount: 0,
  };

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) {
    Logger.log(
      `[施設マスター同期中断] 他の処理が実行中（ロック取得不可）のため、同期を中断しました（mode: ${isManual ? 'manual' : 'scheduled'}）。`
    );
    if (isManual) {
      const manualSs = opts.ss || SpreadsheetApp.getActiveSpreadsheet();
      if (manualSs) {
        manualSs.toast(
          '現在別の処理が実行中のため、施設マスター同期を中断しました。しばらく待ってから再実行してください。',
          '⏳ 施設マスター同期中断',
          8
        );
      }
    }
    return {
      synced: false,
      reason: 'LOCK_BUSY',
      ...emptyStats,
    };
  }

  let ss = null;
  let masterAppId = SANTE_CONFIG.KINTONE.DEFAULT_MASTER_APP_ID;

  try {
    ss = opts.ss || SpreadsheetApp.getActiveSpreadsheet();
    const secret = getSecretConfig();
    masterAppId = secret.kintoneMasterAppId || SANTE_CONFIG.KINTONE.DEFAULT_MASTER_APP_ID;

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
        ...emptyStats,
      };
    }

    let sheet = ss.getSheetByName(SANTE_CONFIG.SHEETS.FACILITY_MASTER);
    const headers = SANTE_CONFIG.FACILITY_MASTER_COLUMNS.HEADERS;
    const prevLastRow = sheet ? sheet.getLastRow() : 0;
    const prevLastCol = sheet ? sheet.getLastColumn() : 0;
    const readCols = Math.max(prevLastCol, headers.length);
    const existingRows =
      sheet && prevLastRow >= 2 ? sheet.getRange(2, 1, prevLastRow - 1, readCols).getValues() : [];

    const mergeResult = mergeFacilityMasterRows(existingRows, kintoneRecords);
    const outputRows = mergeResult.rows;
    const stats = mergeResult.stats;
    const validKintoneCount = stats.addedCount + stats.updatedCount;

    if (validKintoneCount === 0) {
      Logger.log(
        `[施設マスター同期中断] kintone由来の有効な施設レコードが0件（スキップ: ${stats.skippedKintoneCount}件 / 空キー手動行: ${stats.preservedBlankKeyCount}件）のため、既存シートを変更せず中断しました。`
      );
      if (isManual && ss) {
        ss.toast(
          'kintone 由来の有効な施設マスターレコードが 0件 のため、既存データの保護を優先し同期を中断しました。',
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

    const MIN_EXISTING_FOR_DROP_GUARD = 10;
    if (
      stats.existingKeyedCount >= MIN_EXISTING_FOR_DROP_GUARD &&
      validKintoneCount * 2 < stats.existingKeyedCount
    ) {
      Logger.log(
        `[施設マスター同期中断] 取得件数が急減したため既存シートを変更せず中断しました（既存キー付き: ${stats.existingKeyedCount}件 / kintone有効: ${validKintoneCount}件 / 削除見込: ${stats.deletedCount}件 / mode: ${isManual ? 'manual' : 'scheduled'}）。`
      );
      sendFacilityMasterSyncSlackSafe(
        '施設マスター同期安全中断（取得件数急減）',
        'kintone から取得した有効施設件数が既存キー付き件数の半分未満となったため、既存シートを変更せず同期を中断しました。',
        'WARNING',
        {
          status: 'ABORTED_SUDDEN_DROP',
          mode: isManual ? 'manual' : 'scheduled',
          masterAppId: String(masterAppId),
          existingKeyedCount: String(stats.existingKeyedCount),
          kintoneValidCount: String(validKintoneCount),
          wouldDeleteCount: String(stats.deletedCount),
        }
      );
      if (isManual && ss) {
        ss.toast(
          `kintone の有効施設件数が急減（既存: ${stats.existingKeyedCount}件 → 取得: ${validKintoneCount}件）したため、既存データの保護を優先し同期を中断しました。`,
          '⚠️ 施設マスター同期中断',
          10
        );
      }
      return {
        synced: false,
        reason: 'SUDDEN_DROP_GUARD',
        ...stats,
      };
    }

    if (!sheet) {
      sheet = ss.insertSheet(SANTE_CONFIG.SHEETS.FACILITY_MASTER);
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

    const summaryText = `総件数: ${stats.totalCount}件（新規: ${stats.addedCount} / 更新: ${stats.updatedCount} / 削除: ${stats.deletedCount} / 改称・旧称退避: ${stats.renamedCount}(${stats.archivedOldNameCount}) / 重複統合: ${stats.duplicateMergedCount} / 空キー温存: ${stats.preservedBlankKeyCount}）`;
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
  } finally {
    lock.releaseLock();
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
