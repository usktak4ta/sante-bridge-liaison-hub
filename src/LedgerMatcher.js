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
 * 年度別台帳シートにヘッダー装飾（#0F4C5C）、行列スクロール固定（1行目・5列目E列まで）、
 * およびN列（返書ステータス）の条件付き書式ルールを適用する
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 */
function applyLedgerSheetFormatting(sheet) {
  if (!sheet) return;

  const headers = SANTE_CONFIG.LEDGER_COLUMNS.HEADERS;
  const headerRange = sheet.getRange(1, 1, 1, headers.length);

  // ヘッダーが未設定の場合は見出し文字列をセット
  const firstCellVal = String(sheet.getRange(1, 1).getValue() || '').trim();
  if (!firstCellVal) {
    headerRange.setValues([headers]);
  }

  // 既存の18列台帳に対しても、S1（19列目）が空欄なら「紹介先診療科」ヘッダーを非破壊補完する
  const referralDeptCol = SANTE_CONFIG.LEDGER_COLUMNS.COL_NUM.REFERRAL_DEPT; // 19 (S列)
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

  // S列（紹介先診療科: 19列目）への7択プルダウン入力規則設定（既存 A〜R列のデータには一切触らない）
  const faxStatusCol = SANTE_CONFIG.LEDGER_COLUMNS.COL_NUM.FAX_STATUS; // 17 (Q列)
  const replyStatusCol = SANTE_CONFIG.LEDGER_COLUMNS.COL_NUM.REPLY_STATUS; // 14 (N列)
  const maxRows = Math.max(sheet.getMaxRows(), 500);
  const referralDeptRange = sheet.getRange(2, referralDeptCol, maxRows - 1, 1);
  const referralDeptValidation = SpreadsheetApp.newDataValidation()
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
  referralDeptRange.setDataValidation(referralDeptValidation);

  // Q列（FAX送信状況: 17列目）へのプルダウン入力規則・条件付き書式設定
  const faxStatusRange = sheet.getRange(2, faxStatusCol, maxRows - 1, 1);

  const faxStatusValidation = SpreadsheetApp.newDataValidation()
    .requireValueInList(
      [
        SANTE_CONFIG.FAX_STATUS.UNSENT,
        SANTE_CONFIG.FAX_STATUS.SENT,
        SANTE_CONFIG.FAX_STATUS.NOT_REQUIRED,
      ],
      true
    )
    .setAllowInvalid(true)
    .build();
  faxStatusRange.setDataValidation(faxStatusValidation);

  const unsentFaxRule = SpreadsheetApp.newConditionalFormatRule()
    .whenTextEqualTo(SANTE_CONFIG.FAX_STATUS.UNSENT)
    .setBackground('#FFF2CC')
    .setRanges([faxStatusRange])
    .build();

  // N列（返書ステータス: 14列目）へのプルダウン入力規則・条件付き書式設定
  const statusRange = sheet.getRange(2, replyStatusCol, maxRows - 1, 1);

  const replyStatusValidation = SpreadsheetApp.newDataValidation()
    .requireValueInList(
      [
        SANTE_CONFIG.REPLY_STATUS.UNCREATED,
        SANTE_CONFIG.REPLY_STATUS.COMPLETED,
        SANTE_CONFIG.REPLY_STATUS.NOT_REQUIRED,
        SANTE_CONFIG.REPLY_STATUS.NOT_APPLICABLE,
      ],
      true
    )
    .setAllowInvalid(true)
    .build();
  statusRange.setDataValidation(replyStatusValidation);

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
  const maxRows = Math.max(sheet.getMaxRows(), sheet.getLastRow(), 500);
  const keyRange = sheet.getRange(2, keyCol, maxRows - 1, 1);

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
 * `📋 未返書・FAX未送信一覧` ダッシュボードタブを作成・更新する
 * 現在年度の連携台帳（`getLedgerSheetName()`）を参照するリアルタイム数式（COUNTIFS / FILTER / SORT）で構成し、
 * 左ブロック（A〜L: 未返書一覧）と右ブロック（N〜T: 第一報FAX未送信一覧）を横並び配置（M列スペーサー）にすることで
 * 動的配列の `#REF!` 衝突を構造的に防止する
 *
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet=} ss
 * @return {GoogleAppsScript.Spreadsheet.Sheet}
 */
function setupUnrepliedDashboardSheet(ss) {
  const spreadsheet = ss || SpreadsheetApp.getActiveSpreadsheet();
  const dashboardName =
    (SANTE_CONFIG.SHEETS && SANTE_CONFIG.SHEETS.UNREPLIED_DASHBOARD) ||
    '📋 未返書・FAX未送信一覧';
  const ledgerSheetName = getLedgerSheetName();
  const L = `'${ledgerSheetName.replace(/'/g, "''")}'`;

  let sheet = spreadsheet.getSheetByName(dashboardName);
  if (!sheet) {
    sheet = spreadsheet.insertSheet(dashboardName);
  } else if (sheet.clear) {
    sheet.clear();
  }

  // 1行目: タイトルバー＋案内
  const titleRange = sheet.getRange(1, 1, 1, 10); // A1:J1
  titleRange
    .setValue('📋 未返書・第一報FAX未送信 一覧ダッシュボード')
    .setBackground('#0F4C5C')
    .setFontColor('#FFFFFF')
    .setFontWeight('bold')
    .setFontSize(13);
  if (titleRange.merge) titleRange.merge();

  const noteRange = sheet.getRange(1, 11, 1, 10); // K1:T1
  noteRange
    .setValue(`※自動集計シートです。ステータス変更は「${ledgerSheetName}」タブで行ってください`)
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

  const kpiItems = [
    {
      row: 5,
      label: '⏳ 未返書 合計件数',
      formula:
        `=COUNTIFS(${L}!$F$2:$F,"${forwardStr}",${L}!$N$2:$N,"${uncreatedStr}")` +
        `+COUNTIFS(${L}!$F$2:$F,"${forwardStr}",${L}!$N$2:$N,"",${L}!$O$2:$O,"")`,
      bg: '#F8F9FA',
    },
    {
      row: 6,
      label: '🚨 うち 外来・検査（要優先）',
      formula:
        `=COUNTIFS(${L}!$F$2:$F,"${forwardStr}",${L}!$G$2:$G,"<>${inpatientStr}",${L}!$N$2:$N,"${uncreatedStr}")` +
        `+COUNTIFS(${L}!$F$2:$F,"${forwardStr}",${L}!$G$2:$G,"<>${inpatientStr}",${L}!$N$2:$N,"",${L}!$O$2:$O,"")`,
      bg: '#FEF7E0',
    },
    {
      row: 7,
      label: '🏥 うち 入院（経過フォロー）',
      formula:
        `=COUNTIFS(${L}!$F$2:$F,"${forwardStr}",${L}!$G$2:$G,"${inpatientStr}",${L}!$N$2:$N,"${uncreatedStr}")` +
        `+COUNTIFS(${L}!$F$2:$F,"${forwardStr}",${L}!$G$2:$G,"${inpatientStr}",${L}!$N$2:$N,"",${L}!$O$2:$O,"")`,
      bg: '#E8F0FE',
    },
    {
      row: 8,
      label: '📠 第一報FAX 未送信件数',
      formula: `=COUNTIFS(${L}!$Q$2:$Q,"${unsentFaxStr}")`,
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

  const refLabelRange = sheet.getRange(9, 1, 1, 2);
  refLabelRange.setValue('📚 参照台帳').setBackground('#F1F3F4').setFontWeight('bold');
  if (refLabelRange.merge) refLabelRange.merge();
  const refValRange = sheet.getRange(9, 3, 1, 2);
  refValRange.setValue(ledgerSheetName).setBackground('#F1F3F4').setHorizontalAlignment('right');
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
        `=COUNTIFS(${L}!$F$2:$F,"${forwardStr}",${L}!$M$2:$M,$F${r},${L}!$G$2:$G,"<>${inpatientStr}",${L}!$N$2:$N,"${uncreatedStr}")` +
          `+COUNTIFS(${L}!$F$2:$F,"${forwardStr}",${L}!$M$2:$M,$F${r},${L}!$G$2:$G,"<>${inpatientStr}",${L}!$N$2:$N,"",${L}!$O$2:$O,"")`
      );
    sheet
      .getRange(r, 8)
      .setFormula(
        `=COUNTIFS(${L}!$F$2:$F,"${forwardStr}",${L}!$M$2:$M,$F${r},${L}!$G$2:$G,"${inpatientStr}",${L}!$N$2:$N,"${uncreatedStr}")` +
          `+COUNTIFS(${L}!$F$2:$F,"${forwardStr}",${L}!$M$2:$M,$F${r},${L}!$G$2:$G,"${inpatientStr}",${L}!$N$2:$N,"",${L}!$O$2:$O,"")`
      );
    sheet.getRange(r, 9).setFormula(`=G${r}+H${r}`).setFontWeight('bold');
  });

  // 未割当（空欄）行（13名時は17行目）
  const unassignedRow = docStartRow + doctors.length;
  sheet.getRange(unassignedRow, 6).setValue('未割当（空欄）');
  sheet
    .getRange(unassignedRow, 7)
    .setFormula(
      `=COUNTIFS(${L}!$F$2:$F,"${forwardStr}",${L}!$M$2:$M,"",${L}!$G$2:$G,"<>${inpatientStr}",${L}!$N$2:$N,"${uncreatedStr}")` +
        `+COUNTIFS(${L}!$F$2:$F,"${forwardStr}",${L}!$M$2:$M,"",${L}!$G$2:$G,"<>${inpatientStr}",${L}!$N$2:$N,"",${L}!$O$2:$O,"")`
    );
  sheet
    .getRange(unassignedRow, 8)
    .setFormula(
      `=COUNTIFS(${L}!$F$2:$F,"${forwardStr}",${L}!$M$2:$M,"",${L}!$G$2:$G,"${inpatientStr}",${L}!$N$2:$N,"${uncreatedStr}")` +
        `+COUNTIFS(${L}!$F$2:$F,"${forwardStr}",${L}!$M$2:$M,"",${L}!$G$2:$G,"${inpatientStr}",${L}!$N$2:$N,"",${L}!$O$2:$O,"")`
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
  const listSectionTitleRow = upperSectionEndRow + 3; // 余白2行（upperSectionEndRow+1, +2）を挟んで配置（13名時は21行目）
  const listHeaderRow = listSectionTitleRow + 1;      // 13名時は22行目
  const listDataStartRow = listHeaderRow + 1;         // 13名時は23行目

  // 左ブロック（A〜L列）: 🚨 未返書一覧（外来・検査優先・受診日昇順）
  const leftSectionHeader = sheet.getRange(listSectionTitleRow, 1, 1, 12);
  leftSectionHeader
    .setValue('🚨 未返書一覧（外来・検査優先・受診日昇順）')
    .setBackground('#7F2B2B')
    .setFontColor('#FFFFFF')
    .setFontWeight('bold');
  if (leftSectionHeader.merge) leftSectionHeader.merge();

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
  ];
  sheet
    .getRange(listHeaderRow, 1, 1, unrepliedHeaders.length)
    .setValues([unrepliedHeaders])
    .setBackground('#0F4C5C')
    .setFontColor('#FFFFFF')
    .setFontWeight('bold')
    .setHorizontalAlignment('center');

  const unrepliedListFormula =
    `=IFERROR(CHOOSECOLS(SORT(FILTER({` +
    `ARRAYFORMULA(IF(${L}!G2:G="${inpatientStr}",2,1)),` +
    `ARRAYFORMULA(IF(${L}!G2:G="${inpatientStr}","🏥 入院","🚨 外来・検査")),` +
    `ARRAYFORMULA(IF(${L}!C2:C="","",IFERROR(INT(TODAY()-VALUE(${L}!C2:C)),""))),` +
    `${L}!C2:C,${L}!G2:G,${L}!D2:D,${L}!E2:E,${L}!I2:I,${L}!K2:K,${L}!L2:L,${L}!M2:M,${L}!R2:R,${L}!A2:A` +
    `},(${L}!F2:F="${forwardStr}")*((${L}!N2:N="${uncreatedStr}")+((${L}!N2:N="")*(${L}!O2:O="")))),` +
    `1,TRUE,4,TRUE),2,3,4,5,6,7,8,9,10,11,12,13),` +
    `"🎉 現在、未返書はありません")`;
  sheet.getRange(listDataStartRow, 1).setFormula(unrepliedListFormula);

  // 右ブロック（N〜T列、M列スペーサー）: 📠 第一報FAX未送信一覧（受診日昇順）
  const rightSectionHeader = sheet.getRange(listSectionTitleRow, 14, 1, 7);
  rightSectionHeader
    .setValue('📠 第一報FAX未送信一覧（受診日昇順）')
    .setBackground('#7F6000')
    .setFontColor('#FFFFFF')
    .setFontWeight('bold');
  if (rightSectionHeader.merge) rightSectionHeader.merge();

  const unsentFaxHeaders = [
    '受診日',
    '形態',
    '患者ID',
    '患者氏名',
    '連携先施設名',
    '担当医師',
    '第一報URL',
  ];
  sheet
    .getRange(listHeaderRow, 14, 1, unsentFaxHeaders.length)
    .setValues([unsentFaxHeaders])
    .setBackground('#0F4C5C')
    .setFontColor('#FFFFFF')
    .setFontWeight('bold')
    .setHorizontalAlignment('center');

  const unsentFaxListFormula =
    `=IFNA(SORT(FILTER({` +
    `${L}!C2:C,${L}!G2:G,${L}!D2:D,${L}!E2:E,${L}!I2:I,${L}!M2:M,${L}!P2:P` +
    `},${L}!Q2:Q="${unsentFaxStr}"),1,TRUE),"✅ 未送信の第一報FAXはありません")`;
  sheet.getRange(listDataStartRow, 14).setFormula(unsentFaxListFormula);

  // 条件付き書式（A<listDataStartRow>:L）: 外来・検査 14日以上=薄赤 / 外来・検査=薄黄 / 入院=薄青
  const maxRows = Math.max(sheet.getMaxRows(), 500);
  const unrepliedListRange = sheet.getRange(listDataStartRow, 1, maxRows - listHeaderRow, 12);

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

  sheet.setColumnWidth(13, 24); // M列スペーサー
  sheet.setFrozenRows(1);

  if (!ss && spreadsheet) {
    spreadsheet.toast(
      `「${dashboardName}」を ${ledgerSheetName} 参照で作成・更新しました。`,
      '📋 ダッシュボード更新完了',
      6
    );
  }

  return sheet;
}
