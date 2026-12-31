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
        'kintone API通信中にネットワークエラーが発生しました（送信結果未確認のため自動再送しません）',
        errorMeta,
        { includeStack: false }
      );
      const uncertainErr = new Error(
        `${errorContextTitle} 通信中にネットワークエラーが発生しました（送信結果未確認）`
      );
      uncertainErr.isUncertainResult = true;
      uncertainErr.kintoneOperation = method;
      throw uncertainErr;
    }

    const statusCode = response.getResponseCode();
    const responseText = response.getContentText();

    if (statusCode >= 200 && statusCode < 300) {
      try {
        return JSON.parse(responseText);
      } catch (_) {
        notifySlackError(
          `${errorContextTitle} レスポンス解析失敗 (HTTP ${statusCode})`,
          `HTTP ${statusCode} 応答のJSON解析に失敗しました（送信結果未確認のため自動再送しません）`,
          errorMeta,
          { includeStack: false }
        );
        const parseErr = new Error(
          `${errorContextTitle} レスポンス解析に失敗しました（送信結果未確認）`
        );
        parseErr.isUncertainResult = true;
        parseErr.httpStatus = statusCode;
        parseErr.kintoneOperation = method;
        throw parseErr;
      }
    }

    // 5xx系サーバーエラー／タイムアウト等は kintone 側で登録完了済みの可能性があるため自動再送しない
    const isServerUncertain = statusCode >= 500;

    // エラー発生時: 4xx系かつ未定義フィールドによるエラーのみ該当フィールドを除外してリトライ
    const newlyDetectedFields = isServerUncertain
      ? []
      : extractMissingFieldCodesFromError(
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
    const apiErr = new Error(`${errorContextTitle} APIエラー (HTTP ${statusCode}, code: ${errorCode})`);
    apiErr.httpStatus = statusCode;
    apiErr.errorCode = errorCode;
    apiErr.kintoneOperation = method;
    if (isServerUncertain) {
      apiErr.isUncertainResult = true;
    }
    throw apiErr;
  }

  throw new Error(`${errorContextTitle}: Auto-Recoveryのリトライ上限(${maxRetries}回)を超過しました。`);
}

/**
 * 【要件B-2】kintone アプリB（ID: 195）へ複数レコードを一括POST（新規登録）する
 * 100件を超える場合も自動でチャンク分割して送信し、未定義フィールドがあれば自動除外リトライした上で
 * 発番された全レコードID配列を返す。
 * options.shouldStartNextChunk によりチャンク境界（例: 270秒）での安全中断にも対応する。
 *
 * @param {Array<Object>} recordsData 登録対象のレコードオブジェクト配列
 * @param {{
 *   onChunkSuccess?: function(Array<Object>, Array<string>, number): void,
 *   shouldStartNextChunk?: function(number, number): boolean,
 *   chunkSize?: number
 * }=} options チャンク成功時コールバック・次チャンク開始可否判定
 * @return {{
 *   ids: Array<string>,
 *   revisions: Array<string>,
 *   excludedFields: Array<string>,
 *   interrupted: boolean,
 *   processedCount: number,
 *   remainingCount: number
 * }}
 */
function postRecordsToKintoneBatch(recordsData, options) {
  if (!recordsData || recordsData.length === 0) {
    return {
      ids: [],
      revisions: [],
      excludedFields: [],
      interrupted: false,
      processedCount: 0,
      remainingCount: 0,
    };
  }

  const ctx = getKintoneRequestContext();
  const requestedChunkSize = options && Number(options.chunkSize);
  const batchLimit =
    requestedChunkSize > 0
      ? Math.min(requestedChunkSize, SANTE_CONFIG.KINTONE.BATCH_LIMIT)
      : SANTE_CONFIG.KINTONE.BATCH_LIMIT;
  const allIds = [];
  const allRevisions = [];
  const sharedExcludedFields = new Set();
  const onChunkSuccess =
    options && typeof options.onChunkSuccess === 'function' ? options.onChunkSuccess : null;
  const shouldStartNextChunk =
    options && typeof options.shouldStartNextChunk === 'function'
      ? options.shouldStartNextChunk
      : null;

  let interrupted = false;
  let processedCount = 0;

  for (let offset = 0; offset < recordsData.length; offset += batchLimit) {
    if (shouldStartNextChunk && !shouldStartNextChunk(offset, allIds.length)) {
      interrupted = true;
      break;
    }

    const chunk = recordsData.slice(offset, offset + batchLimit);

    let parsed;
    try {
      parsed = sendKintoneRequestWithAutoRecovery(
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
    } catch (err) {
      if (err && typeof err === 'object') {
        err.failedChunk = chunk;
        err.failedOffset = offset;
        err.processedCount = processedCount;
        err.processedIds = allIds.slice();
      }
      throw err;
    }

    const chunkIds = Array.isArray(parsed.ids) ? parsed.ids.map((id) => String(id)) : [];
    chunkIds.forEach((id) => allIds.push(id));
    if (Array.isArray(parsed.revisions)) {
      parsed.revisions.forEach((rev) => allRevisions.push(String(rev)));
    }
    processedCount += chunk.length;
    if (onChunkSuccess) {
      onChunkSuccess(chunk, chunkIds, offset);
    }
  }

  return {
    ids: allIds,
    revisions: allRevisions,
    excludedFields: Array.from(sharedExcludedFields),
    interrupted: interrupted,
    processedCount: processedCount,
    remainingCount: Math.max(0, recordsData.length - processedCount),
  };
}

/**
 * 【要件B-3】kintone アプリB（ID: 195）の既存レコードに対して「返書日」および「返書ステータス」を一括PUT更新する
 * アプリB側に「返書ステータス」フィールドが存在しない場合も Auto-Recovery により「返書日」のみで安全に更新を完遂する。
 * options.onChunkSuccess / options.shouldStartNextChunk によりチャンク単位での台帳同期・270秒境界中断にも対応する。
 *
 * @param {Array<{
 *   kintoneRecordId: string,
 *   replyDate: string,
 *   replyStatus?: string
 * }>} putTargets
 * @param {{
 *   onChunkSuccess?: function(Array<Object>, Array<string>, number): void,
 *   shouldStartNextChunk?: function(number, number): boolean,
 *   chunkSize?: number
 * }=} options
 * @return {{
 *   updatedIds: Array<string>,
 *   excludedFields: Array<string>,
 *   interrupted: boolean,
 *   processedCount: number,
 *   remainingCount: number
 * }}
 */
function putReplyDatesToKintoneBatch(putTargets, options) {
  if (!putTargets || putTargets.length === 0) {
    return {
      updatedIds: [],
      excludedFields: [],
      interrupted: false,
      processedCount: 0,
      remainingCount: 0,
    };
  }

  const ctx = getKintoneRequestContext();
  const fc = SANTE_CONFIG.KINTONE.FIELD_CODES;
  const requestedChunkSize = options && Number(options.chunkSize);
  const batchLimit =
    requestedChunkSize > 0
      ? Math.min(requestedChunkSize, SANTE_CONFIG.KINTONE.BATCH_LIMIT)
      : SANTE_CONFIG.KINTONE.BATCH_LIMIT;
  const onChunkSuccess =
    options && typeof options.onChunkSuccess === 'function' ? options.onChunkSuccess : null;
  const shouldStartNextChunk =
    options && typeof options.shouldStartNextChunk === 'function'
      ? options.shouldStartNextChunk
      : null;

  // 同一バッチ内で同じ kintoneRecordId が重複すると kintone PUT API がエラーになるため重複排除
  const dedupMap = new Map();
  putTargets.forEach((t) => {
    const idStr = String(t.kintoneRecordId || '').trim();
    if (!idStr) return;
    dedupMap.set(idStr, {
      ...t,
      kintoneRecordId: idStr,
      replyDate: formatDateYMD(t.replyDate) || formatDateYMD(new Date()),
      replyStatus: t.replyStatus || SANTE_CONFIG.REPLY_STATUS.COMPLETED,
    });
  });

  const uniqueTargets = Array.from(dedupMap.values());
  if (uniqueTargets.length === 0) {
    return {
      updatedIds: [],
      excludedFields: [],
      interrupted: false,
      processedCount: 0,
      remainingCount: 0,
    };
  }

  const updatedIds = [];
  const sharedExcludedFields = new Set();
  let interrupted = false;
  let processedCount = 0;

  for (let offset = 0; offset < uniqueTargets.length; offset += batchLimit) {
    if (shouldStartNextChunk && !shouldStartNextChunk(offset, updatedIds.length)) {
      interrupted = true;
      break;
    }

    const chunk = uniqueTargets.slice(offset, offset + batchLimit);

    let parsed;
    try {
      parsed = sendKintoneRequestWithAutoRecovery(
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
    } catch (err) {
      if (err && typeof err === 'object') {
        err.failedChunk = chunk;
        err.failedOffset = offset;
        err.processedCount = processedCount;
        err.updatedIds = updatedIds.slice();
      }
      throw err;
    }

    const chunkUpdatedIds = [];
    if (Array.isArray(parsed.records)) {
      parsed.records.forEach((r) => {
        const idStr = String(r.id);
        updatedIds.push(idStr);
        chunkUpdatedIds.push(idStr);
      });
    } else {
      chunk.forEach((c) => {
        updatedIds.push(c.kintoneRecordId);
        chunkUpdatedIds.push(c.kintoneRecordId);
      });
    }

    processedCount += chunk.length;
    if (onChunkSuccess) {
      onChunkSuccess(chunk, chunkUpdatedIds, offset);
    }
  }

  return {
    updatedIds,
    excludedFields: Array.from(sharedExcludedFields),
    interrupted: interrupted,
    processedCount: processedCount,
    remainingCount: Math.max(0, uniqueTargets.length - processedCount),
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
 * kintone 施設マスター（App ID: 175）から全件レコードを $id シーク方式でページネーション取得する
 * - 認証には `KINTONE_API_TOKEN_MASTER` を使用
 * - `$id > <lastId> order by $id asc limit 500` でアプリコード有無に依存せず1,000件超にも対応
 * - `fields` クエリパラメータで必要5項目（$id・更新用キー・施設名・住所・FAX番号）のみ取得して通信量と項目差異リスクを削減
 * - HTTPエラー時はレスポンス本文・トークンを一切漏らさず HTTPステータスとエラーコードのみで例外送出
 *
 * @return {Array<{
 *   recordId: string,
 *   lookupKey: string,
 *   officialName: string,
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
        extractKintoneFieldValue(rawRec, '$id') ||
        extractKintoneFieldValue(rawRec, fc.RECORD_ID) ||
        extractKintoneFieldValue(rawRec, 'レコード番号');
      const numericId = /^\d+$/.test(recIdStr) ? Number(recIdStr) : NaN;
      if (!isNaN(numericId) && numericId > maxIdInPage) {
        maxIdInPage = numericId;
      }

      allRecords.push({
        recordId: recIdStr,
        lookupKey: extractKintoneFieldValue(rawRec, fc.LOOKUP_KEY),
        officialName: extractKintoneFieldValue(rawRec, fc.OFFICIAL_NAME),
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
// 台帳→kintone 手動同期（L・M・N・R列）専用 kintone REST API クライアント
// ※既存の sendKintoneRequestWithAutoRecovery とは独立させ、既存POST/返書消込に影響しない
// ============================================================================

/**
 * kintone APIエラーレスポンスから安全なメタ情報（エラーコード・対象レコード添字・フィールドコード）だけを抽出する。
 * レスポンス本文・トークン・患者情報（PHI）は一切返さない。
 *
 * @param {string} responseText
 * @return {{errorCode: string, errorRecordIndices: Array<number>, errorFields: Array<string>}}
 */
function parseSafeKintoneSyncErrorMeta(responseText) {
  let errorCode = 'UNKNOWN';
  const indexSet = new Set();
  const fieldSet = new Set();
  if (!responseText) {
    return { errorCode: errorCode, errorRecordIndices: [], errorFields: [] };
  }
  try {
    const parsed = JSON.parse(responseText);
    if (parsed && parsed.code) {
      errorCode = String(parsed.code);
    }
    if (parsed && parsed.errors && typeof parsed.errors === 'object') {
      Object.keys(parsed.errors).forEach((errKey) => {
        const idxMatch = errKey.match(/^records\[(\d+)\]/);
        if (idxMatch) {
          indexSet.add(parseInt(idxMatch[1], 10));
        }
        const fieldMatch = errKey.match(/^records?(?:\[\d+\])?\.([^.]+)(?:\.value)?$/);
        if (fieldMatch && fieldMatch[1]) {
          fieldSet.add(String(fieldMatch[1]).trim());
        }
      });
    }
  } catch (_) {
    // 解析不能なレスポンス本文は出力しない
  }
  return {
    errorCode: errorCode,
    errorRecordIndices: Array.from(indexSet).sort((a, b) => a - b),
    errorFields: Array.from(fieldSet),
  };
}

/**
 * App 195 の指定レコードID群について、$id・$revision・L・M・N・R の4項目だけを最大100件ずつ読み取る。
 * 取得失敗時は HTTPステータスとエラーコードのみを含む例外を投げる（トークン・本文・PHI 非出力）。
 *
 * @param {Array<string>} recordIds 数値文字列ID配列
 * @return {Map<string, {id: string, revision: string, ourDept: string, ourDoctor: string, replyStatus: string, remarks: string}>}
 */
function fetchAppBRecordsByIdsFromKintone(recordIds) {
  const resultMap = new Map();
  const validIds = Array.from(
    new Set(
      (recordIds || [])
        .map((id) => String(id !== undefined && id !== null ? id : '').trim())
        .filter((id) => /^\d+$/.test(id))
    )
  );
  if (validIds.length === 0) {
    return resultMap;
  }

  const ctx = getKintoneRequestContext();
  const fc = SANTE_CONFIG.KINTONE.FIELD_CODES;
  const requiredFields = ['$id', '$revision', fc.OUR_DEPT, fc.OUR_DOCTOR, fc.REPLY_STATUS, fc.REMARKS];
  const fieldsQuery = requiredFields
    .map((code, idx) => `fields[${idx}]=${encodeURIComponent(code)}`)
    .join('&');
  const batchSize = Math.min(SANTE_CONFIG.KINTONE.BATCH_LIMIT || 100, 100);

  for (let i = 0; i < validIds.length; i += batchSize) {
    const chunkIds = validIds.slice(i, i + batchSize);
    const idListLiteral = chunkIds.map((id) => `"${id}"`).join(',');
    const queryStr = `$id in (${idListLiteral}) limit ${chunkIds.length}`;
    const url =
      `${ctx.baseUrl}?app=${encodeURIComponent(ctx.appId)}` +
      `&${fieldsQuery}` +
      `&query=${encodeURIComponent(queryStr)}`;

    let response;
    try {
      response = UrlFetchApp.fetch(url, {
        method: 'get',
        headers: ctx.headers,
        muteHttpExceptions: true,
      });
    } catch (_) {
      const err = new Error('kintone レコード取得中にネットワークエラーが発生しました (HTTP 0, code: NETWORK_ERROR)');
      err.httpStatus = 0;
      err.errorCode = 'NETWORK_ERROR';
      throw err;
    }

    const statusCode = response.getResponseCode();
    const responseText = response.getContentText();
    if (statusCode < 200 || statusCode >= 300) {
      const meta = parseSafeKintoneSyncErrorMeta(responseText);
      const err = new Error(`kintone レコード取得APIエラー (HTTP ${statusCode}, code: ${meta.errorCode})`);
      err.httpStatus = statusCode;
      err.errorCode = meta.errorCode;
      throw err;
    }

    let parsed;
    try {
      parsed = JSON.parse(responseText);
    } catch (_) {
      const err = new Error(`kintone レコード取得APIのレスポンス解析に失敗しました (HTTP ${statusCode}, code: PARSE_ERROR)`);
      err.httpStatus = statusCode;
      err.errorCode = 'PARSE_ERROR';
      throw err;
    }

    const records = parsed && Array.isArray(parsed.records) ? parsed.records : [];
    records.forEach((rawRec) => {
      const idStr = extractKintoneFieldValue(rawRec, '$id');
      if (!idStr) return;
      resultMap.set(idStr, {
        id: idStr,
        revision: extractKintoneFieldValue(rawRec, '$revision'),
        ourDept: extractKintoneFieldValue(rawRec, fc.OUR_DEPT),
        ourDoctor: extractKintoneFieldValue(rawRec, fc.OUR_DOCTOR),
        replyStatus: extractKintoneFieldValue(rawRec, fc.REPLY_STATUS),
        remarks: extractKintoneFieldValue(rawRec, fc.REMARKS),
      });
    });
  }

  return resultMap;
}

/**
 * 台帳→kintone 手動同期専用の PUT /k/v1/records.json 送信処理（最大100件）。
 * 既存の Auto-Recovery は使用せず、エラー時に項目を外して再送したり1件ずつ自動再送したりしない。
 *
 * @param {Array<{id: string, revision: string, record: Object}>} recordsPayload
 * @return {{
 *   ok: boolean,
 *   outcomeType: 'OK'|'CONFLICT'|'OPTION_ERROR'|'SEND_ERROR'|'UNVERIFIED',
 *   httpStatus: number,
 *   errorCode: string,
 *   records: Array<{id: string, revision: string}>,
 *   errorRecordIndices: Array<number>,
 *   errorFields: Array<string>
 * }}
 */
function putLedgerSyncRecordsToKintone(recordsPayload) {
  if (!Array.isArray(recordsPayload) || recordsPayload.length === 0) {
    return {
      ok: true,
      outcomeType: 'OK',
      httpStatus: 200,
      errorCode: '',
      records: [],
      errorRecordIndices: [],
      errorFields: [],
    };
  }

  const ctx = getKintoneRequestContext();
  const body = {
    app: Number(ctx.appId) || ctx.appId,
    records: recordsPayload,
  };

  let response;
  try {
    response = UrlFetchApp.fetch(ctx.baseUrl, {
      method: 'put',
      contentType: 'application/json',
      headers: ctx.headers,
      payload: JSON.stringify(body),
      muteHttpExceptions: true,
    });
  } catch (_) {
    return {
      ok: false,
      outcomeType: 'UNVERIFIED',
      httpStatus: 0,
      errorCode: 'NETWORK_ERROR',
      records: [],
      errorRecordIndices: [],
      errorFields: [],
    };
  }

  const statusCode = response.getResponseCode();
  const responseText = response.getContentText();

  if (statusCode >= 200 && statusCode < 300) {
    try {
      const parsed = JSON.parse(responseText);
      const returnedRecords = parsed && Array.isArray(parsed.records) ? parsed.records : [];
      return {
        ok: true,
        outcomeType: 'OK',
        httpStatus: statusCode,
        errorCode: '',
        records: returnedRecords,
        errorRecordIndices: [],
        errorFields: [],
      };
    } catch (_) {
      return {
        ok: false,
        outcomeType: 'UNVERIFIED',
        httpStatus: statusCode,
        errorCode: 'PARSE_ERROR',
        records: [],
        errorRecordIndices: [],
        errorFields: [],
      };
    }
  }

  const meta = parseSafeKintoneSyncErrorMeta(responseText);
  if (statusCode >= 500) {
    return {
      ok: false,
      outcomeType: 'UNVERIFIED',
      httpStatus: statusCode,
      errorCode: meta.errorCode || 'SERVER_ERROR',
      records: [],
      errorRecordIndices: [],
      errorFields: meta.errorFields,
    };
  }

  if (statusCode === 409 || meta.errorCode === 'GAIA_CO02') {
    return {
      ok: false,
      outcomeType: 'CONFLICT',
      httpStatus: statusCode,
      errorCode: meta.errorCode || 'CONFLICT',
      records: [],
      errorRecordIndices: meta.errorRecordIndices,
      errorFields: meta.errorFields,
    };
  }

  const fc = SANTE_CONFIG.KINTONE.FIELD_CODES;
  const optionFieldCodes = new Set([fc.OUR_DEPT, fc.OUR_DOCTOR, fc.REPLY_STATUS]);
  const isOptionError =
    meta.errorCode === 'GAIA_FO01' ||
    (meta.errorCode === 'CB_VA01' && meta.errorFields.some((f) => optionFieldCodes.has(f)));

  return {
    ok: false,
    outcomeType: isOptionError ? 'OPTION_ERROR' : 'SEND_ERROR',
    httpStatus: statusCode,
    errorCode: meta.errorCode || 'CLIENT_ERROR',
    records: [],
    errorRecordIndices: meta.errorRecordIndices,
    errorFields: meta.errorFields,
  };
}

/**
 * App 195 のフォーム項目定義のみを読み取り専用で取得する（GET /k/v1/app/form/fields.json）。
 * レコードは一切読み取らない。403等の権限エラー時も例外停止せず結果を返す。
 *
 * @return {{
 *   ok: boolean,
 *   permissionDenied: boolean,
 *   httpStatus: number,
 *   errorCode: string,
 *   appId: string,
 *   properties: Object<string, Object>
 * }}
 */
function fetchAppBFormFieldsFromKintone() {
  const secret = getSecretConfig();
  if (!secret.kintoneDomain) {
    throw new Error('スクリプトプロパティ「KINTONE_DOMAIN」が設定されていません。');
  }
  if (!secret.kintoneApiToken) {
    throw new Error('スクリプトプロパティ「KINTONE_API_TOKEN」が設定されていません。');
  }
  const cleanDomain = secret.kintoneDomain
    .replace(/^https?:\/\//i, '')
    .replace(/\/+$/, '');
  const appId = secret.kintoneAppId || SANTE_CONFIG.KINTONE.DEFAULT_APP_ID;
  const url = `https://${cleanDomain}/k/v1/app/form/fields.json?app=${encodeURIComponent(appId)}`;

  let response;
  try {
    response = UrlFetchApp.fetch(url, {
      method: 'get',
      headers: {
        'X-Cybozu-API-Token': secret.kintoneApiToken,
      },
      muteHttpExceptions: true,
    });
  } catch (_) {
    return {
      ok: false,
      permissionDenied: false,
      httpStatus: 0,
      errorCode: 'NETWORK_ERROR',
      appId: appId,
      properties: {},
    };
  }

  const statusCode = response.getResponseCode();
  const responseText = response.getContentText();

  if (statusCode === 403) {
    const meta = parseSafeKintoneSyncErrorMeta(responseText);
    return {
      ok: false,
      permissionDenied: true,
      httpStatus: statusCode,
      errorCode: meta.errorCode || 'FORBIDDEN',
      appId: appId,
      properties: {},
    };
  }

  if (statusCode < 200 || statusCode >= 300) {
    const meta = parseSafeKintoneSyncErrorMeta(responseText);
    const isPermCode = meta.errorCode === 'CB_NO02' || meta.errorCode === 'GAIA_NO01';
    return {
      ok: false,
      permissionDenied: isPermCode,
      httpStatus: statusCode,
      errorCode: meta.errorCode || 'API_ERROR',
      appId: appId,
      properties: {},
    };
  }

  try {
    const parsed = JSON.parse(responseText);
    return {
      ok: true,
      permissionDenied: false,
      httpStatus: statusCode,
      errorCode: '',
      appId: appId,
      properties: parsed && parsed.properties && typeof parsed.properties === 'object' ? parsed.properties : {},
    };
  } catch (_) {
    return {
      ok: false,
      permissionDenied: false,
      httpStatus: statusCode,
      errorCode: 'PARSE_ERROR',
      appId: appId,
      properties: {},
    };
  }
}
