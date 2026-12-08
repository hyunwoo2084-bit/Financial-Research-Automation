// ==========================================
// 1. 기본 설정 영역 (민감 정보는 Script Properties에서 로드)
// ==========================================
const SHEET_NAME = "미국_증시_데일리_시장데이터";

// 발송 필터 옵션
const SKIP_SUN_MON_KST = true;      // KST 일요일·월요일 아침 발송 제외
const SKIP_IF_UNCHANGED = true;    // 미국 주요 주가지수 4개가 직전 발송 시점과 동일하면 발송 제외(휴장일 방지)

// 시트 갱신(GOOGLEFINANCE 캐시 초기화) 설정
const FORCE_REFRESH_FORMULAS = true; // 리포트 생성 직전 GOOGLEFINANCE 수식 강제 재평가 여부
const REFRESH_WAIT_MS = 5000;        // 수식 재평가 후 데이터 수신 대기 시간 (5초)

// 재시도 설정
const IMMEDIATE_MAX_ATTEMPTS = 3;       // 단발 실행 내 최대 시도 횟수
const IMMEDIATE_RETRY_DELAY_MS = 20000; // 즉시 재시도 대기 시간 (20초)
const DELAYED_RETRY_MINUTES = 5;        // 일시적 오류 및 데이터 로딩 지연 시 재시도 간격 (5분)
const MAX_DELAYED_RETRIES = 2;          // 최대 지연 재시도 횟수 (5분 후, 10분 후)

// 메일 하단 면책 조항 (Disclaimer)
const DISCLAIMER_TEXT = [
  "------------------------------------------------------------",
  "[면책 조항 (Disclaimer)]",
  "본 브리핑은 구글 파이낸스(Google Finance) 대시보드 데이터를 기반으로 자동 생성된 시장 정보 요약 자료입니다.",
  "제공되는 모든 수치와 분석 코멘트는 투자 판단을 돕기 위한 단순 참고용이며, 특정 금융상품이나 종목에 대한 매수·매도 권유를 목적으로 하지 않습니다.",
  "데이터 지연이나 집계 오류가 발생할 수 있으므로, 최종 투자 결정과 그에 따른 손익 책임은 투자자 본인에게 있습니다."
].join("\n");

// ==========================================
// 2. Script Properties 설정 로더
// ==========================================
function getConfig_() {
  const props = PropertiesService.getScriptProperties();
  const apiKey = (props.getProperty("GEMINI_API_KEY") || "").trim();
  const primaryEmail = (props.getProperty("PRIMARY_EMAIL") || "").trim();
  const bccRecipients = (props.getProperty("BCC_RECIPIENTS") || "")
    .split(",")
    .map(email => email.trim())
    .filter(email => email && email !== primaryEmail);

  if (!apiKey) {
    throw new Error("Script Properties에 'GEMINI_API_KEY'가 설정되어 있지 않습니다.");
  }
  if (!primaryEmail) {
    throw new Error("Script Properties에 'PRIMARY_EMAIL'(대표 수신자 이메일)이 설정되어 있지 않습니다.");
  }

  return {
    apiKey: apiKey,
    primaryEmail: primaryEmail,
    bccRecipients: bccRecipients
  };
}

// ==========================================
// 3. 1단: 사전 시트 갱신 전용 함수 (오전 6~7시 트리거용)
// ==========================================
function warmUpMarketSheet() {
  const now = new Date();
  const kstDay = Number(Utilities.formatDate(now, "Asia/Seoul", "u"));
  if (SKIP_SUN_MON_KST && (kstDay === 7 || kstDay === 1)) {
    Logger.log("⏭️ KST 일요일·월요일이므로 사전 시트 갱신을 건너뜁니다.");
    return;
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    Logger.log(`❌ '${SHEET_NAME}' 시트를 찾을 수 없습니다.`);
    return;
  }

  refreshGoogleFinanceFormulas_(sheet);
  Logger.log("✅ [1단 예열] 사전 시트(GOOGLEFINANCE) 강제 갱신 완료");
}

// ==========================================
// 4. 2단: 메인 실행 함수 (오전 7~8시 정기 트리거용)
// ==========================================
function runDailyMarketReport() {
  const props = PropertiesService.getScriptProperties();
  props.setProperty("RETRY_COUNT", "0");
  deleteRetryTriggers_();
  executeReportWithRetry_(0);
}

// ==========================================
// 5. 재시도 트리거 전용 핸들러
// ==========================================
function retryDailyMarketReport() {
  const props = PropertiesService.getScriptProperties();
  const retryCount = Number(props.getProperty("RETRY_COUNT") || "1");

  // 이미 실행된 일회성 재시도 트리거 정리
  deleteRetryTriggers_();

  executeReportWithRetry_(retryCount);
}

// ==========================================
// 6. 리포트 생성, 발송 및 2단계 재시도 코어 로직
// ==========================================
function executeReportWithRetry_(retryCount) {
  const now = new Date();
  const kstDay = Number(Utilities.formatDate(now, "Asia/Seoul", "u")); // 1(월) ~ 7(일)
  const today = Utilities.formatDate(now, "Asia/Seoul", "yyyy-MM-dd");
  const props = PropertiesService.getScriptProperties();

  // 1) KST 일요일(7), 월요일(1) 아침 스킵
  if (SKIP_SUN_MON_KST && (kstDay === 7 || kstDay === 1)) {
    props.setProperty("RETRY_COUNT", "0");
    deleteRetryTriggers_();
    Logger.log(`⏭️ KST 기준 요일(${kstDay === 7 ? "일요일" : "월요일"})이므로 미국 증시 신규 마감 데이터 없음으로 판단하여 발송을 건너뜁니다. (${today})`);
    return;
  }

  // 설정값 검증 및 로드
  const config = getConfig_();

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAME);

  if (!sheet) {
    props.setProperty("RETRY_COUNT", "0");
    deleteRetryTriggers_();
    Logger.log(`❌ '${SHEET_NAME}' 시트를 찾을 수 없습니다. 시트 이름을 확인해 주세요.`);
    return;
  }

  // [2단 갱신] 데이터 읽기 직전 GOOGLEFINANCE 수식 강제 재평가로 캐시 정체 방지
  if (FORCE_REFRESH_FORMULAS) {
    refreshGoogleFinanceFormulas_(sheet);
  }

  // 시트의 전체 데이터 영역 읽기
  const data = sheet.getDataRange().getDisplayValues();

  // 2) 데이터 무결성 검증 (#N/A, #ERROR, #REF, #VALUE, Loading... 등 비정상 셀 차단)
  const invalidCells = findInvalidCells_(data);
  if (invalidCells.length > 0) {
    const detail = invalidCells.join(", ");
    Logger.log(`⚠️ 시트 데이터 비정상 셀 감지 (${detail})`);
    scheduleDelayedRetryOrThrow_(props, retryCount, `시트 데이터 비정상 상태 지속 (${detail})`);
    return;
  }

  const formattedTable = data.map(row => row.join(" | ")).join("\n");

  // 미국 현물 주요지수(2~5행: S&P 500, NASDAQ, Dow Jones, Russell 2000)만 추출해 휴장일 여부 판별
  const usEquitySnapshot = data
    .slice(1, 5)
    .map(row => `${row[1]}:${row[3]}:${row[4]}`)
    .join("|");

  // 3) 직전 발송 데이터와 미국 주요지수 동일 여부 확인 (미국 휴장일 방지)
  const lastSnapshot = props.getProperty("LAST_US_EQUITY_SNAPSHOT");

  if (SKIP_IF_UNCHANGED && lastSnapshot === usEquitySnapshot) {
    props.setProperty("RETRY_COUNT", "0");
    deleteRetryTriggers_();
    Logger.log(`⏭️ 미국 주요 주가지수(S&P 500·NASDAQ·Dow·Russell)가 직전 발송 시점과 동일하여(휴장일 등) 발송을 건너뜁니다. (${today})`);
    return;
  }

  // Gemini 프롬프트 구성
  const prompt = `
당신은 기관 투자자 및 매크로 리서치 데스크를 지원하는 시니어 금융 시장 애널리스트입니다.
아래는 ${today} 기준 구글 스프레드시트 대시보드('미국_증시_데일리_시장데이터')에서 집계한 시장 데이터입니다.
열 구성은 [구분 | 자산 / 지표명 | 티커(Ticker) | 현재 수치 | 전일 대비 변동률]입니다.

[대시보드 시장 데이터]
${formattedTable}

[분석 및 작성 지침]
1. 카테고리별 정밀 해석:
  - 주요지수(S&P 500, NASDAQ, Dow Jones, Russell 2000): 대형주·성장주·우량가치주·중소형주 간 온도 차와 시장 폭을 비교하십시오.
  - 매크로(VIX 지수, WTI원유 USO ETF, 달러화지수 UUP ETF, USD/KRW): 변동성 지표, 국제유가(WTI 원유) 흐름, 달러화 흐름, 원/달러 환율 변동을 종합해 위험선호와 인플레이션·환율 배경을 설명하십시오. 본문에서 국제유가는 'WTI 원유(USO)', 달러화는 '달러화 지수(UUP)' 또는 '달러 인덱스'로 자연스럽게 표기하십시오.
  - 미 국채 금리(IEF, TLT): 두 지표는 국채 '가격' ETF이므로 가격 하락(-)은 금리 상승, 가격 상승(+)은 금리 하락을 의미한다는 점을 반영해 금리 방향성을 설명하십시오.
  - 섹터(XLK, SMH, XLV, XLF, XLP): 기술, 반도체, 헬스케어, 금융, 필수소비재 간 자금 순환매(로테이션) 여부를 분석하십시오.
  - 추세: 추세 행의 수치와 변동률을 참고하되, 대시보드에 없는 임의의 과거 수치나 허위 사실을 지어내지 마십시오.
  - 종목: 시가총액 상위 종목들의 등락이 주요지수 및 섹터 흐름과 어떻게 맞물리는지 정리하십시오.

2. 변동률 표기 및 고유명사 표기 규칙 (섹션별 차등 적용):
  - '1. 핵심 요약'에서는 전일 대비 등락률(%), 지수 포인트, 가격 등 시장 변동 수치를 쓰지 말고 핵심 동인과 흐름 분석 위주로 작성하십시오. 단, 'S&P 500', 'Russell 2000', 'NASDAQ', 'Dow Jones' 같은 고유 지수명 속 숫자는 절대 '에스앤피오백', '러셀이천'처럼 한글로 풀어쓰지 말고 표준 영문·숫자 표기('S&P 500', 'Russell 2000')를 그대로 사용하십시오.
  - '2. 주요지수 및 추세', '3. 매크로 및 미 국채 금리', '4. 섹터 및 시가총액 상위 종목'에서는 언급하는 주요 지수, 매크로·금리 지표, 섹터, 주요 종목의 전일 대비 변동률(%)을 빠짐없이 문장 속에 포함하십시오.
  - 단, 항목 앞머리에 지수나 티커, 변동률을 쭉 나열한 뒤 본문에서 또 반복하는 식의 중복 나열은 피하고, 문장 흐름 안에 자연스럽게 녹여 서술하십시오.

3. 문체 및 어미 통일:
  - 제목, 섹션 헤더, 아웃라인 라벨을 제외한 모든 서술 문장은 명사형 종결('~유지', '~관측', '~마감', '~형성' 등)을 피하고, 반드시 '~합니다', '~입니다', '~됩니다', '~보였습니다'와 같은 존댓말 평서문으로 끝맺으십시오.

4. 오타 및 표기 교정:
  - '마크로'가 아닌 '매크로'로 표기하십시오.
  - '폭폭등'처럼 음절이 중복되거나 오탈자가 생기지 않도록 맞춤법과 띄어쓰기를 철저히 검수하십시오.

5. 출력 형식 (이모티콘 및 마크다운 기호 절대 금지):
  - 이모티콘을 절대 사용하지 마십시오.
  - **, ###, ---, * 같은 마크다운 기호를 절대 사용하지 마십시오.
  - 아래 아웃라인 구조를 정확히 따르십시오. 불필요한 인사말이나 별도의 맺음말·면책조항 없이 5번 항목까지만 작성하십시오.

[데일리 매크로 및 글로벌 시장 브리핑 | ${today}]

1. 핵심 요약
▸ (변동률 수치 없이, 고유 지수명은 'S&P 500', 'Russell 2000' 등 표준 표기를 유지해 핵심 시장 동인 첫 번째 분석을 '-ㅂ니다' 평서문으로 작성)
▸ (변동률 수치 없이 핵심 시장 동인 두 번째 분석을 '-ㅂ니다' 평서문으로 작성)
▸ (변동률 수치 없이 핵심 시장 동인 세 번째 분석을 '-ㅂ니다' 평서문으로 작성)

2. 주요지수 및 추세
▸ (전일 대비 변동률을 문장 안에 포함해 S&P 500, NASDAQ, Dow Jones, Russell 2000의 등락 흐름과 차별화 배경을 '-ㅂ니다' 평서문으로 서술)
▸ 추세 점검: (추세 행 데이터를 바탕으로 한 흐름 및 해석을 '-ㅂ니다' 평서문으로 서술)

3. 매크로 및 미 국채 금리
▸ (전일 대비 변동률을 문장 안에 포함해 VIX 지수, WTI 원유, 달러화 지수, 원/달러 환율의 움직임과 배경을 '-ㅂ니다' 평서문으로 서술)
▸ 미 국채 금리: (전일 대비 변동률을 문장 안에 포함해 IEF·TLT 가격 등락에 따른 10년물 및 20년물 이상 국채 금리 방향성을 '-ㅂ니다' 평서문으로 서술)

4. 섹터 및 시가총액 상위 종목
▸ 섹터 로테이션: (괄호 안 티커 나열 없이, 각 섹터의 전일 대비 변동률을 포함해 기술·반도체·헬스케어·금융·필수소비재 간 자금 이동을 '-ㅂ니다' 평서문으로 서술)
▸ 주요 종목 특징: (언급하는 주요 종목의 전일 대비 변동률을 포함해 주도주 및 부진 종목의 흐름을 '-ㅂ니다' 평서문으로 서술)

5. 애널리스트 코멘트
■ 시장 성격 진단: (내용을 '-ㅂ니다' 평서문으로 서술)
■ 리스크 및 전망: (내용을 '-ㅂ니다' 평서문으로 서술)
■ 운용 전략 제언: (내용을 '-ㅂ니다' 평서문으로 서술)
`;

  // Gemini API 호출 (보안을 위해 API 키는 URL 쿼리 대신 헤더로 전달)
  const url = "https://generativelanguage.googleapis.com/v1beta/models/gemini-3.5-flash:generateContent";

  const payload = {
    "contents": [
      {
        "parts": [{ "text": prompt }]
      }
    ],
    "generationConfig": {
      "temperature": 0.2,
      "topP": 0.85
    }
  };

  const options = {
    "method": "post",
    "contentType": "application/json",
    "headers": {
      "x-goog-api-key": config.apiKey
    },
    "payload": JSON.stringify(payload),
    "muteHttpExceptions": true
  };

  // [1단계] 즉시 재시도 (최대 3회 시도, 일시적 오류 시 20초 간격 대기)
  let statusCode = 0;
  let responseText = "";

  for (let attempt = 1; attempt <= IMMEDIATE_MAX_ATTEMPTS; attempt++) {
    const response = UrlFetchApp.fetch(url, options);
    statusCode = response.getResponseCode();
    responseText = response.getContentText();

    if (statusCode === 200) {
      break;
    }

    Logger.log(`⚠️ [지연 재시도 ${retryCount}/${MAX_DELAYED_RETRIES}회차 | 즉시 시도 ${attempt}/${IMMEDIATE_MAX_ATTEMPTS}] API 호출 실패 (상태 코드: ${statusCode})`);

    if (isRetryableStatus_(statusCode) && attempt < IMMEDIATE_MAX_ATTEMPTS) {
      Utilities.sleep(IMMEDIATE_RETRY_DELAY_MS);
    } else {
      break;
    }
  }

  // [2단계] 즉시 시도 모두 실패 시 5분 뒤 재시도 트리거 예약
  if (statusCode !== 200) {
    Logger.log(`❌ API 호출 실패 (상태 코드: ${statusCode}):\n${responseText}`);

    if (isRetryableStatus_(statusCode)) {
      scheduleDelayedRetryOrThrow_(props, retryCount, `리포트 생성 최종 실패 (상태 코드: ${statusCode})`);
      return;
    }

    // 재시도 불가 상태 코드(400, 401, 403 등)는 즉시 실패 처리
    props.setProperty("RETRY_COUNT", "0");
    deleteRetryTriggers_();
    throw new Error(`리포트 생성 실패 - 재시도 불가 오류 (상태 코드: ${statusCode}): ${responseText}`);
  }

  const result = JSON.parse(responseText);
  const report = result.candidates?.[0]?.content?.parts?.[0]?.text;

  if (!report) {
    props.setProperty("RETRY_COUNT", "0");
    deleteRetryTriggers_();
    throw new Error(`응답에서 리포트 텍스트를 추출하지 못했습니다: ${responseText}`);
  }

  // 마크다운 기호, 깨진 문자, 흔한 오탈자 및 한글 음차 후처리 보정
  const cleanReport = report
    .trim()
    .replace(/\*\*/g, "")
    .replace(/^#{1,6}\s*/gm, "")
    .replace(/^-{3,}\s*$/gm, "")
    .replace(/\uFFFD/g, "")
    .replace(/마크로/g, "매크로")
    .replace(/폭폭등/g, "폭등")
    .replace(/에스앤피\s*오백/g, "S&P 500")
    .replace(/러셀\s*이천/g, "Russell 2000")
    .replace(/\s*\(?프록시(?:\s*ETF)?\)?/g, "");

  // 본문 하단에 면책 조항 결합
  const finalEmailBody = `${cleanReport}\n\n${DISCLAIMER_TEXT}`;

  // 이메일 발송 (대표 수신자에게 발송하고 나머지 구독자는 BCC로 숨은참조 처리)
  const subject = `[Daily Market Report] ${today} 데일리 미국 증시 소식`;
  const mailOptions = {};
  if (config.bccRecipients.length > 0) {
    mailOptions.bcc = config.bccRecipients.join(",");
  }
  GmailApp.sendEmail(config.primaryEmail, subject, finalEmailBody, mailOptions);

  // 정상 발송 후 상태 초기화 및 미국 주요지수 스냅샷 저장
  props.setProperty("RETRY_COUNT", "0");
  props.setProperty("LAST_US_EQUITY_SNAPSHOT", usEquitySnapshot);
  deleteRetryTriggers_();

  Logger.log(`✅ 리포트 생성 및 이메일 발송 완료! (대표 수신: ${config.primaryEmail}, BCC 인원: ${config.bccRecipients.length}명)`);
}

// ==========================================
// 7. 시트 데이터 무결성 검증 헬퍼 함수
// ==========================================
function findInvalidCells_(data) {
  const invalidList = [];
  const errorPattern = /#N\/A|#ERROR!|#REF!|#VALUE!|#DIV\/0!|#NAME\?|Loading\.\.\./i;

  // 1행(헤더)을 제외한 데이터 행(2행~)의 지표명(B열), 현재 수치(D열), 변동률(E열) 점검
  for (let r = 1; r < data.length; r++) {
    const row = data[r];
    // 완전히 비어 있는 행은 무시
    if (!row[0] && !row[1] && !row[2]) continue;

    const assetName = row[1] || `${r + 1}행`;
    const priceVal = String(row[3] || "").trim();
    const changeVal = String(row[4] || "").trim();

    if (!priceVal || !changeVal || errorPattern.test(priceVal) || errorPattern.test(changeVal)) {
      invalidList.push(`${assetName}(수치:${priceVal || "공백"}, 변동률:${changeVal || "공백"})`);
    }
  }

  return invalidList;
}

// ==========================================
// 8. GOOGLEFINANCE 수식 강제 재평가 헬퍼 함수
// ==========================================
function refreshGoogleFinanceFormulas_(sheet) {
  const range = sheet.getDataRange();
  const formulas = range.getFormulas();
  let hasGoogleFinance = false;

  for (let r = 0; r < formulas.length; r++) {
    for (let c = 0; c < formulas[r].length; c++) {
      const formula = formulas[r][c];
      if (formula && formula.toUpperCase().indexOf("GOOGLEFINANCE") !== -1) {
        hasGoogleFinance = true;
        sheet.getRange(r + 1, c + 1).setFormula(formula);
      }
    }
  }

  if (hasGoogleFinance) {
    SpreadsheetApp.flush();
    Utilities.sleep(REFRESH_WAIT_MS);
  }
}

// ==========================================
// 9. 지연 재시도 예약 및 상태 판별 헬퍼 함수
// ==========================================
function scheduleDelayedRetryOrThrow_(props, retryCount, errorMessage) {
  if (retryCount < MAX_DELAYED_RETRIES) {
    const nextRetry = retryCount + 1;
    props.setProperty("RETRY_COUNT", String(nextRetry));

    deleteRetryTriggers_();
    ScriptApp.newTrigger("retryDailyMarketReport")
      .timeBased()
      .after(DELAYED_RETRY_MINUTES * 60 * 1000)
      .create();

    Logger.log(`⏳ ${DELAYED_RETRY_MINUTES}분 뒤 자동 재시도 트리거 예약 완료 (${nextRetry}/${MAX_DELAYED_RETRIES}회차)`);
    return;
  }

  props.setProperty("RETRY_COUNT", "0");
  deleteRetryTriggers_();
  throw new Error(errorMessage);
}

function isRetryableStatus_(statusCode) {
  return statusCode === 429 || statusCode === 500 || statusCode === 502 || statusCode === 503 || statusCode === 504;
}

function deleteRetryTriggers_() {
  const triggers = ScriptApp.getProjectTriggers();
  for (let i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === "retryDailyMarketReport") {
      ScriptApp.deleteTrigger(triggers[i]);
    }
  }
}