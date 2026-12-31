/**************************************************************
 * "개선대책서" 스프레드시트 조회/편집용 Web App
 *
 * 배포 위치
 * ------------------------------------------------------------
 * 이 파일은 "개선대책서" 스프레드시트의 확장 프로그램 > Apps Script
 * 프로젝트에 추가합니다(다른 파일과 마찬가지로 그 스프레드시트에
 * 바인딩된 스크립트라, 이 파일 안에서는 스프레드시트 ID를 몰라도
 * SpreadsheetApp.getActiveSpreadsheet()로 항상 그 파일 자신을
 * 가리킵니다).
 *
 * 하는 일
 * ------------------------------------------------------------
 * 아직 "개선대책서" 시트의 실제 탭 구조/열 이름을 모르는 상태라,
 * 우선 일반적인 조회/편집/내보내기만 되는 뼈대만 만들어뒀습니다
 * (daily-packaging-webapp.gs와 같은 방식). 실제 어떤 버튼/동작을
 * 만들지는 시트 구조를 확인한 뒤 별도로 채워 넣어야 합니다.
 *
 * - doGet action="sheets": 이 파일의 모든 탭 이름 + gid + 행/열 수 목록
 *   (어떤 탭을 볼지 고르기 전에, 구조 파악용으로 먼저 호출)
 * - doGet action="read" (기본값): 탭 하나를 header + rows로 반환합니다.
 *   sheet 파라미터(탭 이름) 또는 gid 파라미터로 지정, 둘 다 없으면
 *   첫 번째 탭을 씁니다. 1행을 헤더로 보고 그 아래부터 데이터 행으로
 *   취급합니다(병합 셀이 있으면 병합된 첫 칸에만 값이 들어오고
 *   나머지는 빈 값으로 옵니다).
 * - doGet action="spreadsheetUrl": 이 스프레드시트의 편집 URL을
 *   반환합니다(대시보드 "일일현황관리 데이터" > "개선대책서 연결" >
 *   "열기" 버튼이 이 액션을 호출합니다).
 * - doPost action="save": 화면에서 수정한 행을 저장합니다. 행마다
 *   loaded(불러왔을 때 값)와 values(수정한 값)를 같이 보내면, 저장
 *   직전 시트의 실제 값과 loaded를 비교해서 그 사이에 다른 곳에서
 *   먼저 바뀐 행은 충돌로 보고 덮어쓰지 않습니다(그 행은 최신 값
 *   그대로 돌려줌). 응답에 최신 header/rows/conflicts/updatedCount를
 *   담아 돌려주므로, 화면은 그 값으로 다시 그리면 됩니다.
 * - doPost action="exportFull": 이 스프레드시트 파일 전체(모든 시트)를
 *   xlsx로 내보내 base64로 반환합니다(범용 백업용, 화면 버튼과는
 *   아직 연결되어 있지 않음).
 * - doPost action="generateImprovementSheets": "일일접수현황" 대시보드의
 *   "개선대책서발행" 버튼 액션. entries(건당 하나씩 객체 배열, 시트1
 *   템플릿용 라벨과 발행이력 로그용 열을 모두 같이 담고 있음)를 받아
 *   "시트1"(원본 서식)은 그대로 두고 그 전에 만든 "시트2" 이후는
 *   모두 지운 뒤, entries 순서대로 "시트1"을 복사해 "시트2", "시트3"...
 *   을 만들고 각 라벨 칸(제목/업체명(원인처 값)/제품코드/부품명/색상/
 *   발생일/발생수량/LOT NO.) 바로 오른쪽에 값을 채웁니다(generateImprovementSheetsAction_
 *   참고). "발생일"은 매번 "어제" 날짜로 서버에서 자동으로 채웁니다.
 *   만든 시트마다 그 시트 하나만 담은 xlsx를 base64로 같이 반환합니다
 *   (파일명은 "오늘날짜(yyMMdd)+제목.xlsx" — 화면이 받는 즉시 건당
 *   하나씩 따로 다운로드합니다). 건마다 "발행이력" 시트에도 한 줄씩
 *   누적 기록합니다(시트2 이후와 달리 다음 실행 때도 지워지지 않음) —
 *   접수일자~하자내역은 "회의자료"와 같은 이름/순서의 스냅샷이고,
 *   "부품명"(조회 결과)/"수량"도 발행 당시 값 그대로 같이 남기며,
 *   뒤에 완결구분/이미지 열이 더 있습니다. 대시보드
 *   "일일접수현황" > "개선대책서" 버튼이 doGet action="read"&
 *   sheet="발행이력"로 이 누적 이력을 그대로 읽어 보여줍니다(별도
 *   액션 없이 기존 읽기 액션을 그대로 재사용).
 * - doPost action="uploadImprovementHistoryImage": 발행이력 표의 "추가"
 *   버튼 — 사진을 드라이브에 올리고 그 행의 이미지 열에 링크를 씁니다.
 * - doPost action="deleteImprovementHistoryImage": 발행이력 표 라이트박스의
 *   "삭제" 버튼 — 이미지 열을 비웁니다.
 * - doPost action="setImprovementHistoryStatus": 발행이력 표 "완결구분" 칸의
 *   버튼(2026-12-31 요청) — 기본 "미회수"(노란색)와 "회수완료"(빨간색)를
 *   클릭할 때마다 서로 토글합니다(사진 추가/삭제와는 무관한 별도 상태).
 * - doPost action="deleteImprovementHistoryRows": 발행이력 표의 "삭제"
 *   버튼 — 체크한 행들을 지웁니다(rowIndexes 배열).
 * - doPost action="reissueImprovementSheets": 발행이력 표의 "재발행"
 *   버튼 — generateImprovementSheets와 같은 시트2 이후 생성/엑셀 내보내기
 *   로직을 그대로 쓰지만, 이미 "발행이력"에 있는 건을 다시 발행하는
 *   것이라 "발행이력" 시트에는 또 추가하지 않습니다.
 *
 * (2026-12-10 요청) 건당 다운로드되는 xlsx는 인쇄 영역을 B1:U25,
 * 가로 방향 한 페이지 맞춤으로 강제 고정합니다(applyImprovementPrintSetup_
 * 참고) — 구글시트 자체의 인쇄 설정(배율/인쇄 영역)은 Apps Script로
 * 읽거나 쓸 수 없어서, 내보낸 파일의 OOXML을 직접 고쳐 넣는 방식입니다.
 *
 * 배포 방법
 * ------------------------------------------------------------
 * 1. "개선대책서" 스프레드시트 > 확장 프로그램 > Apps Script에 이
 *    파일 추가(기존 "배포용.gs" 같은 빈 파일이 있으면 그 안에 이
 *    내용을 그대로 붙여넣으면 됩니다)
 * 2. 배포 > 새 배포 > 유형: 웹 앱, 실행 계정: 나, 액세스 권한: 전체
 *    (Anyone) — 이게 "나만"/"조직 내 사용자만"으로 되어 있으면
 *    대시보드에서 호출할 때 로그인 화면으로 막혀 "Failed to fetch"가
 *    납니다.
 * 3. 배포 후 나오는 웹 앱 URL(".../exec"로 끝남)을 대시보드의
 *    "일일업무" 페이지 > "일일현황관리 데이터" > "상세" > "개선대책서
 *    연결"에 입력하고 저장
 * 4. DriveApp/UrlFetchApp을 처음 쓰는 경우 권한 재승인이 필요할 수
 *    있습니다. 함수 선택 드롭다운에서 testAuth를 선택해 한 번 실행하고
 *    동의 화면을 통과한 뒤 다시 배포하세요.
 *
 * 주의
 * ------------------------------------------------------------
 * - 토큰 검증이 없으므로 URL을 아는 사람은 누구나 이 시트를 읽고
 *   수정할 수 있습니다.
 * - 병합 셀이 많은 복잡한 표는 header/rows 구조로 옮기면 레이아웃이
 *   깨질 수 있습니다. 실제 탭 구조를 "sheets"/"read"로 먼저 확인한
 *   뒤, 필요하면 이 파일의 읽기/쓰기 로직을 그 구조에 맞게 고쳐야
 *   합니다.
 **************************************************************/

/**************************************************************
 * 권한 재승인용 임시 테스트 함수
 *
 * exportFull이 쓰는 UrlFetchApp(외부 요청), DriveApp의 파일 생성/삭제
 * (휴지통 이동) 권한을 승인받기 위한 함수입니다. 이름에 밑줄(_)이
 * 없어야 Apps Script 편집기의 "실행할 함수" 드롭다운에 보입니다.
 * 드롭다운에서 testAuth를 선택해 실행하면 동의 화면이 뜹니다 —
 * 승인한 뒤에는 이 함수를 지우고 다시 배포해도 되고, 그냥 남겨둬도
 * 동작에는 영향이 없습니다.
 **************************************************************/
function testAuth() {
  UrlFetchApp.fetch("https://www.google.com");

  const tempFile = DriveApp.createFile("개선대책서_권한테스트_임시파일.txt", "test");
  tempFile.setTrashed(true);
}


function doGet(e) {
  try {
    const params = (e && e.parameter) || {};
    const action = params.action || "read";

    if (action === "sheets") {
      return jsonOutput_({ sheets: listSheetsInfo_() });
    }

    if (action === "read") {
      const sheet = resolveSheet_(params.sheet, params.gid);
      return jsonOutput_(readSheetObject_(sheet));
    }

    if (action === "spreadsheetUrl") {
      return jsonOutput_({ url: SpreadsheetApp.getActiveSpreadsheet().getUrl() });
    }

    return jsonOutput_({ error: "알 수 없는 action입니다: " + action });
  } catch (error) {
    return jsonOutput_({ error: error.message });
  }
}


function doPost(e) {
  try {
    const body = JSON.parse((e && e.postData && e.postData.contents) || "{}");
    const action = body.action || "save";

    if (action === "save") {
      const sheet = resolveSheet_(body.sheet, body.gid);
      return jsonOutput_(saveRowsAction_(sheet, body.rows || []));
    }

    if (action === "exportFull") {
      return jsonOutput_(exportFullWorkbookAction_());
    }

    if (action === "generateImprovementSheets") {
      return jsonOutput_(generateImprovementSheetsAction_(body.entries || []));
    }

    if (action === "reissueImprovementSheets") {
      return jsonOutput_(reissueImprovementSheetsAction_(body.entries || []));
    }

    if (action === "uploadImprovementHistoryImage") {
      return jsonOutput_(uploadImprovementHistoryImageAction_(body));
    }

    if (action === "deleteImprovementHistoryImage") {
      return jsonOutput_(deleteImprovementHistoryImageAction_(body));
    }

    if (action === "setImprovementHistoryStatus") {
      return jsonOutput_(setImprovementHistoryStatusAction_(body));
    }

    if (action === "deleteImprovementHistoryRows") {
      return jsonOutput_(deleteImprovementHistoryRowsAction_(body.rowIndexes || []));
    }

    return jsonOutput_({ error: "알 수 없는 action입니다: " + action });
  } catch (error) {
    return jsonOutput_({ error: error.message });
  }
}


// "개선대책서발행" 버튼이 원본으로 쓰는 템플릿 시트 이름 — 이 시트는
// 절대 지우거나 고치지 않고, 매번 이 시트를 복사해서 "시트2", "시트3"...
// 을 새로 만듭니다.
const IMPROVEMENT_TEMPLATE_SHEET_NAME = "시트1";

// 발행 이력을 쌓아두는 시트 — "시트2" 이후와 달리 누를 때마다 지워지지
// 않고 계속 누적됩니다(대시보드 "일일접수현황" > "개선대책서" 버튼이
// 이 시트를 그대로 읽어 보여줍니다). 접수일자~하자내역은 "회의자료"
// 시트와 같은 이름/순서의 스냅샷이고, "부품명"(부품코드로 조회한 결과)과
// "수량"(회의자료의 수량 열)도 발행 당시 값을 같이 남겨둡니다 — "재발행"
// 버튼이 다시 조회하지 않고 이 값을 그대로 재사용합니다(reissueImprovementSheetsAction_
// 참고). "완결구분"/"이미지"는 발행 후 대시보드에서 직접 관리하는 열로,
// "완결구분"은 setImprovementHistoryStatusAction_(버튼 토글), "이미지"는
// uploadImprovementHistoryImageAction_/deleteImprovementHistoryImageAction_
// 참고.
const IMPROVEMENT_HISTORY_SHEET_NAME = "발행이력";
const IMPROVEMENT_HISTORY_HEADER = [
  "접수일자", "번호", "구분", "접수번호", "순번", "부품코드", "부품명", "색상",
  "생산로트", "고객명", "원인처", "포장처", "유형", "수량", "하자내역",
  "완결구분", "이미지"
];
const IMPROVEMENT_HISTORY_IMAGE_COLUMN = IMPROVEMENT_HISTORY_HEADER.indexOf("이미지") + 1;
const IMPROVEMENT_HISTORY_STATUS_COLUMN = IMPROVEMENT_HISTORY_HEADER.indexOf("완결구분") + 1;
// "완결구분" 버튼이 토글하는 두 상태(2026-12-31 요청) — 그 외 값(공란,
// 예전 자동완결 로직이 남긴 "완결" 등)은 모두 기본 상태(미회수)로 봅니다.
const IMPROVEMENT_HISTORY_STATUS_DEFAULT = "미회수";
const IMPROVEMENT_HISTORY_STATUS_DONE = "회수완료";

/**************************************************************
 * "개선대책서발행" 버튼 액션. entries는 라벨(제목/제품코드/부품명/색상/
 * 발생수량/LOT NO.)을 키로 하는 값 객체 배열입니다(대시보드에서 체크한
 * 건 하나당 객체 하나). 매번 누를 때마다 "시트1"(원본 서식)은 그대로
 * 두고 그 전에 만들어둔 "시트2" 이후는 전부 지운 뒤, entries 순서대로
 * "시트1"을 복사해 "시트2", "시트3"...으로 만들고 각 항목을 채웁니다.
 * "발생일"은 항목에 없어도 모든 시트에 똑같이 "어제" 날짜를 채웁니다
 * (작성 시점 기준 — 원본 데이터의 날짜가 아님).
 *
 * 값을 채울 칸은 고정된 셀 주소가 아니라, "시트1"에서 그 라벨 글자가
 * 정확히 들어있는 칸을 찾아 그 바로 오른쪽(라벨이 병합 셀이면 병합
 * 범위가 끝나는 바로 다음 열) 칸으로 정합니다(findLabelValueCell_).
 * 그래서 서식이 조금 바뀌어도 라벨 글자만 그대로면 계속 동작하고,
 * 라벨을 못 찾은 항목은 조용히 건너뜁니다.
 *
 * 시트를 다 채운 뒤, 시트마다 그 시트 하나만 담은 xlsx를 base64로
 * 만들어 files에 같이 담아 반환합니다(화면에서 건당 개별 다운로드용).
 *
 * 시트2 이후는 다음 실행 때 지워지지만, 건마다 "발행이력" 시트에는
 * 한 줄씩 그대로 쌓아둡니다(appendImprovementHistoryRows_ 참고) —
 * 대시보드 "개선대책서" 버튼이 이 누적 이력을 보여줍니다.
 **************************************************************/
function generateImprovementSheetsAction_(entries) {
  return generateImprovementSheetsCore_(entries, true);
}

/**************************************************************
 * 대시보드 "개선대책서" 표(발행이력)의 "재발행" 버튼 액션 —
 * generateImprovementSheetsAction_과 같은 시트2 이후 생성/엑셀 내보내기
 * 로직을 그대로 쓰지만, 이미 "발행이력"에 있는 건을 다시 발행하는
 * 것이라 같은 내용을 또 한 줄 쌓지 않습니다(logHistory=false).
 **************************************************************/
function reissueImprovementSheetsAction_(entries) {
  return generateImprovementSheetsCore_(entries, false);
}

function generateImprovementSheetsCore_(entries, logHistory) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const templateSheet = ss.getSheetByName(IMPROVEMENT_TEMPLATE_SHEET_NAME);
  if (!templateSheet) {
    throw new Error("'" + IMPROVEMENT_TEMPLATE_SHEET_NAME + "' 시트를 찾을 수 없습니다.");
  }

  // 이전에 만들어둔 "시트2" 이후를 전부 지웁니다("시트1"은 그대로 둠).
  ss.getSheets().forEach(function(sheet) {
    if (sheet.getSheetId() === templateSheet.getSheetId()) return;
    if (/^시트\d+$/.test(sheet.getName())) ss.deleteSheet(sheet);
  });

  const yesterday = new Date();
  yesterday.setDate(yesterday.getDate() - 1);
  const yesterdayText = Utilities.formatDate(yesterday, "Asia/Seoul", "yyyy-MM-dd");
  const todayCode = Utilities.formatDate(new Date(), "Asia/Seoul", "yyMMdd");

  const createdSheetNames = [];
  const files = [];
  const historyRows = [];

  entries.forEach(function(entry, idx) {
    const newSheet = templateSheet.copyTo(ss);
    const sheetName = "시트" + (idx + 2);
    newSheet.setName(sheetName);

    // 시트1 템플릿 라벨 채우기는 이 라벨들로만 한정합니다("접수일자",
    // "구분", "유형" 같은 범용 단어는 entry에 발행이력 로그용으로도
    // 들어있어서, entry 전체를 라벨 후보로 쓰면 시트1에 우연히 같은
    // 이름의 칸이 있을 때 엉뚱하게 덮어쓸 수 있습니다).
    const templateValuesByLabel = {
      "발생일": yesterdayText,
      "제목": entry["제목"],
      "업체명": entry["원인처"],
      "제품코드": entry["제품코드"],
      "부품명": entry["부품명"],
      "색상": entry["색상"],
      "발생수량": entry["발생수량"],
      "LOT NO.": entry["LOT NO."]
    };

    // 재발행(logHistory=false)은 작성 시점이 아니라 과거 접수 건을 다시
    // 찍어내는 것이라, "발생일"을 오늘 기준 "어제"가 아니라 그 건의
    // 접수일자-1일로 고쳐 채우고, "작성일"에는 접수일자를 그대로 채웁니다.
    if (!logHistory) {
      const receivedDateText = String(entry["접수일자"] || "").trim();
      if (receivedDateText) {
        templateValuesByLabel["작성일"] = receivedDateText;
        templateValuesByLabel["발생일"] = shiftDateText_(receivedDateText, -1) || yesterdayText;
      }
    }

    Object.keys(templateValuesByLabel).forEach(function(label) {
      const value = templateValuesByLabel[label];
      if (value === undefined || value === null || value === "") return;

      const valueCell = findLabelValueCell_(newSheet, label);
      if (valueCell) valueCell.setValue(value);
    });

    createdSheetNames.push(sheetName);

    const fileName = sanitizeFileNamePart_(todayCode + " " + String(entry["제목"] || sheetName)) + ".xlsx";
    files.push({
      sheetName: sheetName,
      fileName: fileName,
      base64: exportSingleSheetAsXlsxBase64_(newSheet)
    });

    historyRows.push([
      entry["접수일자"] || "",
      entry["번호"] || "",
      entry["구분"] || "",
      entry["접수번호"] || "",
      padSequenceValue_(entry["순번"] || ""),
      entry["부품코드"] || "",
      entry["부품명"] || "",
      entry["색상"] || "",
      entry["생산로트"] || "",
      entry["고객명"] || "",
      entry["원인처"] || "",
      entry["포장처"] || "",
      entry["유형"] || "",
      entry["수량"] || "",
      entry["하자내역"] || "",
      IMPROVEMENT_HISTORY_STATUS_DEFAULT, // 완결구분 — 버튼 기본 상태(미회수)
      ""  // 이미지 — 사진을 추가하기 전까지는 공란
    ]);
  });

  if (logHistory) appendImprovementHistoryRows_(historyRows);

  return { ok: true, createdSheetNames: createdSheetNames, files: files };
}


/**************************************************************
 * "발행이력" 시트에 건당 한 줄씩 추가합니다(없으면 헤더와 함께 새로
 * 만듭니다). 이 시트는 "개선대책서발행"을 다시 눌러도 지워지지 않고
 * 계속 쌓입니다 — 시트2 이후(매번 새로 만드는 결과물)와는 다른,
 * 누적 발행 이력 전용 시트입니다.
 *
 * 접수일자/접수번호/순번은 "01"이나 "2026-12-04"처럼 보이는 값이
 * 날짜/숫자로 바뀌지 않도록, 값을 쓰기 전에 텍스트 서식으로 먼저
 * 고정해둡니다(daily-receipt-status-webapp.gs의 회의자료 저장 로직과
 * 같은 이유 — setValues()에 문자열을 넘겨도 셀 서식이 일반(General)
 * 이면 시트가 다시 날짜/숫자로 바꿔버립니다).
 **************************************************************/
function appendImprovementHistoryRows_(rows) {
  if (!rows.length) return;

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(IMPROVEMENT_HISTORY_SHEET_NAME);

  if (!sheet) {
    sheet = ss.insertSheet(IMPROVEMENT_HISTORY_SHEET_NAME);
  }

  // 시트는 있는데(헤더째 지우고 비워둔 경우 등) 1행이 비어있으면 헤더가
  // 없는 것이므로 새로 만든 경우와 똑같이 헤더부터 채웁니다 — 헤더 없이
  // 바로 데이터만 쌓이면 대시보드 표에 열 이름이 안 보이게 됩니다.
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(IMPROVEMENT_HISTORY_HEADER);
  }

  const startRow = sheet.getLastRow() + 1;
  const textFormatColumns = ["접수일자", "접수번호", "순번"];

  textFormatColumns.forEach(function(label) {
    const colIndex = IMPROVEMENT_HISTORY_HEADER.indexOf(label) + 1;
    sheet.getRange(startRow, colIndex, rows.length, 1).setNumberFormat("@");
  });

  sheet.getRange(startRow, 1, rows.length, IMPROVEMENT_HISTORY_HEADER.length).setValues(rows);
}


/**************************************************************
 * "개선대책서" 버튼(발행이력 표)의 "추가" 버튼 — 고른 사진 파일을
 * 드라이브 폴더("개선대책서_사진첨부", 없으면 자동 생성)에 저장하고
 * "링크 있는 사람 모두 보기"로 공유한 뒤, 그 링크를 "발행이력" 시트의
 * 이미지 열에 바로 씁니다. 사진이 생기면 완결구분도 자동으로 "완결"로
 * 바뀝니다(daily-recovery-accumulate-webapp.gs의 uploadRecoveryImageAction_
 * 과 같은 방식).
 **************************************************************/
function getOrCreateImprovementImageFolder_() {
  const name = "개선대책서_사진첨부";
  const folders = DriveApp.getFoldersByName(name);
  if (folders.hasNext()) return folders.next();
  return DriveApp.createFolder(name);
}

function uploadImprovementHistoryImageAction_(body) {
  const rowIndex = Number(body.rowIndex);
  const base64 = String(body.base64 || "");

  if (!rowIndex || rowIndex < 2) {
    throw new Error("rowIndex가 올바르지 않습니다.");
  }
  if (!base64) {
    throw new Error("업로드할 파일 데이터가 없습니다.");
  }

  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(IMPROVEMENT_HISTORY_SHEET_NAME);
  if (!sheet) {
    throw new Error("'" + IMPROVEMENT_HISTORY_SHEET_NAME + "' 시트를 찾을 수 없습니다.");
  }
  if (rowIndex > sheet.getLastRow()) {
    throw new Error("시트 범위를 벗어난 행입니다: " + rowIndex);
  }

  const fileName = String(body.fileName || "upload");
  const mimeType = String(body.mimeType || "image/jpeg");
  const bytes = Utilities.base64Decode(base64);
  const blob = Utilities.newBlob(bytes, mimeType, fileName);

  const folder = getOrCreateImprovementImageFolder_();
  const file = folder.createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  const url = file.getUrl();

  sheet.getRange(rowIndex, IMPROVEMENT_HISTORY_IMAGE_COLUMN).setValue(url);

  return { ok: true, url: url, rowIndex: rowIndex };
}


/**************************************************************
 * "개선대책서" 버튼(발행이력 표)의 라이트박스 "삭제" 버튼 — 이미지 열을
 * 비웁니다(그 값이 이 파일이 올린 드라이브 링크면 휴지통으로 보냄,
 * daily-recovery-accumulate-webapp.gs의 deleteRecoveryImageAction_과 같은
 * 방식). "완결구분"은 이제 사진과 무관한 별도 버튼 상태라 건드리지 않습니다.
 **************************************************************/
function driveFileIdFromImprovementUrl_(url) {
  const text = String(url || "");
  const match = text.match(/\/file\/d\/([a-zA-Z0-9_-]+)/) ||
    text.match(/[?&]id=([a-zA-Z0-9_-]+)/) ||
    text.match(/\/d\/([a-zA-Z0-9_-]+)/);
  return match ? match[1] : "";
}

function deleteImprovementHistoryImageAction_(body) {
  const rowIndex = Number(body.rowIndex);

  if (!rowIndex || rowIndex < 2) {
    throw new Error("rowIndex가 올바르지 않습니다.");
  }

  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(IMPROVEMENT_HISTORY_SHEET_NAME);
  if (!sheet) {
    throw new Error("'" + IMPROVEMENT_HISTORY_SHEET_NAME + "' 시트를 찾을 수 없습니다.");
  }
  if (rowIndex > sheet.getLastRow()) {
    throw new Error("시트 범위를 벗어난 행입니다: " + rowIndex);
  }

  const cell = sheet.getRange(rowIndex, IMPROVEMENT_HISTORY_IMAGE_COLUMN);
  const existingUrl = String(cell.getValue() || "");
  cell.setValue("");

  const fileId = driveFileIdFromImprovementUrl_(existingUrl);
  if (fileId) {
    try {
      DriveApp.getFileById(fileId).setTrashed(true);
    } catch (ignore) {
      // 이미 지워졌거나 접근 권한이 없으면 셀만 비운 채로 넘어갑니다.
    }
  }

  return { ok: true, rowIndex: rowIndex };
}


/**************************************************************
 * "개선대책서" 버튼(발행이력 표)의 "완결구분" 칸 토글 버튼(2026-12-31
 * 요청) — "미회수"(기본, 노란색)와 "회수완료"(빨간색)를 클릭할 때마다
 * 서로 바꿉니다. status를 명시적으로 안 보내면 현재 셀 값을 보고
 * 반대 상태로 뒤집습니다(화면에서 보내는 값과 항상 같게 유지).
 **************************************************************/
function setImprovementHistoryStatusAction_(body) {
  const rowIndex = Number(body.rowIndex);

  if (!rowIndex || rowIndex < 2) {
    throw new Error("rowIndex가 올바르지 않습니다.");
  }

  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(IMPROVEMENT_HISTORY_SHEET_NAME);
  if (!sheet) {
    throw new Error("'" + IMPROVEMENT_HISTORY_SHEET_NAME + "' 시트를 찾을 수 없습니다.");
  }
  if (rowIndex > sheet.getLastRow()) {
    throw new Error("시트 범위를 벗어난 행입니다: " + rowIndex);
  }

  const cell = sheet.getRange(rowIndex, IMPROVEMENT_HISTORY_STATUS_COLUMN);
  const requestedStatus = String(body.status || "");
  const nextStatus = requestedStatus === IMPROVEMENT_HISTORY_STATUS_DONE
    ? IMPROVEMENT_HISTORY_STATUS_DONE
    : (requestedStatus === IMPROVEMENT_HISTORY_STATUS_DEFAULT
      ? IMPROVEMENT_HISTORY_STATUS_DEFAULT
      : (String(cell.getValue() || "") === IMPROVEMENT_HISTORY_STATUS_DONE
        ? IMPROVEMENT_HISTORY_STATUS_DEFAULT
        : IMPROVEMENT_HISTORY_STATUS_DONE));

  cell.setValue(nextStatus);

  return { ok: true, rowIndex: rowIndex, status: nextStatus };
}


/**************************************************************
 * "개선대책서" 버튼(발행이력 표)의 "삭제" 버튼 — 체크한 행들을
 * "발행이력" 시트에서 지웁니다. 행에 사진이 붙어있으면 지우기 전에
 * 그 드라이브 파일도 같이 휴지통으로 보냅니다(고아 파일 방지). 뒤쪽
 * 행부터 지워야 앞행 삭제로 인한 행 번호 밀림이 없습니다.
 **************************************************************/
function deleteImprovementHistoryRowsAction_(rowIndexes) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(IMPROVEMENT_HISTORY_SHEET_NAME);
  if (!sheet) {
    throw new Error("'" + IMPROVEMENT_HISTORY_SHEET_NAME + "' 시트를 찾을 수 없습니다.");
  }

  const lastRow = sheet.getLastRow();
  const validRows = (rowIndexes || [])
    .map(Number)
    .filter(function(rowIndex) { return rowIndex >= 2 && rowIndex <= lastRow; })
    .sort(function(a, b) { return b - a; });

  validRows.forEach(function(rowIndex) {
    const imageUrl = String(sheet.getRange(rowIndex, IMPROVEMENT_HISTORY_IMAGE_COLUMN).getValue() || "");
    const fileId = driveFileIdFromImprovementUrl_(imageUrl);

    if (fileId) {
      try {
        DriveApp.getFileById(fileId).setTrashed(true);
      } catch (ignore) {
        // 이미 지워졌거나 접근 권한이 없으면 무시하고 행만 지웁니다.
      }
    }

    sheet.deleteRow(rowIndex);
  });

  return { ok: true, deletedCount: validRows.length };
}


/**************************************************************
 * 순번 값을 2자리 0채움 문자열로 맞춥니다. 회의자료 시트의 순번 열이
 * 실제로는 숫자(1, 2, 3...)로 저장되어 있고 화면에만 "00" 서식으로
 * 0을 채워 보여주는 경우, 화면(대시보드)이 읽어오는 값도 숫자 그대로
 * (1)만 받게 되므로 여기서 직접 0을 채워줍니다. 이미 "01"처럼
 * 2자리인 값이나 숫자가 아닌 값은 그대로 둡니다(daily-receipt-status-
 * webapp.gs의 padSequenceValue_와 동일 로직 — 별도 Apps Script
 * 프로젝트라 그대로 복사해 둠).
 **************************************************************/
function padSequenceValue_(value) {
  if (value === null || value === undefined || value === "") return value;
  const text = String(value).trim();
  if (!/^\d+$/.test(text)) return value;
  return text.length < 2 ? ("0" + text) : text;
}


/**************************************************************
 * "yyyy-MM-dd"(또는 그 앞부분이 그 형식인) 문자열에 일 단위로 날짜를
 * 더하거나 뺀 뒤, 다시 "yyyy-MM-dd" 문자열로 돌려줍니다. 형식이 아니면
 * 빈 문자열을 돌려줍니다(재발행 때 접수일자-1일로 발생일을 계산하는 데
 * 씁니다 — generateImprovementSheetsCore_ 참고).
 **************************************************************/
function shiftDateText_(dateText, deltaDays) {
  const match = String(dateText || "").match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (!match) return "";
  const date = new Date(Date.UTC(Number(match[1]), Number(match[2]) - 1, Number(match[3])));
  date.setUTCDate(date.getUTCDate() + deltaDays);
  return Utilities.formatDate(date, "Asia/Seoul", "yyyy-MM-dd");
}


/**************************************************************
 * sheet 하나만 담은 임시 스프레드시트를 만들어 xlsx로 내보낸 뒤 base64
 * 문자열을 돌려주고, 임시 파일은 바로 휴지통으로 보냅니다(/export
 * 엔드포인트는 format=xlsx일 때 gid로 시트 하나만 골라 내보내는 것을
 * 지원하지 않아서, 시트를 복사한 임시 파일을 통해 우회합니다).
 **************************************************************/
// 개선대책서 건당 다운로드 파일의 인쇄 영역(B1:U25, 가로 한 페이지
// 맞춤)을 고정하는 값 — 구글시트의 "인쇄 설정"(배율/인쇄 영역)은
// Apps Script로 읽거나 쓸 수 없는 값이라, 시트를 복사해서 내보낸
// xlsx 파일의 OOXML(xl/worksheets, xl/workbook.xml)을 직접 고쳐
// 써넣는 방식으로 강제 적용합니다(applyImprovementPrintSetup_ 참고).
const IMPROVEMENT_PRINT_AREA_A1 = "$B$1:$U$25";

function exportSingleSheetAsXlsxBase64_(sheet) {
  const tempSs = SpreadsheetApp.create("임시_" + sheet.getName() + "_" + new Date().getTime());
  const tempFile = DriveApp.getFileById(tempSs.getId());

  try {
    const copied = sheet.copyTo(tempSs);
    copied.setName(sheet.getName());

    tempSs.getSheets().forEach(function(s) {
      if (s.getSheetId() !== copied.getSheetId()) tempSs.deleteSheet(s);
    });

    SpreadsheetApp.flush();

    const xlsxBytes = fetchSpreadsheetXlsxBytes_(tempSs.getId());
    const fixedBytes = applyImprovementPrintSetup_(xlsxBytes, copied.getName());
    return Utilities.base64Encode(fixedBytes);
  } finally {
    tempFile.setTrashed(true);
  }
}


/**************************************************************
 * 내보낸 xlsx(zip) 안의 xl/workbook.xml과 xl/worksheets/sheetN.xml을
 * 직접 고쳐서, 인쇄 영역을 IMPROVEMENT_PRINT_AREA_A1로, 페이지는
 * 가로 방향 + 가로/세로 한 페이지 맞춤으로 고정합니다. 이 파일은
 * exportSingleSheetAsXlsxBase64_에서 만든, 시트가 딱 하나뿐인 임시
 * 워크북이라는 전제로 동작합니다(localSheetId="0" 고정).
 *
 * 혹시 내부 구조가 예상과 달라 실패하더라도(구글 쪽 내보내기 형식이
 * 바뀌는 경우 등) 원본 xlsx를 그대로 돌려줘서, 이 기능 때문에 다운로드
 * 자체가 깨지는 일은 없게 합니다.
 **************************************************************/
function applyImprovementPrintSetup_(xlsxBytes, sheetName) {
  try {
    const zipBlob = Utilities.newBlob(xlsxBytes, "application/zip", "temp.xlsx");
    const entries = Utilities.unzip(zipBlob);

    const sheetEntryIndex = entries.findIndex(function(entry) {
      return /^xl\/worksheets\/sheet\d+\.xml$/.test(entry.getName());
    });
    const workbookEntryIndex = entries.findIndex(function(entry) {
      return entry.getName() === "xl/workbook.xml";
    });
    if (sheetEntryIndex === -1 || workbookEntryIndex === -1) return xlsxBytes;

    const ns = XmlService.getNamespace("http://schemas.openxmlformats.org/spreadsheetml/2006/main");

    // --- xl/worksheets/sheetN.xml: sheetPr/pageSetUpPr + pageSetup ---
    const sheetXmlName = entries[sheetEntryIndex].getName();
    const sheetDoc = XmlService.parse(entries[sheetEntryIndex].getDataAsString("UTF-8"));
    const worksheetEl = sheetDoc.getRootElement();

    const sheetChildOrder = [
      "sheetPr", "dimension", "sheetViews", "sheetFormatPr", "cols", "sheetData",
      "sheetCalcPr", "sheetProtection", "protectedRanges", "scenarios", "autoFilter",
      "sortState", "dataConsolidate", "customSheetViews", "mergeCells", "phoneticPr",
      "conditionalFormatting", "dataValidations", "hyperlinks", "printOptions",
      "pageMargins", "pageSetup", "headerFooter", "rowBreaks", "colBreaks",
      "customProperties", "cellWatches", "ignoredErrors", "smartTags", "drawing",
      "legacyDrawing", "legacyDrawingHF", "picture", "oleObjects", "controls",
      "webPublishItems", "tableParts", "extLst"
    ];

    let sheetPrEl = worksheetEl.getChild("sheetPr", ns);
    if (!sheetPrEl) {
      sheetPrEl = XmlService.createElement("sheetPr", ns);
      insertXmlChildInOrder_(worksheetEl, sheetPrEl, "sheetPr", sheetChildOrder, ns);
    }
    let pageSetUpPrEl = sheetPrEl.getChild("pageSetUpPr", ns);
    if (!pageSetUpPrEl) {
      pageSetUpPrEl = XmlService.createElement("pageSetUpPr", ns);
      sheetPrEl.addContent(pageSetUpPrEl);
    }
    pageSetUpPrEl.setAttribute("fitToPage", "1");

    let pageSetupEl = worksheetEl.getChild("pageSetup", ns);
    if (!pageSetupEl) {
      pageSetupEl = XmlService.createElement("pageSetup", ns);
      insertXmlChildInOrder_(worksheetEl, pageSetupEl, "pageSetup", sheetChildOrder, ns);
    }
    pageSetupEl.setAttribute("orientation", "landscape");
    pageSetupEl.setAttribute("fitToWidth", "1");
    pageSetupEl.setAttribute("fitToHeight", "1");
    pageSetupEl.removeAttribute("scale");

    const newSheetXml = XmlService.getRawFormat().format(sheetDoc);

    // --- xl/workbook.xml: definedNames에 _xlnm.Print_Area 추가 ---
    const workbookDoc = XmlService.parse(entries[workbookEntryIndex].getDataAsString("UTF-8"));
    const workbookEl = workbookDoc.getRootElement();

    const workbookChildOrder = [
      "fileVersion", "fileSharing", "workbookPr", "workbookProtection", "bookViews",
      "sheets", "functionGroups", "externalReferences", "definedNames", "calcPr",
      "oleSize", "customWorkbookViews", "pivotCaches", "smartTagPr", "smartTagTypes",
      "webPublishing", "fileRecoveryPr", "webPublishObjects", "extLst"
    ];

    let definedNamesEl = workbookEl.getChild("definedNames", ns);
    if (!definedNamesEl) {
      definedNamesEl = XmlService.createElement("definedNames", ns);
      insertXmlChildInOrder_(workbookEl, definedNamesEl, "definedNames", workbookChildOrder, ns);
    }

    const quotedSheetName = "'" + String(sheetName).replace(/'/g, "''") + "'";
    const printAreaNameEl = XmlService.createElement("definedName", ns)
      .setAttribute("name", "_xlnm.Print_Area")
      .setAttribute("localSheetId", "0")
      .setText(quotedSheetName + "!" + IMPROVEMENT_PRINT_AREA_A1);
    definedNamesEl.addContent(printAreaNameEl);

    const newWorkbookXml = XmlService.getRawFormat().format(workbookDoc);

    const newEntries = entries.map(function(entry, idx) {
      if (idx === sheetEntryIndex) return Utilities.newBlob(newSheetXml, "application/xml", sheetXmlName);
      if (idx === workbookEntryIndex) return Utilities.newBlob(newWorkbookXml, "application/xml", "xl/workbook.xml");
      return entry;
    });

    return Utilities.zip(newEntries, "fixed.xlsx").getBytes();
  } catch (error) {
    return xlsxBytes;
  }
}


/**************************************************************
 * parentEl의 자식들 중, orderList 기준으로 newChildName보다 뒤에
 * 와야 하는 첫 번째 자식 바로 앞에 newChildEl을 끼워 넣습니다(그런
 * 자식이 없으면 맨 뒤에 추가) — OOXML 스키마가 요구하는 자식 순서를
 * 지키기 위한 범용 헬퍼입니다.
 **************************************************************/
function insertXmlChildInOrder_(parentEl, newChildEl, newChildName, orderList, ns) {
  const newChildPos = orderList.indexOf(newChildName);
  const children = parentEl.getChildren();

  for (let i = 0; i < children.length; i++) {
    const childPos = orderList.indexOf(children[i].getName());
    if (childPos > newChildPos) {
      parentEl.addContent(i, newChildEl);
      return;
    }
  }
  parentEl.addContent(newChildEl);
}


/**************************************************************
 * 스프레드시트 ID로 xlsx 내보내기 → 원본 바이트 배열로 반환
 * (이 스크립트 자신의 OAuth 토큰으로 export 엔드포인트를 호출합니다)
 **************************************************************/
function fetchSpreadsheetXlsxBytes_(spreadsheetId) {
  const url = "https://docs.google.com/spreadsheets/d/" + spreadsheetId + "/export?format=xlsx";

  const response = UrlFetchApp.fetch(url, {
    headers: { Authorization: "Bearer " + ScriptApp.getOAuthToken() },
    muteHttpExceptions: true
  });

  if (response.getResponseCode() !== 200) {
    throw new Error("엑셀 내보내기에 실패했습니다 (" + response.getResponseCode() + ")");
  }

  return response.getBlob().getBytes();
}


/**************************************************************
 * 파일명에 쓸 수 없는 문자(\ / : * ? " < > |)를 "_"로 바꿉니다.
 **************************************************************/
function sanitizeFileNamePart_(text) {
  return String(text).replace(/[\\/:*?"<>|]/g, "_");
}


/**************************************************************
 * sheet 안에서 label 글자가 정확히 들어있는 셀을 찾아, 그 라벨 칸
 * 바로 오른쪽(라벨이 병합 셀이면 병합 범위가 끝나는 바로 다음 열)에
 * 있는 칸을 돌려줍니다. 라벨을 못 찾으면 null을 돌려줍니다.
 **************************************************************/
function findLabelValueCell_(sheet, label) {
  const found = sheet.createTextFinder(label).matchEntireCell(true).findNext();
  if (!found) return null;

  let column = found.getColumn();
  let numColumns = 1;

  const mergedRanges = found.getMergedRanges();
  if (mergedRanges.length) {
    column = mergedRanges[0].getColumn();
    numColumns = mergedRanges[0].getNumColumns();
  }

  return sheet.getRange(found.getRow(), column + numColumns);
}


/**************************************************************
 * sheet 이름 또는 gid로 시트를 찾습니다. 둘 다 없으면 첫 번째 탭을
 * 씁니다. 못 찾으면 에러를 던집니다.
 **************************************************************/
function resolveSheet_(sheetName, gidParam) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  if (sheetName) {
    const sheet = ss.getSheetByName(sheetName);
    if (!sheet) throw new Error("'" + sheetName + "' 시트를 찾을 수 없습니다.");
    return sheet;
  }

  const sheets = ss.getSheets();

  if (gidParam !== undefined && gidParam !== null && gidParam !== "") {
    const gid = Number(gidParam);

    for (let i = 0; i < sheets.length; i++) {
      if (sheets[i].getSheetId() === gid) return sheets[i];
    }

    throw new Error("gid " + gid + "에 해당하는 시트를 찾을 수 없습니다.");
  }

  if (!sheets.length) {
    throw new Error("이 스프레드시트에 시트가 없습니다.");
  }

  return sheets[0];
}


/**************************************************************
 * 이 스프레드시트의 모든 탭 이름 + gid + 대략적인 크기 목록
 **************************************************************/
function listSheetsInfo_() {
  return SpreadsheetApp.getActiveSpreadsheet().getSheets().map(function(sheet) {
    return {
      name: sheet.getName(),
      gid: sheet.getSheetId(),
      lastRow: sheet.getLastRow(),
      lastColumn: sheet.getLastColumn()
    };
  });
}


/**************************************************************
 * 시트 전체를 header + 행 배열(rowIndex 포함)로 반환합니다.
 * 1행을 헤더로 봅니다. 데이터가 없으면 빈 결과를 반환합니다.
 **************************************************************/
function readSheetObject_(sheet) {
  const lastRow = sheet.getLastRow();
  const lastColumn = sheet.getLastColumn();

  if (lastRow < 1 || lastColumn < 1) {
    return { sheet: sheet.getName(), gid: sheet.getSheetId(), header: [], rows: [] };
  }

  const values = sheet.getRange(1, 1, lastRow, lastColumn).getValues();
  const header = values[0];
  const rows = [];

  for (let i = 1; i < values.length; i++) {
    rows.push({ rowIndex: i + 1, values: values[i] });
  }

  return { sheet: sheet.getName(), gid: sheet.getSheetId(), header: header, rows: rows };
}


/**************************************************************
 * 화면에서 수정한 행을 저장합니다.
 *
 * rows: [{ rowIndex, loaded: [...], values: [...] }]
 * - loaded: 화면이 불러왔을 때의 원래 값(저장 직전 실시간 값과 비교용)
 * - values: 화면에서 수정한 최종 값
 *
 * 저장 직전 시트의 실제 값이 loaded와 다르면(다른 곳에서 먼저 수정된
 * 경우) 그 행은 덮어쓰지 않고 충돌로 표시합니다. 저장 후 최신
 * header/rows와 함께 conflicts(rowIndex 목록), updatedCount를
 * 반환합니다.
 **************************************************************/
function saveRowsAction_(sheet, rows) {
  const lastColumn = sheet.getLastColumn();
  const lastRow = sheet.getLastRow();
  const conflicts = [];
  let updatedCount = 0;

  rows.forEach(function(row) {
    const rowIndex = Number(row.rowIndex);

    // rowIndex가 1(헤더 행)이거나 시트 범위를 벗어나면 저장하지 않고
    // 충돌로 표시합니다(잘못된 요청이 헤더 행을 조용히 덮어쓰는 것을 방지).
    if (!rowIndex || rowIndex < 2 || rowIndex > lastRow) {
      conflicts.push(rowIndex);
      return;
    }

    const currentValues = sheet.getRange(rowIndex, 1, 1, lastColumn).getValues()[0];
    const loaded = row.loaded || [];

    const matchesLoaded = currentValues.every(function(cell, idx) {
      return normalizeText_(cell) === normalizeText_(loaded[idx]);
    });

    if (!matchesLoaded) {
      conflicts.push(rowIndex);
      return;
    }

    const newValues = normalizeRowLength_(row.values || [], lastColumn);
    sheet.getRange(rowIndex, 1, 1, lastColumn).setValues([newValues]);
    updatedCount++;
  });

  const latest = readSheetObject_(sheet);

  return {
    sheet: latest.sheet,
    gid: latest.gid,
    header: latest.header,
    rows: latest.rows,
    conflicts: conflicts,
    updatedCount: updatedCount
  };
}


/**************************************************************
 * 이 스프레드시트 파일 자체를 통째로 xlsx로 내보냅니다(모든 시트
 * 포함). base64로 인코딩해서 돌려주면 화면에서 파일로 저장합니다.
 **************************************************************/
function exportFullWorkbookAction_() {
  const spreadsheetId = SpreadsheetApp.getActiveSpreadsheet().getId();
  const base64 = exportSpreadsheetAsXlsxBase64_(spreadsheetId);
  const fileName = SpreadsheetApp.getActiveSpreadsheet().getName() + "_" +
    Utilities.formatDate(new Date(), "Asia/Seoul", "yyyyMMdd_HHmm") + ".xlsx";

  return { ok: true, fileName: fileName, base64: base64 };
}


/**************************************************************
 * 스프레드시트 ID로 xlsx 내보내기 → base64 문자열로 반환
 * (이 스크립트 자신의 OAuth 토큰으로 export 엔드포인트를 호출합니다)
 **************************************************************/
function exportSpreadsheetAsXlsxBase64_(spreadsheetId) {
  return Utilities.base64Encode(fetchSpreadsheetXlsxBytes_(spreadsheetId));
}


// 날짜 셀 값은 문자열로 써도 시트가 자동으로 Date로 바꿔버리는 경우가
// 있어서, 서버가 다시 읽은 값(Date 객체)과 화면이 처음 받았던 값(JSON으로
// 직렬화된 날짜 문자열)의 표현이 서로 달라져 저장 시 "충돌"로 잘못
// 감지되는 문제가 있었습니다. 그래서 Date 객체와, Date가 JSON
// 직렬화될 때 나오는 ISO 형식 문자열은 모두 "yyyy-MM-dd"로 맞춰서
// 비교합니다.
function normalizeText_(value) {
  if (value instanceof Date) {
    return Utilities.formatDate(value, "Asia/Seoul", "yyyy-MM-dd");
  }
  const text = String(value === null || value === undefined ? "" : value).trim();
  const isoDateMatch = text.match(/^(\d{4}-\d{2}-\d{2})T\d{2}:\d{2}:\d{2}/);
  if (isoDateMatch) return isoDateMatch[1];
  return text;
}


function normalizeRowLength_(row, targetColumnCount) {
  const result = row.slice(0, targetColumnCount);

  while (result.length < targetColumnCount) {
    result.push("");
  }

  return result;
}


function jsonOutput_(payload) {
  return ContentService
    .createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
}
