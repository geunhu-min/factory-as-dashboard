/**************************************************************
 * "회수데이터"(주간업무 회수누적 원본데이터) 스프레드시트 조회/편집용
 * Web App
 *
 * 배포 위치
 * ------------------------------------------------------------
 * 이 파일은 "회수데이터"(주간업무 회수누적 원본데이터) 스프레드시트의
 * 확장 프로그램 > Apps Script 프로젝트에 추가합니다(다른 파일과
 * 마찬가지로 그 스프레드시트에 바인딩된 스크립트라, 이 파일 안에서는
 * 스프레드시트 ID를 몰라도 SpreadsheetApp.getActiveSpreadsheet()로
 * 항상 그 파일 자신을 가리킵니다).
 *
 * 하는 일
 * ------------------------------------------------------------
 * 아직 이 시트의 실제 탭 구조/열 이름이나 "회수데이터 누적저장" 버튼이
 * 정확히 어떤 로직으로 누적해야 하는지 정해지지 않은 상태라, 우선
 * 일반적인 조회/편집/내보내기와 스프레드시트 열기만 되는 뼈대만
 * 만들어뒀습니다(daily-packaging-webapp.gs와 같은 방식). 대시보드의
 * "회수데이터 누적저장" 버튼은 지금은 action="spreadsheetUrl"만 써서
 * 이 스프레드시트를 새 탭으로 여는 데만 씁니다 — 실제 누적 저장 로직은
 * 나중에 별도로 요청받으면 채워 넣을 예정입니다.
 *
 * - doGet action="sheets": 이 파일의 모든 탭 이름 + gid + 행/열 수 목록
 *   (어떤 탭을 볼지 고르기 전에, 구조 파악용으로 먼저 호출)
 * - doGet action="read" (기본값): 탭 하나를 header + rows로 반환합니다.
 *   sheet 파라미터(탭 이름) 또는 gid 파라미터로 지정, 둘 다 없으면
 *   첫 번째 탭을 씁니다. 1행을 헤더로 보고 그 아래부터 데이터 행으로
 *   취급합니다(병합 셀이 있으면 병합된 첫 칸에만 값이 들어오고
 *   나머지는 빈 값으로 옵니다).
 * - doGet action="spreadsheetUrl": 이 스프레드시트의 편집 URL을
 *   반환합니다("회수데이터 누적저장" 버튼이 새 탭에서 열 때 씀 —
 *   화면 쪽에는 스프레드시트 ID를 저장해두지 않으므로 매번 물어봄).
 * - doPost action="save": 화면에서 수정한 행을 저장합니다. 행마다
 *   loaded(불러왔을 때 값)와 values(수정한 값)를 같이 보내면, 저장
 *   직전 시트의 실제 값과 loaded를 비교해서 그 사이에 다른 곳에서
 *   먼저 바뀐 행은 충돌로 보고 덮어쓰지 않습니다(그 행은 최신 값
 *   그대로 돌려줌). 응답에 최신 header/rows/conflicts/updatedCount를
 *   담아 돌려주므로, 화면은 그 값으로 다시 그리면 됩니다.
 * - doPost action="exportFull": 이 스프레드시트 파일 전체(모든 시트)를
 *   xlsx로 내보내 base64로 반환합니다(범용 백업용, 화면 버튼과는
 *   아직 연결되어 있지 않음).
 * - doGet action="recoveryStatus": [신규] "일일업무 > 일일회수현황 >
 *   회수현황" 버튼 전용. "회수누적" 탭에서 회수 날짜/문서번호/품명/
 *   색상/부적합내역/포장라인·원인공정/고객명 7개 열을 헤더 이름으로
 *   찾아 뽑고, 이미지는 헤더와 무관하게 Q열(17번째 열) 값을 그대로
 *   돌려줍니다.
 * - doPost action="uploadRecoveryImage": [신규] 위 "회수현황" 표의
 *   "추가" 버튼에서 사진 파일을 직접 선택했을 때 전용. body에
 *   rowIndex/fileName/mimeType/base64를 담아 보내면, 드라이브 폴더
 *   ("회수현황_사진첨부", 없으면 자동 생성)에 저장하고 "링크 있는
 *   사람 모두 보기" 권한을 준 뒤, 그 링크를 "회수누적" 탭의 Q열에
 *   바로 씁니다(다른 사람도 그 링크로 사진을 볼 수 있음).
 * - doPost action="deleteRecoveryImage": [신규] "회수현황" 표의 라이트박스
 *   "삭제" 버튼 전용. body의 rowIndex로 Q열 값을 비우고, 그 값이 이
 *   파일이 올린 드라이브 링크면 휴지통으로 보냅니다.
 * - doPost action="queryRecoveryDefectPhotos": [신규] "일일업무 > 일일회수현황 >
 *   하자사진다운로드" 버튼 전용. body에 startDate/endDate("yyyy-MM-dd"),
 *   lines(포장라인/원인공정 접두어 배열, 빈 배열이면 전체 — 여러 개 고르면
 *   그 중 하나로 시작하는 행이면 포함), detailTypes(현상분류 허용 값 배열,
 *   예 ["외관","포장","가공"])를 담아 보내면, "회수누적" 탭에서 그 조건 +
 *   사진(Q열)이 있는 행만 모아 JSON으로 반환합니다(엑셀 생성/사진 삽입은
 *   하지 않음 — 화면이 이 결과를 "회수사진" 스프레드시트 전용 웹앱으로
 *   다시 보내서 처리합니다).
 *
 * 배포 방법
 * ------------------------------------------------------------
 * 1. "회수데이터"(주간업무 회수누적 원본데이터) 스프레드시트 >
 *    확장 프로그램 > Apps Script에 이 파일 추가
 * 2. 배포 > 새 배포 > 유형: 웹 앱, 실행 계정: 나, 액세스 권한: 필요 범위
 * 3. 배포 후 나오는 웹 앱 URL을 대시보드의 "일일업무" 페이지 >
 *    "일일현황관리 데이터" > "상세" > "회수데이터 연결"에 입력
 * 4. UrlFetchApp/DriveApp을 처음 쓰는 경우(exportFull) 권한 재승인이
 *    필요할 수 있습니다. 함수 선택 드롭다운에서 testAuth를 선택해 한
 *    번 실행하고 동의 화면을 통과한 뒤 다시 배포하세요.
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

  const tempFile = DriveApp.createFile("회수데이터_권한테스트_임시파일.txt", "test");
  tempFile.setTrashed(true);
}


/**************************************************************
 * 스프레드시트를 열 때 메뉴 표시줄에 "이동" 메뉴를 추가합니다.
 * 예전 파일에는 이 메뉴가 onOpen으로 만들어져 있었는데, 새
 * 파일로 옮길 때 스크립트 프로젝트가 새로 시작되면서 같이 안
 * 넘어와서 메뉴 자체가 사라져 보였던 것입니다. 이 함수를 저장한
 * 뒤 스프레드시트를 새로고침하면 메뉴 표시줄에 다시 나타납니다.
 **************************************************************/
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('이동')
    .addItem('마지막 행 다음 C열로 이동', 'moveToNextRowColumnC')
    .addToUi();
}


/**************************************************************
 * "이동" 메뉴용 매크로 — 예전 파일에서 매크로 기록으로 만들어져
 * 있던 것이라 새 파일로 옮길 때 같이 안 넘어와서 새로 만든
 * 함수입니다. 현재 보고 있는 시트에서 값이 있는 맨 마지막 행 바로
 * 아래, C열 칸으로 이동(선택)합니다.
 **************************************************************/
function moveToNextRowColumnC() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  const nextRow = sheet.getLastRow() + 1;
  sheet.getRange(nextRow, 3).activate();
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

    if (action === "recoveryStatus") {
      return jsonOutput_(recoveryStatusAction_());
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

    if (action === "uploadRecoveryImage") {
      return jsonOutput_(uploadRecoveryImageAction_(body));
    }

    if (action === "deleteRecoveryImage") {
      return jsonOutput_(deleteRecoveryImageAction_(body));
    }

    if (action === "exportFull") {
      return jsonOutput_(exportFullWorkbookAction_());
    }

    if (action === "queryRecoveryDefectPhotos") {
      return jsonOutput_(queryRecoveryDefectPhotosAction_(body.startDate, body.endDate, body.lines, body.detailTypes));
    }

    if (action === "archiveOldMonthlySheets") {
      return jsonOutput_(archiveOldMonthlySheetsAction_());
    }

    if (action === "deleteArchivedOldMonthlySheets") {
      return jsonOutput_(deleteArchivedOldMonthlySheetsAction_());
    }

    if (action === "deleteSheetByName") {
      return jsonOutput_(deleteSheetByNameAction_(body.sheetName));
    }

    if (action === "migrateAllSheetsToNewSpreadsheet") {
      return jsonOutput_(migrateAllSheetsToNewSpreadsheetAction_());
    }

    return jsonOutput_({ error: "알 수 없는 action입니다: " + action });
  } catch (error) {
    return jsonOutput_({ error: error.message });
  }
}


// "일일업무 > 일일회수현황 > 회수현황" 버튼 전용. 이 탭에서 7개 열을
// 헤더 이름으로 찾아 보여주고, 이미지는 헤더 이름과 무관하게 Q열
// (고정 위치)을 그대로 씁니다.
const RECOVERY_STATUS_SHEET_NAME = "회수누적";
const RECOVERY_STATUS_COLUMN_LABELS = [
  "회수 날짜", "문서번호", "품명", "색상", "부적합내역", "포장라인/원인공정", "고객명"
];
const RECOVERY_STATUS_IMAGE_COLUMN = 17; // Q열(1-based)
// "하자사진다운로드" 필터 전용 — 외관/포장/가공 체크박스는 "현상분류" 열
// (값이 정확히 "외관"/"포장"/"가공")을 봅니다. "이의제기"는 현상분류가
// "취급"이나 "감성"인 건이라, 이 체크박스들에서 애초에 선택하지 않으면
// 자연히 제외되므로 별도 제외 로직은 두지 않습니다.
const RECOVERY_STATUS_DETAIL_TYPE_LABEL = "현상분류";


// "회수 날짜" 열이 실제 Date 값이면 JSON으로 내보낼 때 UTC ISO 문자열
// ("2026-10-05T15:00:00.000Z")로 바뀌어, 한국 날짜 10/6이 전날인 10/5로
// 잘못 보이는 문제가 있었습니다(이 프로젝트의 다른 웹앱들과 같은
// 종류의 버그 — 날짜는 항상 Asia/Seoul 기준 "yyyy-MM-dd" 문자열로
// 맞춰서 돌려줘야 합니다). 실제 Date는 포맷해서, 시간이 포함된 ISO
// 문자열은 다시 Date로 해석해 포맷해서, 시간 없는 "yyyy-mm-dd" 문자열은
// 그대로 그 부분만 뽑아서 돌려줍니다.
function formatRecoveryDateValue_(value) {
  if (value instanceof Date) {
    return Utilities.formatDate(value, "Asia/Seoul", "yyyy-MM-dd");
  }

  const text = String(value === null || value === undefined ? "" : value).trim();
  if (!text) return "";

  if (/^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}/.test(text)) {
    return Utilities.formatDate(new Date(text), "Asia/Seoul", "yyyy-MM-dd");
  }

  const dateOnlyMatch = text.match(/^\d{4}-\d{2}-\d{2}/);
  return dateOnlyMatch ? dateOnlyMatch[0] : text;
}


/**************************************************************
 * "회수현황" 표 전용 — "회수누적" 탭에서 RECOVERY_STATUS_COLUMN_LABELS
 * 7개 열을 헤더 이름으로 찾아 뽑고, 이미지는 Q열(RECOVERY_STATUS_
 * IMAGE_COLUMN, 헤더 이름과 무관한 고정 위치) 값을 그대로 돌려줍니다.
 * 7개 값과 이미지 값이 전부 빈 행은 건너뜁니다. rowIndex를 같이
 * 돌려줘서, "추가" 업로드 시 그 행을 그대로 다시 찾아 Q열에 씁니다.
 **************************************************************/
function recoveryStatusAction_() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(RECOVERY_STATUS_SHEET_NAME);

  if (!sheet) {
    throw new Error("'" + RECOVERY_STATUS_SHEET_NAME + "' 탭을 찾을 수 없습니다.");
  }

  const outputHeader = RECOVERY_STATUS_COLUMN_LABELS.concat(["이미지"]);
  const lastRow = sheet.getLastRow();
  const lastColumn = sheet.getLastColumn();

  if (lastRow < 2 || lastColumn < 1) {
    return { sheet: RECOVERY_STATUS_SHEET_NAME, header: outputHeader, rows: [] };
  }

  const values = sheet.getRange(1, 1, lastRow, lastColumn).getValues();
  const header = values[0];
  const columnIndexes = RECOVERY_STATUS_COLUMN_LABELS.map(function(label) {
    return header.indexOf(label);
  });
  const imageColIndex = RECOVERY_STATUS_IMAGE_COLUMN - 1;
  const dateLabelIndex = RECOVERY_STATUS_COLUMN_LABELS.indexOf("회수 날짜");

  const rows = [];

  for (let i = 1; i < values.length; i++) {
    const sourceRow = values[i];
    const pickedValues = columnIndexes.map(function(idx, labelIdx) {
      if (idx === -1) return "";
      const raw = sourceRow[idx];
      return labelIdx === dateLabelIndex ? formatRecoveryDateValue_(raw) : raw;
    });
    const imageValue = imageColIndex < sourceRow.length ? sourceRow[imageColIndex] : "";

    const isBlankRow = pickedValues.every(function(v) { return normalizeText_(v) === ""; }) &&
      normalizeText_(imageValue) === "";

    if (isBlankRow) continue;

    rows.push({ rowIndex: i + 1, values: pickedValues.concat([imageValue]) });
  }

  return { sheet: RECOVERY_STATUS_SHEET_NAME, header: outputHeader, rows: rows };
}


/**************************************************************
 * "하자사진다운로드" 버튼 전용 — "회수누적" 탭에서 다음 조건을 모두
 * 만족하는 행만 찾아 그 내용(텍스트 + 사진 드라이브 파일ID)을 JSON으로
 * 돌려줍니다(엑셀 생성은 하지 않음 — 화면이 이 결과를 "회수사진"
 * 스프레드시트 전용 웹앱(recovery-photo-export-webapp.gs)에 보내서
 * 시트1에 쓰고 내보내는 건 그쪽이 담당):
 * - 회수 날짜가 startDate~endDate(둘 다 "yyyy-MM-dd") 사이
 * - lines가 비어있지 않으면 포장라인/원인공정이 그 중 하나로 시작
 *   (여러 포장처를 중복 선택할 수 있어서 OR 조건으로 매칭)
 * - 현상분류(RECOVERY_STATUS_DETAIL_TYPE_LABEL)가 detailTypes 배열에 포함
 * - 사진(Q열)이 실제로 있는 행
 * 반환되는 각 행에는 "현상상세" 열 값도 defectDetail로 같이 담아
 * 돌려줍니다(엑셀의 "현상상세" 칸은 이 값을 씁니다 — 부적합내역이
 * 아님. 부적합내역은 defect로 별도로 담아두기만 하고 엑셀에는 안 씀).
 * "로트" 열 값은 lot으로 같이 담아 돌려줍니다(엑셀의 "LOT NO" 칸).
 **************************************************************/
function queryRecoveryDefectPhotosAction_(startDate, endDate, lines, detailTypes) {
  const start = String(startDate || "").trim();
  const end = String(endDate || "").trim();
  if (!/^\d{4}-\d{2}-\d{2}$/.test(start) || !/^\d{4}-\d{2}-\d{2}$/.test(end)) {
    throw new Error("시작일/종료일 형식이 올바르지 않습니다(yyyy-MM-dd).");
  }

  const lineFilters = Array.isArray(lines) ? lines.map(normalizeText_).filter(Boolean) : [];
  const detailFilter = Array.isArray(detailTypes) ? detailTypes.map(normalizeText_).filter(Boolean) : [];

  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(RECOVERY_STATUS_SHEET_NAME);
  if (!sheet) {
    throw new Error("'" + RECOVERY_STATUS_SHEET_NAME + "' 탭을 찾을 수 없습니다.");
  }

  const lastRow = sheet.getLastRow();
  const lastColumn = sheet.getLastColumn();
  if (lastRow < 2 || lastColumn < 1) {
    return { ok: true, rows: [] };
  }

  const values = sheet.getRange(1, 1, lastRow, lastColumn).getValues();
  const header = values[0];

  const idx = {
    date: header.indexOf("회수 날짜"),
    docNo: header.indexOf("문서번호"),
    name: header.indexOf("품명"),
    color: header.indexOf("색상"),
    defect: header.indexOf("부적합내역"),
    line: header.indexOf("포장라인/원인공정"),
    customer: header.indexOf("고객명"),
    detailType: header.indexOf(RECOVERY_STATUS_DETAIL_TYPE_LABEL), // "현상분류"(외관/포장/가공)
    defectDetail: header.indexOf("현상상세"), // 실제 "현상상세" 열(부적합내역과는 다른 열)
    lot: header.indexOf("로트") // 엑셀의 "LOT NO" 칸은 이 열("로트") 값을 씁니다
  };
  const imageColIndex = RECOVERY_STATUS_IMAGE_COLUMN - 1;

  if (idx.detailType === -1) {
    return {
      ok: true,
      rows: [],
      warning: "'" + RECOVERY_STATUS_DETAIL_TYPE_LABEL + "' 열을 '" + RECOVERY_STATUS_SHEET_NAME +
        "' 탭 헤더에서 찾지 못했습니다. 실제 열 이름을 확인해주세요."
    };
  }

  const matched = [];
  for (let i = 1; i < values.length; i++) {
    const row = values[i];
    const dateStr = idx.date === -1 ? "" : formatRecoveryDateValue_(row[idx.date]);
    if (!dateStr || dateStr < start || dateStr > end) continue;

    const lineText = idx.line === -1 ? "" : normalizeText_(row[idx.line]);
    if (lineFilters.length && !lineFilters.some(function(prefix) { return lineText.indexOf(prefix) === 0; })) continue;

    const detailText = normalizeText_(row[idx.detailType]);
    if (detailFilter.length && detailFilter.indexOf(detailText) === -1) continue;

    const imageUrl = imageColIndex < row.length ? normalizeText_(row[imageColIndex]) : "";
    const fileId = driveFileIdFromRecoveryUrl_(imageUrl);
    if (!fileId) continue;

    matched.push({
      date: dateStr,
      docNo: idx.docNo === -1 ? "" : normalizeText_(row[idx.docNo]),
      name: idx.name === -1 ? "" : normalizeText_(row[idx.name]),
      color: idx.color === -1 ? "" : normalizeText_(row[idx.color]),
      defect: idx.defect === -1 ? "" : normalizeText_(row[idx.defect]),
      line: lineText,
      detailType: detailText,
      defectDetail: idx.defectDetail === -1 ? "" : normalizeText_(row[idx.defectDetail]),
      lot: idx.lot === -1 ? "" : normalizeText_(row[idx.lot]),
      customer: idx.customer === -1 ? "" : normalizeText_(row[idx.customer]),
      fileId: fileId
    });
  }

  return { ok: true, rows: matched };
}


/**************************************************************
 * "회수현황" 표의 "추가" 버튼 — 고른 사진 파일을 드라이브 폴더
 * ("회수현황_사진첨부", 없으면 자동 생성)에 저장하고 "링크 있는 사람
 * 모두 보기"로 공유한 뒤, 그 링크를 "회수누적" 탭의 Q열(고정 위치)에
 * 바로 씁니다. rowIndex는 recoveryStatus 응답의 실제 시트 행 번호를
 * 그대로 돌려받아 사용합니다.
 **************************************************************/
function getOrCreateRecoveryImageFolder_() {
  const name = "회수현황_사진첨부";
  const folders = DriveApp.getFoldersByName(name);
  if (folders.hasNext()) return folders.next();
  return DriveApp.createFolder(name);
}

function uploadRecoveryImageAction_(body) {
  const rowIndex = Number(body.rowIndex);
  const base64 = String(body.base64 || "");

  if (!rowIndex || rowIndex < 2) {
    throw new Error("rowIndex가 올바르지 않습니다.");
  }

  if (!base64) {
    throw new Error("업로드할 파일 데이터가 없습니다.");
  }

  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(RECOVERY_STATUS_SHEET_NAME);

  if (!sheet) {
    throw new Error("'" + RECOVERY_STATUS_SHEET_NAME + "' 탭을 찾을 수 없습니다.");
  }

  if (rowIndex > sheet.getLastRow()) {
    throw new Error("시트 범위를 벗어난 행입니다: " + rowIndex);
  }

  const fileName = String(body.fileName || "upload");
  const mimeType = String(body.mimeType || "image/jpeg");
  const bytes = Utilities.base64Decode(base64);
  const blob = Utilities.newBlob(bytes, mimeType, fileName);

  const folder = getOrCreateRecoveryImageFolder_();
  const file = folder.createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  const url = file.getUrl();

  sheet.getRange(rowIndex, RECOVERY_STATUS_IMAGE_COLUMN).setValue(url);

  return { ok: true, url: url, rowIndex: rowIndex };
}


/**************************************************************
 * "회수현황" 표의 라이트박스 "삭제" 버튼 — Q열 값을 비우고, 그 값이
 * 이 파일이 올린 드라이브 링크면(파일 ID를 추출할 수 있으면) 휴지통으로
 * 보냅니다. 이미 지워졌거나 권한이 없는 파일이면(이미 삭제됨 등)
 * 셀만 비우고 조용히 넘어갑니다.
 **************************************************************/
function driveFileIdFromRecoveryUrl_(url) {
  const text = String(url || "");
  const match = text.match(/\/file\/d\/([a-zA-Z0-9_-]+)/) ||
    text.match(/[?&]id=([a-zA-Z0-9_-]+)/) ||
    text.match(/\/d\/([a-zA-Z0-9_-]+)/);
  return match ? match[1] : "";
}

function deleteRecoveryImageAction_(body) {
  const rowIndex = Number(body.rowIndex);

  if (!rowIndex || rowIndex < 2) {
    throw new Error("rowIndex가 올바르지 않습니다.");
  }

  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(RECOVERY_STATUS_SHEET_NAME);

  if (!sheet) {
    throw new Error("'" + RECOVERY_STATUS_SHEET_NAME + "' 탭을 찾을 수 없습니다.");
  }

  if (rowIndex > sheet.getLastRow()) {
    throw new Error("시트 범위를 벗어난 행입니다: " + rowIndex);
  }

  const cell = sheet.getRange(rowIndex, RECOVERY_STATUS_IMAGE_COLUMN);
  const existingUrl = String(cell.getValue() || "");
  cell.setValue("");

  const fileId = driveFileIdFromRecoveryUrl_(existingUrl);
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


// 22~24년 월별 탭 이름 형식(예: "22.01", "24.12")과, 보관용으로
// 새로 만들 스프레드시트 이름. 파일이 탭 57개(22.01~26.09)로 무거워져
// 편집 화면이 안 열리는 문제 때문에, 오래된 3년치를 별도 파일로
// 옮기고 원본에서는 지워서 가볍게 만드는 용도입니다.
const ARCHIVE_SHEET_NAME_PATTERN = /^(22|23|24)\.\d{2}$/;
const ARCHIVE_SPREADSHEET_NAME = "회수데이터_보관용(22~24)";


/**************************************************************
 * 1단계: 22~24년 월별 탭(ARCHIVE_SHEET_NAME_PATTERN에 맞는 이름)을
 * 전부 새 스프레드시트로 복사합니다. 원본은 전혀 건드리지 않습니다
 * (삭제는 이 함수가 하지 않고, 결과를 확인한 뒤 별도로
 * deleteArchivedOldMonthlySheetsAction_을 실행해야 지워집니다).
 * 복사한 탭 이름 목록은 스크립트 속성에 저장해뒀다가 삭제 단계에서
 * 그대로 사용합니다.
 **************************************************************/
function archiveOldMonthlySheetsAction_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const targetSheets = ss.getSheets().filter(function(sheet) {
    return ARCHIVE_SHEET_NAME_PATTERN.test(sheet.getName());
  });

  if (!targetSheets.length) {
    throw new Error("22~24년 형식(YY.MM)의 탭을 찾지 못했습니다.");
  }

  const archiveSs = SpreadsheetApp.create(ARCHIVE_SPREADSHEET_NAME);
  const placeholderSheet = archiveSs.getSheets()[0];

  const copiedNames = [];
  targetSheets.forEach(function(sheet) {
    const copied = sheet.copyTo(archiveSs);
    copied.setName(sheet.getName());
    copiedNames.push(sheet.getName());
  });

  archiveSs.deleteSheet(placeholderSheet);

  PropertiesService.getScriptProperties().setProperties({
    archiveSpreadsheetUrl: archiveSs.getUrl(),
    archivedSheetNames: JSON.stringify(copiedNames)
  });

  return {
    ok: true,
    archiveSpreadsheetUrl: archiveSs.getUrl(),
    archivedSheetNames: copiedNames,
    count: copiedNames.length
  };
}


/**************************************************************
 * 2단계: archiveOldMonthlySheetsAction_이 저장해둔 탭 이름 목록을
 * 원본에서 실제로 삭제합니다(되돌릴 수 없음). 보관용 파일 내용을
 * 먼저 확인한 뒤에만 호출해야 합니다.
 **************************************************************/
function deleteArchivedOldMonthlySheetsAction_() {
  const props = PropertiesService.getScriptProperties();
  const archivedNamesJson = props.getProperty("archivedSheetNames");

  if (!archivedNamesJson) {
    throw new Error("먼저 archiveOldMonthlySheets를 실행해서 보관용 파일을 만들어야 합니다.");
  }

  const archivedNames = JSON.parse(archivedNamesJson);
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const deletedNames = [];

  archivedNames.forEach(function(name) {
    const sheet = ss.getSheetByName(name);
    if (sheet) {
      ss.deleteSheet(sheet);
      deletedNames.push(name);
    }
  });

  return { ok: true, deletedSheetNames: deletedNames, count: deletedNames.length };
}


/**************************************************************
 * 이름으로 지정한 탭 하나를 삭제합니다(되돌릴 수 없음). 이미 없는
 * 이름이면 에러 없이 "이미 없음"으로 응답합니다.
 **************************************************************/
function deleteSheetByNameAction_(sheetName) {
  if (!sheetName) throw new Error("sheetName이 필요합니다.");

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(sheetName);

  if (!sheet) {
    return { ok: true, deleted: false, sheetName: sheetName, message: "'" + sheetName + "' 탭이 이미 없습니다." };
  }

  ss.deleteSheet(sheet);
  return { ok: true, deleted: true, sheetName: sheetName };
}


// 원본 스프레드시트 편집 화면이 안 열려서(구글 쪽 렌더링 문제로 추정,
// 탭 수/데이터 분량을 줄여도 동일) 새 스프레드시트로 통째로 옮기는
// 용도의 이름입니다.
const MIGRATION_SPREADSHEET_NAME = "회수데이터(마이그레이션)";


/**************************************************************
 * 지금 이 스프레드시트에 남아있는 모든 탭을 새 스프레드시트로
 * 통째로 복사합니다(원본은 전혀 건드리지 않음). 새로 만든 파일의
 * URL을 반환합니다 — 그 파일에 별도로 Apps Script를 추가/배포하고,
 * 대시보드 설정(dailyRecoveryAccumulateUrl, recoveryCsvUrl)을 그
 * 파일 기준으로 다시 잡아야 합니다.
 **************************************************************/
function migrateAllSheetsToNewSpreadsheetAction_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sourceSheets = ss.getSheets();

  const newSs = SpreadsheetApp.create(MIGRATION_SPREADSHEET_NAME);
  const placeholderSheet = newSs.getSheets()[0];

  const copiedNames = [];
  sourceSheets.forEach(function(sheet) {
    const copied = sheet.copyTo(newSs);
    copied.setName(sheet.getName());
    copiedNames.push(sheet.getName());
  });

  newSs.deleteSheet(placeholderSheet);

  return {
    ok: true,
    newSpreadsheetUrl: newSs.getUrl(),
    newSpreadsheetId: newSs.getId(),
    copiedSheetNames: copiedNames,
    count: copiedNames.length
  };
}


/**************************************************************
 * 스프레드시트 ID로 xlsx 내보내기 → base64 문자열로 반환
 * (이 스크립트 자신의 OAuth 토큰으로 export 엔드포인트를 호출합니다)
 **************************************************************/
function exportSpreadsheetAsXlsxBase64_(spreadsheetId) {
  const url = "https://docs.google.com/spreadsheets/d/" + spreadsheetId + "/export?format=xlsx";

  const response = UrlFetchApp.fetch(url, {
    headers: { Authorization: "Bearer " + ScriptApp.getOAuthToken() },
    muteHttpExceptions: true
  });

  if (response.getResponseCode() !== 200) {
    throw new Error("엑셀 내보내기에 실패했습니다 (" + response.getResponseCode() + ")");
  }

  return Utilities.base64Encode(response.getBlob().getBytes());
}


// 날짜 값은 셀에 문자열로 써도 시트가 자동으로 Date로 바꿔버리는
// 경우가 있어서, 서버가 다시 읽은 값(Date 객체)과 화면이 처음
// 받았던 값(JSON으로 직렬화된 날짜 문자열)의 표현이 서로 달라져
// 저장 시 "충돌"로 잘못 감지되는 문제가 있었습니다. 그래서 Date
// 객체와, Date가 JSON 직렬화될 때 나오는 ISO 형식 문자열은 모두
// "yyyy-MM-dd"로 맞춰서 비교합니다.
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
