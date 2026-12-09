/**************************************************************
 * "서비스출고건" 스프레드시트 조회용 Web App
 *
 * 배포 위치
 * ------------------------------------------------------------
 * 이 파일은 "서비스출고건"(ERP 긴급생산 리스트를 옮겨 담는) 스프레드시트의
 * 확장 프로그램 > Apps Script 프로젝트에 새로 추가합니다.
 *
 * 하는 일
 * ------------------------------------------------------------
 * - doGet action="sheets": 이 파일의 모든 탭 이름 + gid + 행/열 수 목록
 *   (구조 파악용).
 * - doGet action="read"(기본값): sheet/gid 파라미터로 지정한 탭을
 *   header+rows로 반환합니다. 둘 다 없으면 "시트1"을 읽습니다.
 * - doGet action="spreadsheetUrl": 이 스프레드시트의 편집 URL을
 *   반환합니다. 대시보드의 "서비스출고건 리스트교체" 버튼이 확인창을
 *   띄운 뒤 이 스프레드시트를 새 탭에서 열 때 씁니다(ERP 긴급생산
 *   리스트를 변환해 시트1에 붙여넣는 실제 작업은 그 스프레드시트에서
 *   직접 함).
 * - doPost action="clean": "리스트 정리" 버튼 액션. "시트1"에서 출고지가
 *   "서비스"인 행만, CLEAN_FIXED_COLUMN_LABELS(+값이 있는 Route 열)
 *   순서로 열만 뽑아 "정리" 시트에 덮어씁니다(기존 내용은 전부 지움).
 *   현재공정이 빈 값인 행은 포장 단계로 보고 "포장"을 채워 넣고,
 *   최초포장일 열은 "yyyy-mm-dd" 형식으로 맞추고, 현재공정 칸은
 *   값에 따라 배경색을 칠합니다(CURRENT_PROCESS_COLOR_MAP 참고).
 *   현재공정이 "보링"이면서 그 보링에 해당하는 Route(N) 열 바로 앞
 *   Route(N-1) 열 값이 "엣지(곡면)"나 "루타"면 "보링(A동)"으로
 *   바꿔 표기합니다(2026-12-10 요청).
 *   자세한 내용은 cleanServiceShipmentListAction_ 참고.
 * - doPost action="save": 대시보드의 "정리결과" 표에서 직접 수정한
 *   행(현재공정만 편집 가능)을 "정리" 시트에 저장합니다. body에
 *   rows(각 행마다 loaded/values)를 담아 보내면, 저장 직전 시트의
 *   실제 값과 loaded를 비교해서 그 사이 다른 곳에서 먼저 바뀐 행은
 *   충돌로 보고 덮어쓰지 않습니다. 저장한 행의 현재공정 칸 배경색도
 *   새 값에 맞게 다시 칠합니다.
 * - doPost action="deleteRows": "삭제" 버튼 액션. body에 담긴
 *   rowIndexes에 해당하는 행을 "정리" 시트에서 지웁니다.
 * - doPost action="exportResult": "정리자료다운로드" 버튼 액션.
 *   "정리" 시트 하나만 담은 xlsx를 base64로 반환합니다.
 *
 * 배포 방법
 * ------------------------------------------------------------
 * 1. 서비스출고건 스프레드시트 > 확장 프로그램 > Apps Script에 이 파일 추가
 * 2. 배포 > 새 배포 > 유형: 웹 앱, 실행 계정: 나, 액세스 권한: 필요 범위
 * 3. 배포 후 나오는 웹 앱 URL을 대시보드의 "일일업무" 페이지 >
 *    "일일현황관리 데이터" > "상세" > "서비스출고건 연결"에 입력
 * 4. UrlFetchApp/DriveApp을 처음 쓰는 경우(exportResult) 권한 재승인이
 *    필요할 수 있습니다. 함수 선택 드롭다운에서 testAuth를 선택해 한 번
 *    실행하고 동의 화면을 통과한 뒤 다시 배포하세요.
 *
 * 주의
 * ------------------------------------------------------------
 * - 토큰 검증이 없으므로 URL을 아는 사람은 누구나 이 시트를 읽고
 *   수정할 수 있습니다.
 **************************************************************/

const SOURCE_SHEET_NAME = "시트1"; // 대시보드가 기본으로 읽는 탭
const CLEAN_RESULT_SHEET_NAME = "정리";

// "리스트 정리" 결과에 이 순서로만 열을 남깁니다.
const CLEAN_FIXED_COLUMN_LABELS = [
  "포장라인", "계획량", "최초포장일", "부품이동카드번호",
  "자재코드", "자재색상", "부품명", "현재공정", "출고지"
];

// 출고지 다음의 Route 열은 값이 있는 열까지만 남깁니다(예: 전체 행에서
// Route1~Route2까지만 값이 있으면 Route3~5는 결과에서 아예 뺌).
const ROUTE_COLUMN_LABELS = ["Route1", "Route2", "Route3", "Route4", "Route5"];

// 현재공정이 빈 값이면 아직 포장 단계인 것으로 보고 이 값을 채워 넣습니다.
const CURRENT_PROCESS_COLUMN_LABEL = "현재공정";
const CURRENT_PROCESS_DEFAULT_VALUE = "포장";

// "리스트 정리"는 출고지가 이 값인 행만 남깁니다.
const SHIPPING_DESTINATION_COLUMN_LABEL = "출고지";
const SHIPPING_DESTINATION_FILTER_VALUE = "서비스";

// 날짜로 표시할 열 이름과 날짜 표시 형식(시트1의 원본 표시와 맞춤 —
// 그냥 두면 "정리" 시트가 기본 서식으로 "2026. 8. 28"처럼 나옴)
const DATE_FORMAT_COLUMN_LABELS = ["최초포장일"];
const DATE_NUMBER_FORMAT = "yyyy-mm-dd";

// 현재공정 값별 배경색(구글 시트 기본 팔레트의 "밝은 색 3" 계열 — 20%
// 채우기와 비슷한 옅은 톤). 정리 시트에 쓸 때와, 정리결과 표에서
// 현재공정을 직접 고쳐 저장할 때 둘 다 이 색으로 다시 칠합니다.
const CURRENT_PROCESS_COLOR_MAP = {
  "보링": "#f4cccc", // 빨강 20%
  "보링(A동)": "#f4cccc", // 빨강 20% (보링과 동일)
  "엣지": "#c9daf8", // 파랑 20%
  "엣지(곡면)": "#c9daf8", // 파랑 20%
  "루타": "#c9daf8", // 파랑 20% (엣지와 동일)
  "포장": "#fff2cc", // 노랑 20%
  "재단": "#d9ead3" // 녹색 20%
};

// 현재공정이 "보링"이고, 그 보링에 해당하는 Route(N) 열 바로 앞
// Route(N-1) 열 값이 아래 중 하나면 "보링(A동)"으로 표기를 바꿉니다.
const BORING_PROCESS_LABEL = "보링";
const BORING_A_DONG_LABEL = "보링(A동)";
const BORING_A_DONG_PRECEDING_ROUTE_VALUES = ["엣지(곡면)", "루타"];

// 최초포장일 지연 표시 — 오늘 기준 워킹데이(평일)로 며칠 전인지 계산해
// -2워킹데이 이상이면 진하게, -1워킹데이면 더 옅게 "빨강, 강조2"
// 계열로 칠합니다. 정확한 색은 이 스프레드시트의 실제 테마에서
// "강조2" 색을 읽어와 흰색 쪽으로 섞어(tint) 계산합니다(스프레드시트
// 테마가 바뀌어도 항상 "강조2, N% 더 밝게"와 맞도록).
const FIRST_PACKAGING_DATE_COLUMN_LABEL = "최초포장일";
const FIRST_PACKAGING_DATE_OVERDUE_WORKING_DAYS_DARK = 2; // -2워킹데이 이상 → 40% 더 밝게
const FIRST_PACKAGING_DATE_OVERDUE_WORKING_DAYS_LIGHT = 1; // -1워킹데이 → 80% 더 밝게
const FIRST_PACKAGING_DATE_OVERDUE_DARK_LIGHTER_PERCENT = 40;
const FIRST_PACKAGING_DATE_OVERDUE_LIGHT_LIGHTER_PERCENT = 80;


/**************************************************************
 * 권한 재승인용 임시 테스트 함수
 *
 * exportResult가 쓰는 UrlFetchApp(외부 요청)/DriveApp 권한을 승인받기
 * 위한 함수입니다. 이름에 밑줄(_)이 없어야 Apps Script 편집기의
 * "실행할 함수" 드롭다운에 보입니다. 드롭다운에서 testAuth를 선택해
 * 실행하면 동의 화면이 뜹니다 — 승인한 뒤에는 이 함수를 지우고 다시
 * 배포해도 되고, 그냥 남겨둬도 동작에는 영향이 없습니다.
 **************************************************************/
function testAuth() {
  UrlFetchApp.fetch("https://www.google.com");

  const tempFile = DriveApp.createFile("서비스출고건_권한테스트_임시파일.txt", "test");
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
      const sheet = resolveSheet_(params.sheet || SOURCE_SHEET_NAME, params.gid);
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
    const action = body.action || "";

    if (action === "clean") {
      return jsonOutput_(cleanServiceShipmentListAction_());
    }

    if (action === "save") {
      const sheet = getOrCreateSheet_(SpreadsheetApp.getActiveSpreadsheet(), CLEAN_RESULT_SHEET_NAME);
      return jsonOutput_(saveRowsAction_(sheet, body.rows || []));
    }

    if (action === "deleteRows") {
      return jsonOutput_(deleteServiceShipmentResultRowsAction_(body.rowIndexes || []));
    }

    if (action === "exportResult") {
      return jsonOutput_(exportSheetsSubsetAsXlsxBase64_([CLEAN_RESULT_SHEET_NAME], "서비스출고건_정리"));
    }

    return jsonOutput_({ error: "알 수 없는 action입니다: " + action });
  } catch (error) {
    return jsonOutput_({ error: error.message });
  }
}


/**************************************************************
 * "리스트 정리" 액션
 *
 * "시트1"(ERP 긴급생산 리스트를 변환해 붙여넣은 원본)에서
 * CLEAN_FIXED_COLUMN_LABELS(+값이 있는 Route 열) 순서로 열만 뽑아 "정리" 시트에
 * 덮어씁니다(기존 내용은 전부 지우고 다시 씀). 모든 대상 열이 빈
 * 행(완전히 빈 행)은 건너뜁니다. 현재공정 열이 빈 값인 행은 아직
 * 포장 단계인 것으로 보고 "포장"을 채워 넣습니다.
 **************************************************************/
function cleanServiceShipmentListAction_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sourceSheet = ss.getSheetByName(SOURCE_SHEET_NAME);

  if (!sourceSheet) {
    throw new Error("'" + SOURCE_SHEET_NAME + "' 시트를 찾을 수 없습니다.");
  }

  const source = readSheetObject_(sourceSheet);
  const header = source.header;

  const fixedColumnIndexes = CLEAN_FIXED_COLUMN_LABELS.map(function(label) {
    const idx = header.indexOf(label);
    if (idx === -1) throw new Error("'" + SOURCE_SHEET_NAME + "'에서 '" + label + "' 열을 찾을 수 없습니다.");
    return idx;
  });

  // Route 열은 시트1에 아예 없어도 에러 내지 않고 그냥 건너뜁니다(있는
  // 것만 후보로 삼고, 그중에서도 값이 있는 데까지만 최종 결과에 남김).
  const routeColumnEntries = ROUTE_COLUMN_LABELS
    .map(function(label) { return { label: label, idx: header.indexOf(label) }; })
    .filter(function(entry) { return entry.idx !== -1; });

  const allColumnIndexes = fixedColumnIndexes.concat(
    routeColumnEntries.map(function(entry) { return entry.idx; })
  );

  const currentProcessPos = CLEAN_FIXED_COLUMN_LABELS.indexOf(CURRENT_PROCESS_COLUMN_LABEL);
  const shippingDestPos = CLEAN_FIXED_COLUMN_LABELS.indexOf(SHIPPING_DESTINATION_COLUMN_LABEL);

  const allRows = source.rows
    .map(function(row) { return allColumnIndexes.map(function(idx) { return row.values[idx]; }); })
    .filter(function(values) {
      return values.some(function(value) { return normalizeText_(value) !== ""; });
    })
    .filter(function(values) {
      return normalizeText_(values[shippingDestPos]) === SHIPPING_DESTINATION_FILTER_VALUE;
    });

  allRows.forEach(function(values) {
    if (normalizeText_(values[currentProcessPos]) === "") {
      values[currentProcessPos] = CURRENT_PROCESS_DEFAULT_VALUE;
    }
  });

  // 현재공정이 "보링"인 행은, 그 값과 같은 Route(N) 열을 찾아 바로 앞
  // Route(N-1) 열 값이 "엣지(곡면)"나 "루타"면 "보링(A동)"으로 바꿉니다.
  allRows.forEach(function(values) {
    if (normalizeText_(values[currentProcessPos]) !== BORING_PROCESS_LABEL) return;

    for (let i = 0; i < routeColumnEntries.length; i++) {
      const routeValuePos = fixedColumnIndexes.length + i;
      if (normalizeText_(values[routeValuePos]) !== BORING_PROCESS_LABEL) continue;
      if (i > 0) {
        const precedingRouteValue = normalizeText_(values[routeValuePos - 1]);
        if (BORING_A_DONG_PRECEDING_ROUTE_VALUES.indexOf(precedingRouteValue) !== -1) {
          values[currentProcessPos] = BORING_A_DONG_LABEL;
        }
      }
      break;
    }
  });

  // ERP 원본은 같은 자재(자재코드+자재색상)의 포장라인/계획량을 그룹 첫
  // 행에만 적어두고, 그 아래 같은 자재의 추가 부품이동카드 행은 포장라인/
  // 계획량 칸을 비워둔 채 최초포장일/부품이동카드번호만 자기 값으로
  // 채워 보냅니다. 세 칸을 통째로 다 비어야만 채워 넣던 예전 로직은
  // 이런 행(최초포장일은 있고 포장라인/계획량만 빈 경우)을 놓쳐서
  // 포장라인이 빈 채로 남고, 정렬 1순위인 포장라인이 ""라 전체 맨 위로
  // 올라가 버렸습니다. 이제 포장라인/계획량/최초포장일을 각각 따로
  // 보고, 비어 있는 칸만 바로 위쪽 같은 자재의 마지막 값으로 채웁니다.
  const packagingLinePos = CLEAN_FIXED_COLUMN_LABELS.indexOf("포장라인");
  const planQtyPos = CLEAN_FIXED_COLUMN_LABELS.indexOf("계획량");
  const firstPackagingDatePos = CLEAN_FIXED_COLUMN_LABELS.indexOf("최초포장일");
  const materialCodePos = CLEAN_FIXED_COLUMN_LABELS.indexOf("자재코드");
  const materialColorPos = CLEAN_FIXED_COLUMN_LABELS.indexOf("자재색상");
  const cardNumberPos = CLEAN_FIXED_COLUMN_LABELS.indexOf("부품이동카드번호");

  const lastKnownPlanByMaterial = {};

  allRows.forEach(function(values) {
    const materialKey = normalizeText_(values[materialCodePos]) + "||" + normalizeText_(values[materialColorPos]);
    const known = lastKnownPlanByMaterial[materialKey] || {};

    if (normalizeText_(values[packagingLinePos]) === "" && known.line !== undefined) {
      values[packagingLinePos] = known.line;
    }
    if (normalizeText_(values[planQtyPos]) === "" && known.qty !== undefined) {
      values[planQtyPos] = known.qty;
    }
    if (normalizeText_(values[firstPackagingDatePos]) === "" && known.date !== undefined) {
      values[firstPackagingDatePos] = known.date;
    }

    if (normalizeText_(values[packagingLinePos]) !== "") known.line = values[packagingLinePos];
    if (normalizeText_(values[planQtyPos]) !== "") known.qty = values[planQtyPos];
    if (normalizeText_(values[firstPackagingDatePos]) !== "") known.date = values[firstPackagingDatePos];

    lastKnownPlanByMaterial[materialKey] = known;
  });

  // 1차 포장라인(오름차순) 2차 최초포장일(오래된순) 3차 부품이동카드번호
  // (같은 최초포장일+자재코드일 때만, 카드번호 속 날짜+일련번호 오름차순)로 정렬
  sortServiceShipmentRows_(allRows, packagingLinePos, firstPackagingDatePos, materialCodePos, cardNumberPos);

  // Route1부터 순서대로 보면서, 값이 있는 마지막 Route 열까지만 남깁니다
  // (예: Route1~2만 값이 있으면 Route3~5는 결과 열 자체에서 뺌).
  const fixedCount = CLEAN_FIXED_COLUMN_LABELS.length;
  let usedRouteCount = 0;
  routeColumnEntries.forEach(function(entry, i) {
    const pos = fixedCount + i;
    const hasValue = allRows.some(function(values) { return normalizeText_(values[pos]) !== ""; });
    if (hasValue) usedRouteCount = i + 1;
  });

  const finalHeader = CLEAN_FIXED_COLUMN_LABELS.concat(
    routeColumnEntries.slice(0, usedRouteCount).map(function(entry) { return entry.label; })
  );
  const rows = allRows.map(function(values) { return values.slice(0, finalHeader.length); });

  const resultSheet = getOrCreateSheet_(ss, CLEAN_RESULT_SHEET_NAME);

  // clear()는 열 너비는 그대로 두지만 정렬 같은 셀 서식은 다 지우므로,
  // 수동으로 맞춰둔 열 너비를 미리 기억해뒀다가 다시 쓴 뒤 그대로
  // 되돌려서 "리스트 정리"를 다시 실행해도 항상 고정되게 합니다.
  const columnCountForWidths = Math.max(resultSheet.getLastColumn(), finalHeader.length);
  const preservedWidths = [];
  for (let col = 1; col <= columnCountForWidths; col++) {
    preservedWidths.push(resultSheet.getColumnWidth(col));
  }

  resultSheet.clear();
  resultSheet.getRange(1, 1, 1, finalHeader.length).setValues([finalHeader]);

  if (rows.length) {
    resultSheet.getRange(2, 1, rows.length, finalHeader.length).setValues(rows);

    DATE_FORMAT_COLUMN_LABELS.forEach(function(label) {
      const colIndex = finalHeader.indexOf(label);
      if (colIndex !== -1) {
        resultSheet.getRange(2, colIndex + 1, rows.length, 1).setNumberFormat(DATE_NUMBER_FORMAT);
      }
    });

    const currentProcessColIndex = finalHeader.indexOf(CURRENT_PROCESS_COLUMN_LABEL);
    if (currentProcessColIndex !== -1) {
      applyCurrentProcessColors_(resultSheet, 2, rows, currentProcessColIndex);
    }

    const firstPackagingDateColIndex = finalHeader.indexOf(FIRST_PACKAGING_DATE_COLUMN_LABEL);
    if (firstPackagingDateColIndex !== -1) {
      const darkHex = getAccent2LighterHex_(ss, FIRST_PACKAGING_DATE_OVERDUE_DARK_LIGHTER_PERCENT);
      const lightHex = getAccent2LighterHex_(ss, FIRST_PACKAGING_DATE_OVERDUE_LIGHT_LIGHTER_PERCENT);
      applyFirstPackagingDateOverdueColors_(resultSheet, 2, rows, firstPackagingDateColIndex, getTodayDateOnly_(), darkHex, lightHex);
    }
  }

  // 수동으로 맞춰둔 가로/세로 가운데 정렬도 clear() 때문에 매번 풀리므로,
  // 값을 다 쓴 뒤 헤더+데이터 전체 범위에 다시 지정합니다.
  const totalRowCount = rows.length + 1; // 헤더 포함
  resultSheet.getRange(1, 1, totalRowCount, finalHeader.length).setHorizontalAlignment("center");
  resultSheet.getRange(1, 1, totalRowCount, finalHeader.length).setVerticalAlignment("middle");

  // 값이 있는 행(헤더+데이터)은 행 크기를 30으로 고정합니다.
  resultSheet.setRowHeights(1, totalRowCount, 30);

  preservedWidths.forEach(function(width, idx) {
    resultSheet.setColumnWidth(idx + 1, width);
  });

  return { ok: true, resultSheet: CLEAN_RESULT_SHEET_NAME, rowCount: rows.length };
}


/**************************************************************
 * 현재공정 값에 따라 그 칸의 배경색을 CURRENT_PROCESS_COLOR_MAP대로
 * 칠합니다(정의 안 된 값은 배경색 없음으로 되돌림).
 **************************************************************/
function applyCurrentProcessColors_(sheet, startRow, valueRows, currentProcessColIndex) {
  if (!valueRows.length) return;

  const backgrounds = valueRows.map(function(values) {
    return [CURRENT_PROCESS_COLOR_MAP[normalizeText_(values[currentProcessColIndex])] || null];
  });

  sheet.getRange(startRow, currentProcessColIndex + 1, valueRows.length, 1).setBackgrounds(backgrounds);
}


/**************************************************************
 * 이 스프레드시트의 실제 테마에서 "강조2"(ACCENT2) 색을 읽어와
 * lighterPercent(%)만큼 흰색 쪽으로 섞은 hex 색을 돌려줍니다
 * ("강조2, N% 더 밝게"와 같은 계산 방식).
 **************************************************************/
function getAccent2LighterHex_(ss, lighterPercent) {
  const rgb = ss.getSpreadsheetTheme()
    .getConcreteColor(SpreadsheetApp.ThemeColorType.ACCENT2)
    .asRgbColor();

  const blend = function(channel) {
    return Math.round(channel + (255 - channel) * (lighterPercent / 100));
  };
  const toHex = function(n) {
    return ("0" + n.toString(16)).slice(-2);
  };

  return "#" + toHex(blend(rgb.getRed())) + toHex(blend(rgb.getGreen())) + toHex(blend(rgb.getBlue()));
}


/**************************************************************
 * value(Date 객체 또는 JSON 직렬화된 ISO 날짜 문자열)를 시각 없는
 * Date로 파싱합니다. 날짜로 못 읽으면 null.
 **************************************************************/
function parseDateOnly_(value) {
  if (value instanceof Date) {
    return new Date(value.getFullYear(), value.getMonth(), value.getDate());
  }

  const text = String(value === null || value === undefined ? "" : value).trim();
  const match = text.match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (!match) return null;

  return new Date(Number(match[1]), Number(match[2]) - 1, Number(match[3]));
}


/**************************************************************
 * fromDate(시각 없는 Date) 다음 날부터 toDate까지 주말(토/일)을 뺀
 * 평일 수를 셉니다 — "오늘 기준 -N워킹데이"의 N.
 **************************************************************/
function countWorkingDaysBetween_(fromDate, toDate) {
  if (fromDate >= toDate) return 0;

  let count = 0;
  const cursor = new Date(fromDate);
  cursor.setDate(cursor.getDate() + 1);

  while (cursor <= toDate) {
    const day = cursor.getDay();
    if (day !== 0 && day !== 6) count++;
    cursor.setDate(cursor.getDate() + 1);
  }

  return count;
}


/**************************************************************
 * "오늘"(Asia/Seoul 기준, 시각 없음)을 Date로 돌려줍니다.
 **************************************************************/
function getTodayDateOnly_() {
  const parts = Utilities.formatDate(new Date(), "Asia/Seoul", "yyyy-MM-dd").split("-");
  return new Date(Number(parts[0]), Number(parts[1]) - 1, Number(parts[2]));
}


/**************************************************************
 * 최초포장일 열에 지연 배경색을 칠합니다 — 오늘 기준 워킹데이로
 * -2일 이상 지난 행은 dark 색, -1일 지난 행은 light 색, 그 외에는
 * 배경색 없음으로 되돌립니다.
 **************************************************************/
function applyFirstPackagingDateOverdueColors_(sheet, startRow, valueRows, dateColIndex, today, darkHex, lightHex) {
  if (!valueRows.length) return;

  const backgrounds = valueRows.map(function(values) {
    const dateOnly = parseDateOnly_(values[dateColIndex]);
    if (!dateOnly) return [null];

    const workingDaysAgo = countWorkingDaysBetween_(dateOnly, today);
    if (workingDaysAgo >= FIRST_PACKAGING_DATE_OVERDUE_WORKING_DAYS_DARK) return [darkHex];
    if (workingDaysAgo === FIRST_PACKAGING_DATE_OVERDUE_WORKING_DAYS_LIGHT) return [lightHex];
    return [null];
  });

  sheet.getRange(startRow, dateColIndex + 1, valueRows.length, 1).setBackgrounds(backgrounds);
}


/**************************************************************
 * 1차 포장라인(오름차순, 한글/숫자 섞여도 자연스럽게) 2차 최초포장일
 * (오래된 날짜가 먼저 오도록)로 정렬합니다. 값이 없는 최초포장일은
 * 맨 뒤로 보냅니다. 포장라인/최초포장일까지 같고 자재코드도 같은
 * 품목끼리는 3차로 부품이동카드번호(예: C20261020928 → 날짜 20261020
 * + 일련번호 928)를 오름차순 비교해 순서를 정합니다.
 **************************************************************/
function sortServiceShipmentRows_(rows, packagingLinePos, dateColPos, materialCodePos, cardNumberPos) {
  rows.sort(function(a, b) {
    const lineCompare = normalizeText_(a[packagingLinePos])
      .localeCompare(normalizeText_(b[packagingLinePos]), "ko", { numeric: true, sensitivity: "base" });
    if (lineCompare !== 0) return lineCompare;

    const dateA = a[dateColPos] instanceof Date ? a[dateColPos].getTime() : NaN;
    const dateB = b[dateColPos] instanceof Date ? b[dateColPos].getTime() : NaN;

    if (isNaN(dateA) && !isNaN(dateB)) return 1;
    if (!isNaN(dateA) && isNaN(dateB)) return -1;
    if (!isNaN(dateA) && dateA !== dateB) return dateA - dateB;

    if (normalizeText_(a[materialCodePos]) === normalizeText_(b[materialCodePos])) {
      const cardA = extractServiceShipmentCardNumber_(a[cardNumberPos]);
      const cardB = extractServiceShipmentCardNumber_(b[cardNumberPos]);
      if (!isNaN(cardA) && !isNaN(cardB) && cardA !== cardB) return cardA - cardB;
    }

    return 0;
  });
}

/**************************************************************
 * 부품이동카드번호(예: "C20261020928")에서 숫자 부분만 뽑아 하나의
 * 정수로 반환합니다. 앞 8자리가 날짜(yyyyMMdd), 뒤 나머지가 일련번호라
 * 숫자 그대로 비교하면 날짜가 먼저, 같은 날짜면 일련번호 순으로
 * 자연스럽게 정렬됩니다. 숫자를 찾을 수 없으면 NaN을 반환합니다.
 **************************************************************/
function extractServiceShipmentCardNumber_(value) {
  const match = normalizeText_(value).match(/\d+/);
  return match ? Number(match[0]) : NaN;
}


/**************************************************************
 * 화면에서 수정한 행을 저장합니다("정리" 시트, 현재공정 열만 편집 가능).
 *
 * rows: [{ rowIndex, loaded: [...], values: [...] }]
 * 저장 직전 시트의 실제 값이 loaded와 다르면(다른 곳에서 먼저 수정된
 * 경우) 그 행은 덮어쓰지 않고 충돌로 표시합니다.
 **************************************************************/
function saveRowsAction_(sheet, rows) {
  const lastColumn = sheet.getLastColumn();
  const lastRow = sheet.getLastRow();
  const conflicts = [];
  let updatedCount = 0;

  const header = sheet.getRange(1, 1, 1, lastColumn).getValues()[0];
  const currentProcessColIndex = header.indexOf(CURRENT_PROCESS_COLUMN_LABEL);

  const firstPackagingDateColIndex = header.indexOf(FIRST_PACKAGING_DATE_COLUMN_LABEL);
  const today = getTodayDateOnly_();
  const darkHex = getAccent2LighterHex_(sheet.getParent(), FIRST_PACKAGING_DATE_OVERDUE_DARK_LIGHTER_PERCENT);
  const lightHex = getAccent2LighterHex_(sheet.getParent(), FIRST_PACKAGING_DATE_OVERDUE_LIGHT_LIGHTER_PERCENT);

  rows.forEach(function(row) {
    const rowIndex = Number(row.rowIndex);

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

    if (currentProcessColIndex !== -1) {
      applyCurrentProcessColors_(sheet, rowIndex, [newValues], currentProcessColIndex);
    }

    if (firstPackagingDateColIndex !== -1) {
      applyFirstPackagingDateOverdueColors_(sheet, rowIndex, [newValues], firstPackagingDateColIndex, today, darkHex, lightHex);
    }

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
 * "삭제" 버튼 액션 — rowIndexes에 해당하는 행을 "정리" 시트에서 지웁니다.
 **************************************************************/
function deleteServiceShipmentResultRowsAction_(rowIndexes) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(CLEAN_RESULT_SHEET_NAME);
  if (!sheet) throw new Error("'" + CLEAN_RESULT_SHEET_NAME + "' 시트를 찾을 수 없습니다.");

  const validRowIndexes = rowIndexes.map(Number).filter(function(rowIndex) { return rowIndex >= 2; });
  const deletedCount = deleteRowsBatched_(sheet, validRowIndexes);

  return { ok: true, deletedCount: deletedCount };
}


/**************************************************************
 * rowIndexes(1-based 시트 행 번호, 순서/중복 상관없음)를 지웁니다.
 * 흩어진 행마다 deleteRow()를 따로 부르면 지울 행 수만큼 API 호출이
 * 드는데(그때마다 시트 전체가 다시 정렬됨), 연속된 행 번호는 구간으로
 * 묶어 deleteRows() 한 번으로 지워서 호출 수를 줄입니다
 * (monthly-weekly-webapp.gs의 같은 방식과 동일).
 **************************************************************/
function deleteRowsBatched_(sheet, rowIndexes) {
  const uniqueDescending = Array.from(new Set(rowIndexes)).sort(function(a, b) { return b - a; });

  let i = 0;
  let deletedCount = 0;

  while (i < uniqueDescending.length) {
    const runEndRow = uniqueDescending[i];
    let runLength = 1;

    while (
      i + runLength < uniqueDescending.length &&
      uniqueDescending[i + runLength] === runEndRow - runLength
    ) {
      runLength++;
    }

    const runStartRow = runEndRow - runLength + 1;
    sheet.deleteRows(runStartRow, runLength);
    deletedCount += runLength;
    i += runLength;
  }

  return deletedCount;
}


function normalizeRowLength_(row, targetColumnCount) {
  const result = row.slice(0, targetColumnCount);

  while (result.length < targetColumnCount) {
    result.push("");
  }

  return result;
}


/**************************************************************
 * 이 스프레드시트에서 sheetNames에 해당하는 시트만 임시 스프레드시트에
 * 복사해서 xlsx로 내보낸 뒤, 임시 스프레드시트는 지웁니다
 * ("정리자료다운로드" 버튼에서 사용).
 **************************************************************/
function exportSheetsSubsetAsXlsxBase64_(sheetNames, fileNamePrefix) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tempSpreadsheet = SpreadsheetApp.create(fileNamePrefix + "_임시");
  const tempId = tempSpreadsheet.getId();

  try {
    sheetNames.forEach(function(name) {
      const sourceSheet = ss.getSheetByName(name);
      if (!sourceSheet) throw new Error("'" + name + "' 시트를 찾을 수 없습니다.");
      const copied = sourceSheet.copyTo(tempSpreadsheet);
      copied.setName(name);
    });

    tempSpreadsheet.getSheets().forEach(function(sheet) {
      if (sheetNames.indexOf(sheet.getName()) === -1) {
        tempSpreadsheet.deleteSheet(sheet);
      }
    });

    SpreadsheetApp.flush();

    const base64 = exportSpreadsheetAsXlsxBase64_(tempId);
    const fileName = fileNamePrefix + "_" +
      Utilities.formatDate(new Date(), "Asia/Seoul", "yyyyMMdd_HHmm") + ".xlsx";

    return { ok: true, fileName: fileName, base64: base64 };
  } finally {
    DriveApp.getFileById(tempId).setTrashed(true);
  }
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


/**************************************************************
 * 이름의 시트를 찾아서 반환하고, 없으면 새로 만듭니다.
 **************************************************************/
function getOrCreateSheet_(ss, name) {
  let sheet = ss.getSheetByName(name);
  if (!sheet) sheet = ss.insertSheet(name);
  return sheet;
}


// 날짜 값(최초포장일 등)은 Date 객체와, Date가 JSON 직렬화될 때 나오는
// ISO 형식 문자열이 서로 다르게 보여서(저장 시 충돌로 잘못 감지되는 걸
// 막기 위해) 둘 다 "yyyy-MM-dd"로 맞춰서 비교합니다.
function normalizeText_(value) {
  if (value instanceof Date) {
    return Utilities.formatDate(value, "Asia/Seoul", "yyyy-MM-dd");
  }
  const text = String(value === null || value === undefined ? "" : value).trim();
  const isoDateMatch = text.match(/^(\d{4}-\d{2}-\d{2})T\d{2}:\d{2}:\d{2}/);
  if (isoDateMatch) return isoDateMatch[1];
  return text;
}


/**************************************************************
 * 이 스프레드시트의 모든 탭 이름 + gid + 행/열 수 목록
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


function jsonOutput_(payload) {
  return ContentService
    .createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
}
