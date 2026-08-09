/**
 * 텍스트 내 (인지활동) -> (인지) 변환 및 기타 라벨 정돈 함수 (최상단 배치)
 * - (인지) 항목은 개행(줄바꿈)되도록 처리
 */
function cleanLabelText(val) {
  if (!val) return "";
  let text = String(val)
    .replace(/\(인지활동\)/g, "(인지)")
    .replace(/\r?\n|\r/g, " ")
    .trim();

  // '(인지)' 앞에 줄바꿈 추가 (맨 앞에 있는 경우가 아니라면 개행)
  text = text.replace(/([^\n\r\s])\s*(\(인지\))/g, "$1\n$2");
  return text;
}

/**
 * 날짜 변환 함수 (Date 객체 및 GMT 문자열 처리)
 */
function formatDateValue(val) {
  if (val === null || val === undefined || val === "") return "";

  if (Object.prototype.toString.call(val) === "[object Date]") {
    return Utilities.formatDate(val, Session.getScriptTimeZone(), "yyyy-MM-dd");
  }

  const strVal = String(val).trim();

  if (strVal.includes("GMT") || strVal.includes("UTC")) {
    const parsedDate = new Date(strVal);
    if (!isNaN(parsedDate.getTime())) {
      return Utilities.formatDate(
        parsedDate,
        Session.getScriptTimeZone(),
        "yyyy-MM-dd"
      );
    }
  }

  return strVal;
}

/**
 * 상담일지 (요양 / 목욕) 조합 처리 함수
 * - 정상 날짜/일정: (요양), (목욕) 표시
 * - '일정없음': 접미사 없이 '일정없음' 단독 표시
 */
function formatCounselText(careVal, bathVal) {
  let results = [];

  const careClean = cleanLabelText(careVal);
  const bathClean = cleanLabelText(bathVal);

  if (careClean && careClean !== "미작성" && careClean !== "-") {
    if (careClean === "일정없음") {
      results.push("일정없음");
    } else {
      results.push(
        careClean.includes("(요양)") ? careClean : `${careClean} (요양)`
      );
    }
  }

  if (bathClean && bathClean !== "미작성" && bathClean !== "-") {
    if (bathClean === "일정없음") {
      if (!results.includes("일정없음")) {
        results.push("일정없음");
      }
    } else {
      results.push(
        bathClean.includes("(목욕)") ? bathClean : `${bathClean} (목욕)`
      );
    }
  }

  if (results.length === 0) {
    return "미작성";
  }

  return results.join(", ");
}

/**
 * 업무수행일지와 상담일지의 상태에 따른 배경색 판별 함수
 * 1순위: 중립 (#d9d9d9) - 둘 중 하나라도 "일정없음" 또는 "퇴소"
 * 2순위: 긍정 (#d9ead3) - 둘 중 하나라도 작성됨 (미작성/빈값이 아님)
 * 3순위: 부정 (#f4cccc) - 둘 다 미작성
 */
function getStatusColor(workLog, consultLog) {
  const w = String(workLog || "").trim();
  const c = String(consultLog || "").trim();

  const isNeutral = (str) =>
    str.includes("일정없음") ||
    str.includes("퇴소") ||
    str.includes("급여개시전");
  const isEmpty = (str) => !str || str === "미작성" || str === "-";

  // 1순위: 둘 중 하나라도 일정없음, 퇴소가 있는 경우 -> 중립 (#d9d9d9)
  if (isNeutral(w) || isNeutral(c)) {
    return "#d9d9d9";
  }

  // 2순위: 둘 중 하나라도 작성이 되어 있는 경우 -> 긍정 (#d9ead3)
  if (!isEmpty(w) || !isEmpty(c)) {
    return "#d9ead3";
  }

  // 3순위: 둘 다 미작성인 경우 -> 부정 (#f4cccc)
  return "#f4cccc";
}

/**
 * 선택된 특정 월의 데이터 컬럼 값을 찾아 매핑하는 함수
 */
function getTargetMonthValueMap(sheet, targetMonth) {
  let map = {};
  if (!sheet) return map;

  const values = sheet.getDataRange().getValues();
  if (values.length < 2) return map;

  const headerRow = values[0];
  let targetColIndex = -1;
  const monthDigits = targetMonth.replace(/[^0-9]/g, "");

  for (let c = 5; c < headerRow.length; c++) {
    const colHeader = String(headerRow[c]).trim();
    if (
      colHeader.includes(targetMonth) ||
      (monthDigits && colHeader.replace(/[^0-9]/g, "") === monthDigits)
    ) {
      targetColIndex = c;
      break;
    }
  }

  for (let r = 1; r < values.length; r++) {
    const name = String(values[r][2] || "").trim();
    if (!name) continue;

    let validVal = "미작성";
    if (targetColIndex !== -1) {
      const rawVal = values[r][targetColIndex];
      const formattedVal = formatDateValue(rawVal);
      if (formattedVal && formattedVal !== "미작성" && formattedVal !== "-") {
        validVal = formattedVal;
      }
    }
    map[name] = validVal;
    map[name.replace(/\s+/g, "")] = validVal;
  }
  return map;
}

/**
 * 1. 드롭다운(B1 셀) 변경 시 자동 감지하여 시트 업데이트 (설치형 트리거용)
 */
function installedOnEdit(e) {
  if (!e) return;
  const range = e.range;
  const sheet = range.getSheet();

  if (sheet.getName() === "월별확인사항" && range.getA1Notation() === "B1") {
    const selectedMonth = range.getValue();
    if (selectedMonth) {
      createMonthlyCheckSheet(selectedMonth);
    }
  }
}

/**
 * 2. 상단 드롭다운 생성 및 데이터 반영 메인 함수
 */
function createMonthlyCheckSheet(targetMonth) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const finalSheetName = "월별확인사항";
  let finalSheet = ss.getSheetByName(finalSheetName);

  // 시트가 없으면 안전하게 새로 생성
  if (!finalSheet) {
    finalSheet = ss.insertSheet(finalSheetName);
  }

  // 전달된 targetMonth가 없을 경우 안전하게 기본값 처리 (삭제 후 직접 실행 시 대비)
  let currentSelectedMonth = targetMonth;
  if (!currentSelectedMonth) {
    try {
      currentSelectedMonth = finalSheet.getRange("B1").getValue();
    } catch (err) {
      currentSelectedMonth = "";
    }
  }
  if (!currentSelectedMonth) {
    currentSelectedMonth = "01월";
  }

  // 기존 내용 초기화
  finalSheet.clearContents();

  // 1. 외부 수급자 기본정보 구글 시트 연동 및 VLOOKUP용 맵 생성
  const MASTER_SHEET_URL =
    "https://docs.google.com/spreadsheets/d/1BtilclPoBpZyCWUHSXumsTSm6sKSKDCtTt5_-ysRDoo/";
  let masterMap = {};

  try {
    const masterSs = SpreadsheetApp.openByUrl(MASTER_SHEET_URL);
    const masterSheet = masterSs.getSheets()[0];
    const masterData = masterSheet.getDataRange().getValues();

    for (let i = 1; i < masterData.length; i++) {
      const rawName = String(masterData[i][1] || "").trim(); // B열: 성명
      const cleanName = rawName.replace(/\s+/g, "");
      const serviceType = String(masterData[i][3] || "").trim(); // D열: 급여종류

      if (cleanName) {
        masterMap[cleanName] = serviceType;
        masterMap[rawName] = serviceType;
      }
    }
    Logger.log("기본정보 로드 성공! 항목 수: " + Object.keys(masterMap).length);
  } catch (e) {
    Logger.log("기본정보 시트 접근 오류: " + e.message);
  }

  const monthList = [
    "01월",
    "02월",
    "03월",
    "04월",
    "05월",
    "06월",
    "07월",
    "08월",
    "09월",
    "10월",
    "11월",
    "12월",
  ];

  finalSheet
    .getRange("A1")
    .setValue("조회 월 선택:")
    .setFontWeight("bold")
    .setFontSize(12)
    .setHorizontalAlignment("right")
    .setVerticalAlignment("middle")
    .setBackground("#f3f3f3");

  const b1Cell = finalSheet.getRange("B1");
  const rule = SpreadsheetApp.newDataValidation()
    .requireValueInList(monthList, true)
    .setAllowInvalid(false)
    .build();

  b1Cell.setDataValidation(rule);
  b1Cell
    .setValue(currentSelectedMonth)
    .setFontWeight("bold")
    .setFontSize(12)
    .setHorizontalAlignment("center")
    .setVerticalAlignment("middle")
    .setBackground("#ffffff");

  const taskMap = getTargetMonthValueMap(
    ss.getSheetByName("업무수행일지_결과"),
    currentSelectedMonth
  );
  const careCounselMap = getTargetMonthValueMap(
    ss.getSheetByName("상담일지_요양_결과"),
    currentSelectedMonth
  );
  const bathCounselMap = getTargetMonthValueMap(
    ss.getSheetByName("상담일지_목욕_결과"),
    currentSelectedMonth
  );

  const headers = [
    "No.",
    "현황",
    "이름",
    "급여종류",
    "상태변화\n기록지",
    "업무수행일지",
    "조치사항",
    "상태변화기록지\n반영일시",
    "업무인수인계서",
    "직원변경\n상담일지",
    "상담일지",
    "입소이용의뢰서",
    "비고",
  ];

  const headerRow = 3;
  finalSheet.getRange(headerRow, 1, 1, headers.length).setValues([headers]);

  const headerRange = finalSheet.getRange(headerRow, 1, 1, headers.length);
  headerRange
    .setBackground("#34495e")
    .setFontColor("#ffffff")
    .setFontWeight("bold")
    .setFontSize(12)
    .setHorizontalAlignment("center")
    .setVerticalAlignment("middle")
    .setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP);

  finalSheet.setFrozenRows(3);
  finalSheet.setFrozenColumns(4);

  let activeGroup = [];
  let inactiveGroup = [];
  let uniqueNames = new Set();

  const targetSourceSheetNames = [
    "상담일지_요양_결과",
    "상담일지_목욕_결과",
    "업무수행일지_결과",
  ];

  targetSourceSheetNames.forEach((sheetName) => {
    const sheet = ss.getSheetByName(sheetName);
    if (!sheet) return;

    const values = sheet.getDataRange().getValues();
    if (values.length < 2) return;

    for (let r = 1; r < values.length; r++) {
      const status = String(values[r][1] || "").trim();
      const rawName = String(values[r][2] || "").trim();
      const cleanName = rawName.replace(/\s+/g, "");

      if (!rawName || uniqueNames.has(rawName)) continue;
      uniqueNames.add(rawName);

      let serviceType = "";
      let note = "";

      if (masterMap.hasOwnProperty(cleanName)) {
        serviceType = masterMap[cleanName];
      } else if (masterMap.hasOwnProperty(rawName)) {
        serviceType = masterMap[rawName];
      } else {
        serviceType = "오류";
        note = "수급자 기본정보 파일 오류";
      }

      const taskVal = taskMap[rawName] || taskMap[cleanName] || "미작성";
      const careVal =
        careCounselMap[rawName] || careCounselMap[cleanName] || "";
      const bathVal =
        bathCounselMap[rawName] || bathCounselMap[cleanName] || "";
      const counselVal = formatCounselText(careVal, bathVal);

      const rowObj = {
        status: status,
        name: rawName,
        serviceType: serviceType,
        taskVal: cleanLabelText(taskVal),
        counselVal: counselVal,
        note: note,
      };

      if (status.includes("수급중")) {
        activeGroup.push(rowObj);
      } else {
        inactiveGroup.push(rowObj);
      }
    }
  });

  const sortByName = (a, b) => a.name.localeCompare(b.name, "ko");
  activeGroup.sort(sortByName);
  inactiveGroup.sort(sortByName);

  const sortedRawData = [...activeGroup, ...inactiveGroup];
  let finalRows = [];

  sortedRawData.forEach((item, idx) => {
    finalRows.push([
      idx + 1,
      item.status,
      item.name,
      item.serviceType,
      "",
      item.taskVal,
      "",
      "",
      "",
      "",
      item.counselVal,
      "",
      item.note,
    ]);
  });

  if (finalRows.length > 0) {
    const dataStartRow = 4;
    const range = finalSheet.getRange(
      dataStartRow,
      1,
      finalRows.length,
      headers.length
    );

    range.setNumberFormat("@");
    range.setValues(finalRows);

    // 데이터 셀 스타일 설정 (폰트 크기 12pt)
    range.setFontSize(12);
    range.setHorizontalAlignment("center");
    range.setVerticalAlignment("middle");
    range.setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP);
    range.setBorder(
      true,
      true,
      true,
      true,
      true,
      true,
      "#cccccc",
      SpreadsheetApp.BorderStyle.SOLID
    );

    // 배경색 지정 2차원 배열 준비 (기본값: 흰색)
    const taskColColors = [];
    const counselColColors = [];

    sortedRawData.forEach((item) => {
      const color = getStatusColor(item.taskVal, item.counselVal);
      taskColColors.push([color]);
      counselColColors.push([color]);
    });

    // 업무수행일지(6열 / F열) 및 상담일지(11열 / K열)에 조건부 배경색 적용
    finalSheet
      .getRange(dataStartRow, 6, finalRows.length, 1)
      .setBackgrounds(taskColColors);

    finalSheet
      .getRange(dataStartRow, 11, finalRows.length, 1)
      .setBackgrounds(counselColColors);

    // 열 너비 설정
    finalSheet.setColumnWidth(1, 40); // No.
    finalSheet.setColumnWidth(2, 72); // 현황
    finalSheet.setColumnWidth(3, 72); // 이름
    finalSheet.setColumnWidth(4, 80); // 급여종류
    finalSheet.setColumnWidth(5, 110); // 상태변화기록지
    finalSheet.setColumnWidth(6, 112); // 업무수행일지
    finalSheet.setColumnWidth(7, 240); // 조치사항
    finalSheet.setColumnWidth(8, 112); // 상태변화기록지 반영일시
    finalSheet.setColumnWidth(9, 104); // 업무인수인계서
    finalSheet.setColumnWidth(10, 112); // 직원변경상담일지
    finalSheet.setColumnWidth(11, 136); // 상담일지
    finalSheet.setColumnWidth(12, 112); // 입소이용의뢰서
    finalSheet.setColumnWidth(13, 240); // 비고

    // 행 높이 설정 (1행: 30, 헤더 3행: 38, 데이터 4행부터: 40 통일)
    finalSheet.setRowHeight(1, 30);
    finalSheet.setRowHeight(3, 38);
    finalSheet.setRowHeights(dataStartRow, finalRows.length, 40);
  }

  // 우측 하단 토스터 대신 화면 중앙 팝업창(alert)으로 변경
  SpreadsheetApp.getUi().alert(
    `${currentSelectedMonth} 월별확인사항 조회가 완료되었습니다.`
  );
}
