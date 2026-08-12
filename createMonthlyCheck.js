/**
 * Global Configuration
 * - 조회할 대상 월을 정수(숫자)로 설정 (예: 1, 2, ... 12)
 */
const TARGET_MONTH = 8;

/**
 * [메인 실행 함수]
 * 코드 최상단에 위치시켜 실행 버튼 클릭 시 기본 실행되도록 설정
 */
function createMonthlyCheckSheet() {
  const ui = SpreadsheetApp.getUi();

  try {
    Logger.log("1. 프로세스 시작");
    const monthNum = parseInt(TARGET_MONTH, 10);
    const targetMonthStr =
      (monthNum < 10 ? "0" + monthNum : String(monthNum)) + "월";

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const finalSheetName = "월별확인사항";
    let finalSheet = ss.getSheetByName(finalSheetName);

    if (!finalSheet) {
      finalSheet = ss.insertSheet(finalSheetName);
    }
    finalSheet.clearContents();

    // 1. 외부 기본정보 로드
    const MASTER_SHEET_URL =
      "https://docs.google.com/spreadsheets/d/1BtilclPoBpZyCWUHSXumsTSm6sKSKDCtTt5_-ysRDoo/";
    let masterMap = {};

    try {
      const masterSs = SpreadsheetApp.openByUrl(MASTER_SHEET_URL);
      const masterSheet = masterSs.getSheets()[0];
      const masterData = masterSheet.getDataRange().getValues();

      for (let i = 1; i < masterData.length; i++) {
        const rawName = String(masterData[i][1] || "").trim();
        const cleanName = rawName.replace(/\s+/g, "");
        const serviceType = String(masterData[i][3] || "").trim();

        if (cleanName) {
          masterMap[cleanName] = serviceType;
          masterMap[rawName] = serviceType;
        }
      }
      Logger.log("2. 외부 마스터 시트 로드 완료");
    } catch (mErr) {
      Logger.log("⚠️ 외부 마스터 시트 로드 실패: " + mErr.message);
    }

    // 2. 현재 파일의 참조 시트 존재 여부 확인
    const taskSheet = ss.getSheetByName("업무수행일지_결과");
    const careSheet = ss.getSheetByName("상담일지_요양_결과");
    const bathSheet = ss.getSheetByName("상담일지_목욕_결과");

    if (!taskSheet && !careSheet && !bathSheet) {
      throw new Error(
        "필요한 결과 시트('업무수행일지_결과', '상담일지_요양_결과', '상담일지_목욕_결과')가 현재 스프레드시트에 하나도 존재하지 않습니다."
      );
    }

    Logger.log("3. 데이터 맵 작성 시작");
    const taskMap = getTargetMonthValueMap(taskSheet, targetMonthStr);
    const careCounselMap = getTargetMonthValueMap(careSheet, targetMonthStr);
    const bathCounselMap = getTargetMonthValueMap(bathSheet, targetMonthStr);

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

    finalSheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    const headerRange = finalSheet.getRange(1, 1, 1, headers.length);
    headerRange
      .setBackground("#34495e")
      .setFontColor("#ffffff")
      .setFontWeight("bold")
      .setFontSize(12)
      .setHorizontalAlignment("center")
      .setVerticalAlignment("middle")
      .setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP);

    finalSheet.setFrozenRows(1);
    finalSheet.setFrozenColumns(4);

    let activeGroup = [];
    let inactiveGroup = [];
    let uniqueNames = new Set();

    const targetSourceSheets = [careSheet, bathSheet, taskSheet];

    targetSourceSheets.forEach((sheet) => {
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

    Logger.log("4. 추출된 수급자 수: " + uniqueNames.size);

    if (uniqueNames.size === 0) {
      ui.alert(
        "⚠️ 참조 시트에서 추출된 수급자 데이터가 없습니다. 시트에 데이터가 올바르게 들어있는지 확인해주세요."
      );
      return;
    }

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

    const dataStartRow = 2;
    const range = finalSheet.getRange(
      dataStartRow,
      1,
      finalRows.length,
      headers.length
    );

    range.setNumberFormat("@");
    range.setValues(finalRows);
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

    const taskColColors = [];
    const counselColColors = [];

    sortedRawData.forEach((item) => {
      const color = getStatusColor(item.taskVal, item.counselVal);
      taskColColors.push([color]);
      counselColColors.push([color]);
    });

    finalSheet
      .getRange(dataStartRow, 6, finalRows.length, 1)
      .setBackgrounds(taskColColors);
    finalSheet
      .getRange(dataStartRow, 11, finalRows.length, 1)
      .setBackgrounds(counselColColors);

    finalSheet.setColumnWidth(1, 40);
    finalSheet.setColumnWidth(2, 72);
    finalSheet.setColumnWidth(3, 72);
    finalSheet.setColumnWidth(4, 80);
    finalSheet.setColumnWidth(5, 110);
    finalSheet.setColumnWidth(6, 112);
    finalSheet.setColumnWidth(7, 240);
    finalSheet.setColumnWidth(8, 112);
    finalSheet.setColumnWidth(9, 104);
    finalSheet.setColumnWidth(10, 112);
    finalSheet.setColumnWidth(11, 136);
    finalSheet.setColumnWidth(12, 112);
    finalSheet.setColumnWidth(13, 240);

    finalSheet.setRowHeight(1, 38);
    finalSheet.setRowHeights(dataStartRow, finalRows.length, 40);

    Logger.log("5. 성공적으로 작업 완료");
    ui.alert(`✅ [${targetMonthStr}] 월별확인사항 시트 생성이 완료되었습니다!`);
  } catch (err) {
    Logger.log("❌ 오류 발생: " + err.stack);
    ui.alert("🚨 오류가 발생했습니다:\n\n" + err.message);
  }
}

/* ==========================================
 * 이하 보조 함수들 (도우미 함수)
 * ========================================== */

function cleanLabelText(val) {
  if (!val) return "";
  let text = String(val)
    .replace(/\(인지활동\)/g, "(인지)")
    .replace(/\r?\n|\r/g, " ")
    .trim();
  text = text.replace(/([^\n\r\s])\s*(\(인지\))/g, "$1\n$2");
  return text;
}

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
      if (!results.includes("일정없음")) results.push("일정없음");
    } else {
      results.push(
        bathClean.includes("(목욕)") ? bathClean : `${bathClean} (목욕)`
      );
    }
  }

  return results.length === 0 ? "미작성" : results.join(", ");
}

function getStatusColor(workLog, consultLog) {
  const w = String(workLog || "").trim();
  const c = String(consultLog || "").trim();
  const isNeutral = (str) =>
    str.includes("일정없음") ||
    str.includes("퇴소") ||
    str.includes("급여개시전");
  const isEmpty = (str) => !str || str === "미작성" || str === "-";

  if (isNeutral(w) || isNeutral(c)) return "#d9d9d9";
  if (!isEmpty(w) || !isEmpty(c)) return "#d9ead3";
  return "#f4cccc";
}

function getTargetMonthValueMap(sheet, targetMonthStr) {
  let map = {};
  if (!sheet) {
    Logger.log("⚠️ 시트를 찾을 수 없음");
    return map;
  }

  const values = sheet.getDataRange().getValues();
  if (values.length < 2) return map;

  const headerRow = values[0];
  let targetColIndex = -1;
  const monthDigits = targetMonthStr.replace(/[^0-9]/g, "");

  for (let c = 5; c < headerRow.length; c++) {
    const colHeader = String(headerRow[c]).trim();
    if (
      colHeader.includes(targetMonthStr) ||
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
