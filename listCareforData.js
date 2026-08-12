function processAllSheetsToSummaryFast() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheets = ss.getSheets();

  const COLOR_POSITIVE = "#d9ead3";
  const COLOR_NEGATIVE = "#fce5cd";
  const COLOR_NONE = "#ffffff";
  const COLOR_HEADER = "#34495e";
  const COLOR_HEADER_TEXT = "#ffffff";

  const TERMINATION_TEXT = "본 문서를 무단으로 복사/변조/재배포를 금하고";
  const sourceSheets = sheets.filter((sheet) =>
    sheet.getName().includes("Page")
  );

  sourceSheets.forEach((sheet) => {
    const sourceSheetName = sheet.getName();
    const lastRow = sheet.getLastRow();
    const lastCol = sheet.getLastColumn();
    if (lastRow < 5) return;

    // 1. 시트 전체 데이터 및 병합 영역을 '단 1회'만 추출 (속도 최적화의 핵심)
    const values = sheet.getRange(1, 1, lastRow, lastCol).getValues();
    const mergedRanges = sheet
      .getRange(1, 1, lastRow, lastCol)
      .getMergedRanges();

    // 2. 병합 영역 빠른 조회를 위한 맵 생성
    const mergeMap = buildMergeMap(mergedRanges);

    // 3. 결과 시트명 결정
    let targetSheetName = sourceSheetName + "_정리";
    const top3RowsText = values.slice(0, 3).flat().join(" ");
    if (top3RowsText.includes("요양") && top3RowsText.includes("상담일지")) {
      targetSheetName = "상담일지_요양_결과";
    } else if (
      top3RowsText.includes("목욕") &&
      top3RowsText.includes("상담일지")
    ) {
      targetSheetName = "상담일지_목욕_결과";
    } else if (top3RowsText.includes("업무수행")) {
      targetSheetName = "업무수행일지_결과";
    }

    let resultSheet = ss.getSheetByName(targetSheetName);
    if (resultSheet) {
      resultSheet.clear();
    } else {
      resultSheet = ss.insertSheet(targetSheetName);
    }

    // 4. 헤더 행 탐색
    let headerRowIdx = -1;
    for (let r = 0; r < Math.min(15, lastRow); r++) {
      const rowStr = values[r].join(" ");
      if (rowStr.includes("연번") && rowStr.includes("수급자명")) {
        headerRowIdx = r;
        break;
      }
    }

    if (headerRowIdx === -1) {
      throw new Error(
        `[오류] '${sourceSheetName}' 시트에서 헤더 행을 찾을 수 없습니다.`
      );
    }

    const headerRow = values[headerRowIdx];
    let statusColIdx = -1,
      nameColIdx = -1,
      workerColIdx = -1,
      gradeColIdx = -1;
    let monthColIndices = {};

    for (let c = 0; c < headerRow.length; c++) {
      const val = String(headerRow[c]).trim();
      if (val.includes("현황")) statusColIdx = c;
      if (val.includes("수급자명")) nameColIdx = c;
      if (val.includes("복지사")) workerColIdx = c;
      if (val.includes("등급")) gradeColIdx = c;
    }

    for (let m = 1; m <= 12; m++) {
      const pattern1 = `${m}월`;
      const pattern2 = `${m < 10 ? "0" + m : m}월`;
      let foundCol = -1;

      for (let c = 0; c < Math.min(26, headerRow.length); c++) {
        const val = String(headerRow[c]).trim();
        if (val === pattern1 || val === pattern2) {
          foundCol = c;
          break;
        }
      }

      if (foundCol !== -1) {
        monthColIndices[m] = foundCol;
      } else {
        throw new Error(
          `[오류] '${sourceSheetName}' 시트의 헤더에서 '${m}월' 열을 찾지 못했습니다.`
        );
      }
    }

    // 5. 데이터 시작 행 탐색
    let startRowIdx = -1;
    for (let r = headerRowIdx + 1; r < lastRow; r++) {
      const firstColVal = String(values[r][0]).trim();
      const rowStr = values[r].join(" ");
      if (firstColVal === "1" || rowStr.includes("수급중")) {
        startRowIdx = r;
        break;
      }
    }

    if (startRowIdx === -1) {
      throw new Error(
        `[오류] '${sourceSheetName}' 시트에서 데이터 시작 행을 찾을 수 없습니다.`
      );
    }

    // 6. 헤더 생성
    const resultHeaders = [
      "연번",
      "현황",
      "수급자명",
      "복지사",
      "등급",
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
    resultSheet.appendRow(resultHeaders);
    resultSheet
      .getRange(1, 1, 1, resultHeaders.length)
      .setBackground(COLOR_HEADER)
      .setFontColor(COLOR_HEADER_TEXT)
      .setFontWeight("bold")
      .setHorizontalAlignment("center");

    // 7. 메모리상에서 고속 데이터 가공
    let collectedData = [];
    let bgColors = [];
    let seq = 1;

    for (let r = startRowIdx; r < lastRow; r++) {
      const fullRowText = values[r].join(" ");
      if (fullRowText.includes(TERMINATION_TEXT)) break;

      const nameVal = FastGetCellValue(r + 1, nameColIdx + 1, values, mergeMap);
      if (
        !nameVal ||
        nameVal.toString().trim() === "" ||
        nameVal === "수급자명"
      )
        continue;

      const statusVal =
        statusColIdx !== -1
          ? FastGetCellValue(r + 1, statusColIdx + 1, values, mergeMap)
          : "";
      const workerVal =
        workerColIdx !== -1
          ? FastGetCellValue(r + 1, workerColIdx + 1, values, mergeMap)
          : "";
      const gradeVal =
        gradeColIdx !== -1
          ? FastGetCellValue(r + 1, gradeColIdx + 1, values, mergeMap)
          : "";

      let rowData = [seq++, statusVal, nameVal, workerVal, gradeVal];
      let rowColors = [
        COLOR_NONE,
        COLOR_NONE,
        COLOR_NONE,
        COLOR_NONE,
        COLOR_NONE,
      ];

      for (let m = 1; m <= 12; m++) {
        const colIdx = monthColIndices[m];
        const rawVal = FastGetCellValue(r + 1, colIdx + 1, values, mergeMap);
        const { text, color } = parseCellContent(
          rawVal,
          COLOR_POSITIVE,
          COLOR_NEGATIVE,
          COLOR_NONE
        );

        rowData.push(text);
        rowColors.push(color);
      }

      collectedData.push(rowData);
      bgColors.push(rowColors);
    }

    // 8. 결과를 일괄 출력
    if (collectedData.length > 0) {
      const startRow = 2;
      const numRows = collectedData.length;
      const numCols = resultHeaders.length;

      const targetRange = resultSheet.getRange(startRow, 1, numRows, numCols);
      targetRange.setValues(collectedData);
      targetRange.setBackgrounds(bgColors);
      targetRange.setHorizontalAlignment("center");
      targetRange.setVerticalAlignment("middle");
      targetRange.setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP);
      targetRange.setBorder(
        true,
        true,
        true,
        true,
        true,
        true,
        "#cccccc",
        SpreadsheetApp.BorderStyle.SOLID
      );

      for (let c = 1; c <= numCols; c++) {
        resultSheet.autoResizeColumn(c);
      }
    }
  });

  SpreadsheetApp.getUi().alert("초고속 정리가 완료되었습니다!");
}

/**
 * 병합 영역을 메모리 해시 맵으로 미리 생성 (API 호출 횟수 최소화)
 */
function buildMergeMap(mergedRanges) {
  let map = {};
  for (let i = 0; i < mergedRanges.length; i++) {
    const range = mergedRanges[i];
    const topRow = range.getRow();
    const leftCol = range.getColumn();
    const lastRow = range.getLastRow();
    const lastCol = range.getLastColumn();

    for (let r = topRow; r <= lastRow; r++) {
      for (let c = leftCol; c <= lastCol; c++) {
        map[`${r}_${c}`] = { row: topRow, col: leftCol };
      }
    }
  }
  return map;
}

/**
 * 메모리 맵 기반 초고속 셀 값 추출
 */
function FastGetCellValue(row, col, values, mergeMap) {
  const key = `${row}_${col}`;
  if (mergeMap[key]) {
    const topRow = mergeMap[key].row;
    const leftCol = mergeMap[key].col;
    return values[topRow - 1][leftCol - 1];
  }
  return values[row - 1][col - 1];
}

/**
 * 셀 내용 분석 함수
 */
function parseCellContent(val, posColor, negColor, noneColor) {
  if (!val) return { text: "미작성", color: negColor };

  const str = String(val).trim();
  if (str === "" || str === "-" || str.includes("미작성")) {
    return { text: "미작성", color: negColor };
  }

  if (str.includes("계약해지")) {
    return { text: str, color: noneColor };
  }

  const dateMatch = str.match(/\d{4}[\.\-]\d{2}[\.\-]\d{2}/);
  let formattedDate = dateMatch ? dateMatch[0].replace(/\./g, "-") : str;

  if (str.includes("프로그램관리자")) {
    return {
      text: `${formattedDate}\n(인지활동)`,
      color: posColor,
    };
  }

  return {
    text: formattedDate,
    color: posColor,
  };
}
