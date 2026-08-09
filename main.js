/**
 * 3개 정리 시트 + 외부 수급자 기본정보 연동하여 '월별확인사항' 시트 생성
 */
function createMonthlyCheckSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  // 1. 외부 수급자 기본정보 구글 시트 연동 및 VLOOKUP용 맵 생성
  const MASTER_SHEET_URL =
    "https://docs.google.com/spreadsheets/d/1BtilclPoBpZyCWUHSXumsTSm6sKSKDCtTt5_-ysRDoo/edit#gid=2032684541";
  let masterMap = {};

  try {
    const masterSs = SpreadsheetApp.openByUrl(MASTER_SHEET_URL);
    const masterSheet = masterSs.getSheets()[0]; // 기본 첫번째 시트 참조
    const masterData = masterSheet.getDataRange().getValues();

    // 수급자명(B열/index 1), 급여종류(C열/index 2) 매핑
    for (let i = 1; i < masterData.length; i++) {
      const name = String(masterData[i][1]).trim();
      const serviceType = String(masterData[i][2]).trim();
      if (name) {
        masterMap[name] = serviceType;
      }
    }
  } catch (e) {
    Logger.log("기본정보 시트 접근 오류: " + e.message);
  }

  // 2. 대상 결과 시트 목록
  const targetSourceSheetNames = [
    "상담일지_요양_결과",
    "상담일지_목욕_결과",
    "업무수행일지_결과",
  ];

  // 통합 결과 시트 생성/초기화
  const finalSheetName = "월별확인사항";
  let finalSheet = ss.getSheetByName(finalSheetName);
  if (finalSheet) {
    finalSheet.clear();
  } else {
    finalSheet = ss.insertSheet(finalSheetName);
  }

  // 3. 지정된 헤더 작성 (개행 반영 및 서식 설정)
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

  finalSheet.appendRow(headers);

  const headerRange = finalSheet.getRange(1, 1, 1, headers.length);
  headerRange
    .setBackground("#34495e")
    .setFontColor("#ffffff")
    .setFontWeight("bold")
    .setHorizontalAlignment("center")
    .setVerticalAlignment("middle")
    .setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP);

  let finalRows = [];
  let uniqueNames = new Set();
  let seq = 1;

  // 4. 시트 순회하며 고유 수급자 목록 추출 및 VLOOKUP 매핑
  targetSourceSheetNames.forEach((sheetName) => {
    const sheet = ss.getSheetByName(sheetName);
    if (!sheet) return;

    const values = sheet.getDataRange().getValues();
    if (values.length < 2) return;

    // 헤더 제외 2행부터 수급자 수집
    for (let r = 1; r < values.length; r++) {
      const currentStatus = String(values[r][1]).trim(); // 현황 (B열)
      const name = String(values[r][2]).trim(); // 수급자명 (C열)

      if (!name || uniqueNames.has(name)) continue;
      uniqueNames.add(name);

      let status = currentStatus;
      let serviceType = "";
      let note = "";

      // 수급자 기본정보 맵(VLOOKUP) 참조
      if (masterMap.hasOwnProperty(name)) {
        serviceType = masterMap[name];
      } else {
        status = "오류";
        note = "수급자 기본정보 파일 오류";
      }

      // 13개 컬럼 생성
      finalRows.push([
        seq++, // No.
        status, // 현황 (오류시 '오류')
        name, // 이름
        serviceType, // 급여종류 (VLOOKUP 참조 C열)
        "", // 상태변화기록지
        "", // 업무수행일지
        "", // 조치사항
        "", // 상태변화기록지반영일시
        "", // 업무인수인계서
        "", // 직원변경상담일지
        "", // 상담일지
        "", // 입소이용의뢰서
        note, // 비고 (오류 메시지)
      ]);
    }
  });

  // 5. 결과 기록 및 서식 지정
  if (finalRows.length > 0) {
    const range = finalSheet.getRange(2, 1, finalRows.length, headers.length);
    range.setValues(finalRows);
    range.setHorizontalAlignment("center");
    range.setVerticalAlignment("middle");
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

    // 열 너비 자동 맞춤
    for (let c = 1; c <= headers.length; c++) {
      finalSheet.autoResizeColumn(c);
    }
    finalSheet.setRowHeights(1, 1, 35); // 헤더행 높이 넉넉하게 조정
  }

  SpreadsheetApp.getUi().alert("'월별확인사항' 시트 생성이 완료되었습니다.");
}
