const XlsxPopulate = require("xlsx-populate");
import * as path from "path";
import * as fs from "fs";

/**
 * Excel 파일에서 특정 셀의 '이수'를 '참여'로 변경하는 함수
 */
async function processExcelFile(): Promise<void> {
  try {
    console.log("Excel 파일 처리를 시작합니다...");

    // 입력 파일 경로
    const inputFilePath = path.join(__dirname, "../data/ex.xlsx");

    // 파일 존재 확인
    if (!fs.existsSync(inputFilePath)) {
      throw new Error(`입력 파일을 찾을 수 없습니다: ${inputFilePath}`);
    }

    console.log(`입력 파일: ${inputFilePath}`);

    // Excel 파일 로드
    const workbook = await XlsxPopulate.fromFileAsync(inputFilePath);

    // 워크시트 이름 확인
    const sheetNames = workbook.sheets().map((sheet: any) => sheet.name());
    console.log("사용 가능한 시트:", sheetNames);

    // 시트 찾기
    const targetSheetName = "데이터 입력 템플릿";

    let worksheet = workbook.sheet(targetSheetName);

    if (!worksheet) {
      worksheet = workbook.sheet(2);
    } else {
      console.log(`'${targetSheetName}' 시트를 찾았습니다.`);
    }

    console.log(`처리할 시트: ${worksheet.name()}`);

    // 시트의 사용된 범위 확인
    const usedRange = worksheet.usedRange();
    if (usedRange) {
      console.log(`사용된 범위: ${usedRange.address()}`);
    } else {
      console.log("사용된 범위를 찾을 수 없습니다.");
    }

    // 1단계: H2, H3 셀의 '이수'를 '참여'로 변경
    console.log("\n1단계: J13 셀 처리 중...");

    const value = worksheet.cell("J13").value();

    console.log(`H2 현재 값: ${value}`);

    if (value === 5236) {
      const targetValue = 5500;
      worksheet.cell("J13").value(targetValue);
      console.log(`J13: ${value} → ${targetValue}로 변경됨`);
    }

    // ex2.xlsx로 저장
    const output2Path = path.join(__dirname, "../ex2.xlsx");
    await workbook.toFileAsync(output2Path);
    console.log(`2단계 완료: ${output2Path} 저장됨`);

    console.log("\n모든 처리가 완료되었습니다!");
  } catch (error) {
    console.error("오류가 발생했습니다:", error);
    process.exit(1);
  }
}

// 스크립트 실행
if (require.main === module) {
  processExcelFile();
}

export { processExcelFile };
