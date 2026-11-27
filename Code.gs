/**
 * [고교 내신 5등급제 계산기] Google Apps Script 백엔드 (Code.gs)
 * - Google Apps Script 웹앱 단독 실행(doGet) 및 Vercel 등 외부 정적 호스팅 연동(doPost) 모두 지원
 *
 * [설정 및 배포 안내]
 * 1. 구글 스프레드시트 생성 후 주소창의 ID를 복사하여 아래 SHEET_ID에 붙여넣으세요.
 *    (예: https://docs.google.com/spreadsheets/d/여기가_시트_ID_입니다/edit)
 *    ※ 스프레드시트 메뉴 [확장 프로그램] -> [Apps Script]로 열었다면 비워두셔도 자동 연결됩니다.
 * 2. 우측 상단 [배포] -> [새 배포] 클릭
 * 3. 유형 선택(톱니바퀴) -> [웹 앱] 선택
 * 4. 다음 사용자 권한으로 실행: '나(본인 이메일)'
 * 5. 액세스 권한이 있는 사용자: '모든 사용자' (Vercel 등 외부 사이트에서 저장하려면 반드시 '모든 사용자'로 설정)
 * 6. [배포] 클릭 후 생성된 웹 앱 URL(/exec)을 복사하여:
 *    - index.html 상단의 GAS_WEB_APP_URL에 입력하거나,
 *    - Vercel 배포 후 화면 우측 상단 [연동 설정] 버튼에서 붙여넣기 하세요.
 */

const SHEET_ID = ''; // 독립 스크립트인 경우 여기에 스프레드시트 ID 입력 (바인딩된 스크립트는 빈칸 유지)
const SHEET_NAME = '내신성적기록'; // 데이터가 저장될 시트 이름

/**
 * 웹앱 초기 로드 함수 (Google Apps Script 직접 접속 시)
 */
function doGet(e) {
  try {
    return HtmlService.createHtmlOutputFromFile('index')
      .setTitle('고교 내신 5등급제 계산기')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1.0')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  } catch (error) {
    return HtmlService.createHtmlOutput(
      '<div style="font-family:sans-serif; padding:20px; color:#e11d48;">' +
      '<h2>오류가 발생했습니다</h2>' +
      '<p>index.html 파일을 찾을 수 없거나 로드할 수 없습니다. 파일명이 정확히 <b>index</b>인지 확인해주세요.</p>' +
      '<pre>' + error.toString() + '</pre></div>'
    );
  }
}

/**
 * 외부 호스팅(Vercel 등)에서 fetch POST 요청으로 성적 데이터를 저장할 때 호출되는 엔드포인트
 */
function doPost(e) {
  try {
    let payload = null;
    if (e && e.postData && e.postData.contents) {
      payload = JSON.parse(e.postData.contents);
    } else if (e && e.parameter && e.parameter.payload) {
      payload = JSON.parse(e.parameter.payload);
    }

    if (!payload) {
      return createJsonResponse({
        success: false,
        message: '전송된 데이터가 비어 있습니다.'
      });
    }

    const result = saveGradeRecords(payload);
    return createJsonResponse(result);
  } catch (error) {
    return createJsonResponse({
      success: false,
      message: '요청 처리 중 오류가 발생했습니다: ' + error.message
    });
  }
}

/**
 * JSON 응답 생성 헬퍼
 */
function createJsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * 프론트엔드에서 전달받은 성적 데이터를 구글 스프레드시트에 기록하는 함수
 * @param {Object} payload - { totalStudents, totalCredits, avgGrade, subjects: [...] }
 */
function saveGradeRecords(payload) {
  try {
    // 1. 스프레드시트 연결
    const ss = SHEET_ID
      ? SpreadsheetApp.openById(SHEET_ID)
      : SpreadsheetApp.getActiveSpreadsheet();

    if (!ss) {
      throw new Error('연결된 스프레드시트를 찾을 수 없습니다. Code.gs 상단의 SHEET_ID를 확인해주세요.');
    }

    // 2. 시트 가져오기 (없으면 자동 생성 및 헤더 세팅)
    let sheet = ss.getSheetByName(SHEET_NAME);
    if (!sheet) {
      sheet = ss.insertSheet(SHEET_NAME);
      const headers = [
        '저장 일시',
        '전교생 수',
        '과목명',
        '이수단위',
        '내 석차',
        '동석차 수',
        '산출 등급',
        '상위 백분율(%)',
        '총 이수단위',
        '전체 평균 등급'
      ];
      sheet.appendRow(headers);

      // 헤더 스타일링 (깔끔한 에듀테크 테마 적용)
      const headerRange = sheet.getRange(1, 1, 1, headers.length);
      headerRange.setBackground('#4F46E5')
                 .setFontColor('#FFFFFF')
                 .setFontWeight('bold')
                 .setHorizontalAlignment('center');
      sheet.setFrozenRows(1);
    }

    // 3. 한국 시간(KST) 기준 현재 일시 포맷팅
    const now = new Date();
    const timestamp = Utilities.formatDate(now, 'Asia/Seoul', 'yyyy-MM-dd HH:mm:ss');

    // 4. 저장할 행(Row) 데이터 구성
    const subjects = Array.isArray(payload.subjects) ? payload.subjects : [];
    const rowsToAdd = subjects.map(sub => [
      timestamp,
      Number(payload.totalStudents),
      sub.name || '미입력 과목',
      Number(sub.credits),
      Number(sub.rank),
      Number(sub.tieCount),
      Number(sub.grade),
      Number(sub.percentile),
      Number(payload.totalCredits),
      Number(payload.avgGrade)
    ]);

    if (rowsToAdd.length === 0) {
      return { success: false, message: '저장할 유효한 과목 데이터가 없습니다.' };
    }

    // 5. 시트 마지막 행 아래에 일괄 데이터 삽입 (성능 최적화)
    const lastRow = sheet.getLastRow();
    sheet.getRange(lastRow + 1, 1, rowsToAdd.length, rowsToAdd[0].length).setValues(rowsToAdd);

    return {
      success: true,
      message: `구글 시트('${SHEET_NAME}')에 총 ${rowsToAdd.length}개 과목의 기록이 성공적으로 저장되었습니다!`
    };

  } catch (error) {
    return {
      success: false,
      message: '저장 중 오류가 발생했습니다: ' + error.message
    };
  }
}
