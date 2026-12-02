/**
 * 어디감 랜딩 신청 폼 수신기 (Google Apps Script)
 *
 * 하는 일
 * - 랜딩의 신청 폼이 보낸 내용을 이 스프레드시트의 '신청' 시트에 한 줄씩 쌓는다.
 * - 첨부한 이력서 파일은 내 구글 드라이브의 '어디감 신청 이력서' 폴더에 저장하고, 시트에는 파일 링크를 적는다.
 *
 * 설치 방법은 README.md 참고.
 */

const SHEET_NAME = '신청';
const FOLDER_NAME = '어디감 신청 이력서';
const MAX_FILE_BYTES = 5 * 1024 * 1024; // 5MB
const HEADERS = [
  '접수 시각', '이메일', '신청 종류', '공고 링크', '이력서 파일',
  '이전·현재 직무', '준비 중인 직무', '궁금한 점', '개인정보 동의',
  '유입 경로(utm_source)', '광고 소재(utm_content)', '랜딩 주소'
];

function doPost(e) {
  try {
    const data = JSON.parse(e.postData.contents);

    // 스팸 방지: 사람에게 안 보이는 칸이 채워져 있으면 저장하지 않고 성공처럼 응답
    if (data.website) return json_({ ok: true });

    if (!data.email || !data.job_url || !data.privacy) {
      return json_({ ok: false, error: '필수 항목이 비어 있어요.' });
    }

    const sheet = getSheet_();

    let fileUrl = '';
    if (data.file && data.file.base64) {
      const bytes = Utilities.base64Decode(data.file.base64);
      if (bytes.length > MAX_FILE_BYTES) {
        return json_({ ok: false, error: '파일은 5MB 이하만 받을 수 있어요.' });
      }
      const stamp = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyyMMdd-HHmmss');
      const name = stamp + '_' + String(data.email).split('@')[0] + '_' + (data.file.name || 'resume');
      const blob = Utilities.newBlob(bytes, data.file.type || 'application/octet-stream', name);
      fileUrl = getFolder_().createFile(blob).getUrl();
    }

    sheet.appendRow([
      new Date(),
      data.email,
      data.type === 're' ? '재진단' : '처음 진단',
      data.job_url,
      fileUrl,
      data.current_role || '',
      data.target_role || '',
      data.memo || '',
      data.privacy ? '동의' : '',
      data.utm_source || '',
      data.utm_content || '',
      data.page || ''
    ]);

    return json_({ ok: true });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  }
}

// 브라우저로 웹 앱 주소를 열었을 때 살아 있는지 확인용
function doGet() {
  return json_({ ok: true, service: 'odigam-form' });
}

function getSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(HEADERS);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function getFolder_() {
  const it = DriveApp.getFoldersByName(FOLDER_NAME);
  return it.hasNext() ? it.next() : DriveApp.createFolder(FOLDER_NAME);
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
