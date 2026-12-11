/** 함께 잇는 의료 응답 수집기
 * 1) setupSurveySheet()를 한 번 실행해 시트를 생성합니다.
 * 2) 웹 앱으로 배포한 뒤 /exec URL을 survey.html 운영 설정에 입력합니다.
 */
const SHEET_NAME = '설문 응답';
function setupSurveySheet() {
  const props = PropertiesService.getScriptProperties();
  let id = props.getProperty('SPREADSHEET_ID');
  let ss = id ? SpreadsheetApp.openById(id) : SpreadsheetApp.create('함께 잇는 의료 - 설문 응답');
  if (!id) props.setProperty('SPREADSHEET_ID', ss.getId());
  let sheet = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(['제출시각','거주지역','의료접근성','분기문항','이동시간','개선 희망사항','불편 경험']);
    sheet.setFrozenRows(1);
  }
  Logger.log('응답 스프레드시트: ' + ss.getUrl());
  return ss.getUrl();
}
function doGet() { return ContentService.createTextOutput('함께 잇는 의료 설문 수집 서버 작동 중'); }
function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    const raw = e && e.parameter && e.parameter.payload;
    if (!raw) throw new Error('payload missing');
    const d = JSON.parse(raw);
    const access = ['매우 그렇다','그렇다','보통','그렇지 않다','전혀 그렇지 않다'];
    const travel = ['15분 이내','15~30분','30분~1시간','1시간 이상','잘 모르겠다'];
    if (!d.region || !access.includes(d.access) || !travel.includes(d.travel) || !d.branch) throw new Error('invalid fields');
    const id = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
    if (!id) throw new Error('Run setupSurveySheet first');
    lock.waitLock(10000);
    try {
      SpreadsheetApp.openById(id).getSheetByName(SHEET_NAME).appendRow([
        new Date(), clean(d.region,80), clean(d.access,40), clean(d.branch,100), clean(d.travel,40), clean(d.wish,1000), clean(d.experience,1500)
      ]);
    } finally { lock.releaseLock(); }
    return json({ok:true});
  } catch (err) { console.error(err); return json({ok:false}); }
}
function clean(v,n) { return String(v || '').replace(/[\u0000-\u001F]/g,' ').slice(0,n); }
function json(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
