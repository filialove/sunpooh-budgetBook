/**
 * Family Hub - Server Side Code v3.3 (API Fix: gemini-1.5-flash-001)
 */

const SPREADSHEET_ID = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
const GEMINI_API_KEY = PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY');

function doGet() {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setTitle('우리만의 공간 Family Hub');
}

/**
 * 🛠️ 데이터베이스 초기화
 */
function setupDatabase() {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheets = [
      { name: 'AccountBook', columns: ['날짜', '장소', '목적', '세부내용', '금액', '이미지URL', '등록자', '타임스탬프'] },
      { name: 'Missions', columns: ['미션명', '등록일', '완료여부', '인증사진URL', '포인트', '등록자', '타임스탬프'] },
      { name: 'Diary', columns: ['날짜', '구분', '작성자', '내용', '공개일(타임캡슐)', '타임스탬프'] },
      { name: 'Rewards', columns: ['날짜', '구분(획득/사용)', '내용', '포인트변동', '잔여포인트', '사용자'] }
    ];

    sheets.forEach(info => {
      let sheet = ss.getSheetByName(info.name);
      if (!sheet) sheet = ss.insertSheet(info.name);
      if (sheet.getLastRow() === 0) {
        sheet.getRange(1, 1, 1, info.columns.length).setValues([info.columns]);
        sheet.setFrozenRows(1);
      }
    });
    return "✅ 데이터베이스 초기화 완료! 모든 시트가 준비되었습니다.";
  } catch (e) {
    return "❌ 오류: " + e.toString() + "\n(스크립트 속성에 SPREADSHEET_ID가 정확한지 확인해주세요)";
  }
}

// =========================================
// 🧠 AI & Voice Features
// =========================================

function processVoiceCommand(text) {
  // 모델명 수정: gemini-1.5-flash-001 (명확한 버전 지정)
  const prompt = `Analyze: "${text}". fields: date(YYYY-MM-DD), amount(number), purpose(식비/주거/교통/문화/쇼핑/기타), detail, place. RETURN JSON ONLY.`;
  try { return { success: true, data: callGeminiText(prompt) }; } 
  catch (e) { return { success: false, error: e.toString() }; }
}

function processReceiptImage(base64Data, mimeType, filename) {
  try {
    const folder = getFolder();
    const blob = Utilities.newBlob(Utilities.base64Decode(base64Data), mimeType, filename);
    // 이미지 파일 저장 (옵션)
    const file = folder.createFile(blob);
    
    // AI 분석
    const result = callGeminiImage(blob);
    return { success: true, data: { ...result, imageUrl: file.getUrl() } };
  } catch (e) { return { success: false, error: e.toString() }; }
}

// =========================================
// 🎯 Mission Features
// =========================================

function addMission(missionName, points) {
  return appendRow('Missions', [
    missionName, 
    new Date().toISOString().split('T')[0], 
    false, '', points, 'User'
  ]);
}

function completeMissionWithPhoto(missionName, base64Data, mimeType) {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheetByName('Missions');
    const data = sheet.getDataRange().getValues();
    
    let found = false;
    for (let i = data.length - 1; i >= 1; i--) {
      if (data[i][0] == missionName && data[i][2] == false) {
        const folder = getFolder();
        const blob = Utilities.newBlob(Utilities.base64Decode(base64Data), mimeType, 'mission_proof.png');
        const file = folder.createFile(blob);
        
        sheet.getRange(i + 1, 3).setValue(true);
        sheet.getRange(i + 1, 4).setValue(file.getUrl());
        found = true;
        
        const points = data[i][4];
        appendRow('Rewards', [new Date().toISOString().split('T')[0], '획득', `미션클리어: ${missionName}`, points, 0, 'User']);
        
        return { success: true, message: `🎉 인증 완료! ${points}P 획득!` };
      }
    }
    if(!found) return { success: false, error: '해당하는 미제출 미션을 찾을 수 없어요.' };
  } catch(e) { return { success: false, error: e.toString() }; }
}

// =========================================
// 💾 Data Loading & Saving
// =========================================

function loadRecentData(type) {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    if (type === 'AccountBook') {
      const sheet = ss.getSheetByName('AccountBook');
      if (sheet.getLastRow() <= 1) return [];
      const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 7).getValues();
      return rows.reverse().slice(0, 10);
    }
    if (type === 'Missions') {
      const sheet = ss.getSheetByName('Missions');
      if (sheet.getLastRow() <= 1) return [];
      const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 6).getValues();
      return rows.reverse().map(r => ({ name: r[0], date: r[1], isDone: r[2], photo: r[3], points: r[4] }));
    }
    if (type === 'Diary') {
      const sheet = ss.getSheetByName('Diary');
      if (sheet.getLastRow() <= 1) return [];
      const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 5).getValues();
      const today = new Date().toISOString().split('T')[0];
      return rows.reverse().slice(0, 20).map(row => {
        if (row[4] && row[4] > today) row[3] = "🔒 타임캡슐 (공개일: " + row[4].toISOString().slice(0,10) + ")";
        return row;
      });
    }
    return [];
  } catch (e) { return []; }
}

function saveAccountEntry(data) {
  return appendRow('AccountBook', [data.date, data.place||'', data.purpose, data.detail, data.amount, data.imageUrl||'', 'User']);
}

function saveDiaryEntry(data) {
  return appendRow('Diary', [data.date, data.isPublic?'공유':'개인', 'User', data.content, data.isTimeCapsule?data.openDate:'']);
}

function getFolder() {
  const name = 'FamilyHub_Files';
  const folders = DriveApp.getFoldersByName(name);
  return folders.hasNext() ? folders.next() : DriveApp.createFolder(name);
}

function appendRow(name, data) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  ss.getSheetByName(name).appendRow([...data, new Date()]);
  return { success: true };
}

// =========================================
// 🤖 API Callers
// =========================================

// 모델명을 정확한 버전 스트링으로 변경
const GEMINI_MODEL = 'gemini-2.0-flash-lite';

function callGeminiText(prompt) {
  const url = `https://generativelanguage.googleapis.com/v1beta/models/${GEMINI_MODEL}:generateContent?key=${GEMINI_API_KEY}`;
  const payload = { contents: [{ parts: [{ text: prompt }] }] };
  return fetchGemini(url, payload);
}

function callGeminiText(prompt) {
  const url = `https://generativelanguage.googleapis.com/v1beta/models/${GEMINI_MODEL}:generateContent?key=${GEMINI_API_KEY}`;
  const payload = { contents: [{ parts: [{ text: prompt }] }] };
  return fetchGemini(url, payload);
}

function callGeminiImage(blob) {
  const url = `https://generativelanguage.googleapis.com/v1beta/models/${GEMINI_MODEL}:generateContent?key=${GEMINI_API_KEY}`;
  const payload = {
    contents: [{
      parts: [
        { text: "Analyze receipt. Return JSON only. Fields: date(YYYY-MM-DD), place, purpose(식비/주거/교통/문화/쇼핑/기타), detail, amount(number)." },
        { inline_data: { mime_type: blob.getContentType(), data: Utilities.base64Encode(blob.getBytes()) } }
      ]
    }]
  };
  return fetchGemini(url, payload);
}

function fetchGemini(url, payload) {
  const options = { method: 'post', contentType: 'application/json', payload: JSON.stringify(payload), muteHttpExceptions: true };
  const res = UrlFetchApp.fetch(url, options);
  const json = JSON.parse(res.getContentText());
  if (json.error) throw new Error(json.error.message);
  let text = json.candidates[0].content.parts[0].text;
  return JSON.parse(text.replace(/```json/g, '').replace(/```/g, '').trim());
}
