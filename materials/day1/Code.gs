// 스프레드시트에서 연 Apps Script 편집기에서 한 번 실행하세요.
function setup() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  if (!spreadsheet) {
    throw new Error('구글 스프레드시트의 확장 프로그램 → Apps Script에서 실행해 주세요.');
  }

  PropertiesService.getScriptProperties()
    .setProperty('SPREADSHEET_ID', spreadsheet.getId());

  // 기존 시트가 있으면 내용은 전혀 바꾸지 않습니다.
  if (!spreadsheet.getSheetByName('문제')) {
    const sheet = spreadsheet.insertSheet('문제');
    sheet.getRange(1, 1, 11, 2).setValues([
      ['단', '곱하는 수'],
      [2, 3], [3, 4], [4, 5], [5, 6], [6, 7],
      [7, 8], [8, 9], [9, 6], [3, 7], [4, 8]
    ]);
  }
}

// 웹앱 주소를 열면 index.html을 보여 줍니다.
function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('구구단 도전!')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function getQuestions() {
  const id = PropertiesService.getScriptProperties()
    .getProperty('SPREADSHEET_ID');
  if (!id) {
    throw new Error('교사 안내: Apps Script 편집기에서 setup()을 먼저 실행해 주세요.');
  }

  // 웹앱에서는 활성 시트 대신 저장한 ID로 연결합니다.
  let spreadsheet;
  try {
    spreadsheet = SpreadsheetApp.openById(id);
  } catch (error) {
    throw new Error('시트에 연결할 수 없어요. 교사가 시트 접근 권한과 setup() 실행 여부를 확인해 주세요.');
  }

  const sheet = spreadsheet.getSheetByName('문제');
  if (!sheet || sheet.getLastRow() < 2) return [];

  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 2).getValues();
  const questions = [];

  rows.forEach(function (row) {
    // 빈칸, 날짜, 체크박스 등은 숫자로 취급하지 않습니다.
    const values = row.map(function (value) {
      if (typeof value === 'number') return value;
      if (typeof value === 'string' && value.trim() !== '') return Number(value);
      return NaN;
    });
    const a = values[0];
    const b = values[1];
    if (Number.isInteger(a) && a >= 1 && a <= 9 &&
        Number.isInteger(b) && b >= 1 && b <= 9) {
      questions.push({ a: a, b: b });
    }
  });

  return questions;
}