/**
 * 아이안심톡(국립중앙의료원) 대처법 > 다빈도 증상 — 개인용 Apps Script
 * 출처: https://icaretok.nemc.or.kr/pec/portal/resp/respListPage.do
 * 참고용이며 응급 시 119/병원
 */

var APP_TITLE = '아이안심톡 다빈도 증상 대처법 (개인용)';

/** 웹앱 진입점 */
function doGet(e) {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle(APP_TITLE)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/** 내장 데이터 전체 (Data_*.gs 를 합침) */
function getData() {
  var data = dataMeta_();
  data.categories = [
    data01_(), data02_(), data03_(), data04_(), data05_(),
    data06_(), data07_(), data08_(), data09_(), data10_()
  ];
  return data;
}

/** 스프레드시트 메뉴 (스프레드시트에 바인딩된 스크립트일 때) */
function onOpen() {
  try {
    SpreadsheetApp.getUi()
      .createMenu('아이안심톡')
      .addItem('데이터 채우기', 'fillSpreadsheet')
      .addToUi();
  } catch (err) { /* 단독 스크립트면 무시 */ }
}

/** 텍스트 블록 → 평문 */
function blocksToText_(blocks) {
  var parts = [];
  (blocks || []).forEach(function (b) {
    if (b.type === 'text') {
      parts.push(b.text);
    } else if (b.type === 'card') {
      parts.push([b.title, b.subtitle, b.text].filter(String).join('\n'));
    }
    (b.links || []).forEach(function (l) { parts.push('[' + l.label + '] ' + l.url); });
  });
  return parts.join('\n\n');
}

/**
 * 스프레드시트에 데이터 채우기.
 * - 스프레드시트에 바인딩된 스크립트면 그 시트에 채움
 * - 단독 스크립트면 새 스프레드시트를 만들고 URL을 로그에 출력 (ID는 스크립트 속성에 저장)
 * 시트: '증상목록'(10개 증상) / '대처법상세'(증상·세부증상·구분별 내용)
 */
function fillSpreadsheet() {
  var data = getData();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var props = PropertiesService.getScriptProperties();
  if (!ss) {
    var id = props.getProperty('SHEET_ID');
    if (id) {
      try { ss = SpreadsheetApp.openById(id); } catch (err) { ss = null; }
    }
    if (!ss) {
      ss = SpreadsheetApp.create('아이안심톡 다빈도 증상 대처법');
      props.setProperty('SHEET_ID', ss.getId());
    }
  }

  var s1 = ss.getSheetByName('증상목록') || ss.insertSheet('증상목록');
  var s2 = ss.getSheetByName('대처법상세') || ss.insertSheet('대처법상세');
  s1.clear(); s2.clear();

  var rows1 = [['번호', '증상', '설명', '세부증상 수', '안내 문구', '출처URL']];
  data.categories.forEach(function (c, i) {
    rows1.push([i + 1, c.title, c.summary, c.subs.length, c.intro, c.sourceUrl]);
  });
  s1.getRange(1, 1, rows1.length, rows1[0].length).setValues(rows1);

  var rows2 = [['증상', '세부증상', '구분', '내용', '출처', '출처URL']];
  data.categories.forEach(function (c) {
    c.subs.forEach(function (s) {
      s.sections.forEach(function (sec) {
        rows2.push([c.title, s.title, sec.kindLabel, blocksToText_(sec.blocks),
          '아이안심톡(국립중앙의료원)', c.sourceUrl]);
      });
    });
  });
  s2.getRange(1, 1, rows2.length, rows2[0].length).setValues(rows2);

  [s1, s2].forEach(function (sh) {
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, sh.getLastColumn()).setFontWeight('bold').setBackground('#f0f0f0');
    sh.getDataRange().setVerticalAlignment('top');
  });
  s1.setColumnWidth(2, 160); s1.setColumnWidth(3, 320); s1.setColumnWidth(5, 400);
  s2.setColumnWidth(1, 140); s2.setColumnWidth(2, 220); s2.setColumnWidth(3, 130); s2.setColumnWidth(4, 600);
  s2.getRange(2, 4, rows2.length - 1, 1).setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP);
  s1.getRange(2, 3, rows1.length - 1, 3).setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP);

  var def = ss.getSheetByName('시트1') || ss.getSheetByName('Sheet1');
  if (def && ss.getSheets().length > 1) ss.deleteSheet(def);

  Logger.log('완료: ' + ss.getUrl() + ' (증상 ' + (rows1.length - 1) + '개, 상세 ' + (rows2.length - 1) + '행)');
  return ss.getUrl();
}
