// 응답 시트 → 코드북 4개(완전자율형·반자율형·수동형·최종 설문) 구성의 구글 문서
// Code.gs 와 같은 Apps Script 프로젝트의 Report.gs 에 이 코드 전체를 붙여 넣으세요.
// 시트를 새로고침하면 상단 메뉴 [연구 데이터 → 구글 문서로 정리하기]가 생깁니다.

var COND_KO = { manual: '수동형', semi: '반자율형', auto: '완전자율형' };
var GROUPS = {
  'manual>auto>semi': '그룹 1',
  'auto>semi>manual': '그룹 2',
  'semi>manual>auto': '그룹 3'
};
var LABELS = {
  task: { typing: '노트북', reading: '책·필기', video: '인강·영상' },
  position: { window: '창가', door: '출입구', any: '상관없음' },
  outlet: { yes: '필요', no: '불필요' },
  room: { general: '일반 열람실', laptop: '노트북 구역' },
  check: { '1': '직접 고름', '2': 'AI 추천 보고 고름', '3': 'AI가 예약' },
  gender: { male: '남성', female: '여성' },
  reason: {
    fast: '빠르게 끝낼 수 있어서', easy: '쉽고 편해서', control: '원하는 대로 결정할 수 있어서',
    trust: '결과를 믿을 수 있어서', effort: '신경 쓸 일이 적어서', fit: '나에게 맞는 좌석이라서', other: '기타'
  }
};
var LIKERT = [
  ['Ease', '쉬움'], ['Efficiency', '빠름'], ['Control', '통제감'], ['Trust', '신뢰'], ['Satisfaction', '만족']
];

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('연구 데이터')
    .addItem('구글 문서로 정리하기', 'makeReportDoc')
    .addToUi();
}

function readRows_() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
  var values = sheet.getDataRange().getValues();
  if (values.length < 2) return [];
  var header = values[0];
  return values.slice(1).map(function (r) {
    var o = {};
    header.forEach(function (h, i) { o[h] = r[i]; });
    return o;
  }).filter(function (o) {
    var id = String(o.participantId || '');
    return id && id.toUpperCase().indexOf('TEST') !== 0;
  }).sort(function (a, b) {
    return String(a.participantId).localeCompare(String(b.participantId));
  });
}

function empty_(x) { return x === '' || x === null || x === undefined; }
function v_(x) { return empty_(x) ? '-' : String(x); }
function yn_(x) { return empty_(x) ? '-' : (String(x) === '1' ? '예' : '아니오'); }
function map_(table, x) { return empty_(x) ? '-' : (table[String(x)] || String(x)); }
function koOrder_(order) {
  return String(order || '').split('>').map(function (c) { return COND_KO[c] || c; }).join(' → ');
}
function mean_(rows, key) {
  var nums = rows.map(function (o) { return o[key]; })
    .filter(function (x) { return !empty_(x) && !isNaN(Number(x)); })
    .map(Number);
  if (!nums.length) return '-';
  var m = nums.reduce(function (a, b) { return a + b; }, 0) / nums.length;
  return (Math.round(m * 100) / 100).toFixed(2);
}

function addTable_(body, data, opts) {
  opts = opts || {};
  var t = body.appendTable(data);
  t.setBorderColor('#C9D3E0');
  for (var r = 0; r < t.getNumRows(); r++) {
    var row = t.getRow(r);
    for (var c = 0; c < row.getNumCells(); c++) {
      var cell = row.getCell(c);
      cell.setPaddingTop(2).setPaddingBottom(2).setPaddingLeft(4).setPaddingRight(4);
      var text = cell.editAsText();
      text.setFontSize(opts.fontSize || 9);
      if (r === 0) {
        cell.setBackgroundColor('#1F3A5F');
        text.setForegroundColor('#FFFFFF').setBold(true);
      } else if (opts.lastRowIsSummary && r === t.getNumRows() - 1) {
        cell.setBackgroundColor('#EEF3FA');
        text.setBold(true);
      }
    }
  }
  return t;
}

function note_(body, text) {
  var p = body.appendParagraph(text);
  p.editAsText().setFontSize(9).setForegroundColor('#6B7280');
  return p;
}

function conditionSection_(body, rows, c, num) {
  body.appendPageBreak();
  body.appendParagraph(num + '. ' + COND_KO[c] + ' (' + c + ')').setHeading(DocumentApp.ParagraphHeading.HEADING1);
  note_(body, '코드북: ' + num + '_' + COND_KO[c] + '_' + c + '.xlsx · 체험 순서 = 이 조건을 몇 번째로 체험했는지');

  // (1) 행동 데이터
  body.appendParagraph('행동 데이터').setHeading(DocumentApp.ParagraphHeading.HEADING2);
  var head = ['참가자 ID', '체험 순서'];
  if (c !== 'manual') head = head.concat(['학습 종류', '선호 자리', '콘센트']);
  head = head.concat(['열람실', '좌석', '예약 시간(초)']);
  if (c === 'semi') head = head.concat(['추천 열람실 선택', '추천 좌석 선택']);
  if (c === 'auto') head = head.concat(['AI 좌석 변경']);
  head = head.concat(['학습 체류(초)', '연장', '연장 반응(초)']);
  var data = [head];
  rows.forEach(function (o) {
    var r = [v_(o.participantId), empty_(o[c + 'Order']) ? '-' : o[c + 'Order'] + '번째'];
    if (c !== 'manual') {
      r = r.concat([map_(LABELS.task, o[c + 'Task']), map_(LABELS.position, o[c + 'Position']), map_(LABELS.outlet, o[c + 'Outlet'])]);
    }
    r = r.concat([map_(LABELS.room, o[c + 'Room']), v_(o[c + 'Seat']), v_(o[c + 'ReserveSec'])]);
    if (c === 'semi') r = r.concat([yn_(o.semiFollowRoom), yn_(o.semiFollowRec)]);
    if (c === 'auto') r = r.concat([yn_(o.autoChanged)]);
    r = r.concat([
      v_(o[c + 'StudySec']),
      empty_(o[c + 'Extend']) ? '-' : (String(o[c + 'Extend']) === '1' ? '연장' : '안 함'),
      v_(o[c + 'ExtendSec'])
    ]);
    data.push(r);
  });
  addTable_(body, data, { fontSize: 8 });

  // (2) 체험 후 설문
  body.appendParagraph('체험 후 설문 (1~7점)').setHeading(DocumentApp.ParagraphHeading.HEADING2);
  var sHead = ['참가자 ID', '좌석 결정 방식 확인'].concat(LIKERT.map(function (l) { return l[1]; }));
  var sData = [sHead];
  rows.forEach(function (o) {
    sData.push([v_(o.participantId), map_(LABELS.check, o[c + 'Check'])]
      .concat(LIKERT.map(function (l) { return v_(o[c + l[0]]); })));
  });
  sData.push(['평균', ''].concat(LIKERT.map(function (l) { return mean_(rows, c + l[0]); })));
  addTable_(body, sData, { lastRowIsSummary: true });
}

function makeReportDoc() {
  var rows = readRows_();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var stamp = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm');
  var doc = DocumentApp.create('도서관 연구 실험 데이터 정리 (' + stamp + ')');
  var body = doc.getBody();
  // 가로 방향(A4) — 표가 넓어서 가로로 봅니다.
  body.setPageWidth(842).setPageHeight(595);
  body.setMarginTop(36).setMarginBottom(36).setMarginLeft(36).setMarginRight(36);

  body.appendParagraph('도서관 열람실 예약 서비스 실험 데이터').setHeading(DocumentApp.ParagraphHeading.TITLE);
  note_(body, '정리 시각: ' + stamp + ' · 참가자 ' + rows.length + '명 · 원본 시트: ' + ss.getName() +
    ' · ID가 TEST로 시작하는 응답은 제외했습니다.');

  // 0. 참가자와 조건 순서
  body.appendParagraph('0. 참가자와 조건 순서').setHeading(DocumentApp.ParagraphHeading.HEADING1);
  var ov = [['참가자 ID', '그룹', '조건 순서', '나이', '성별', '제출 시각']];
  rows.forEach(function (o) {
    ov.push([
      v_(o.participantId), GROUPS[o.conditionOrder] || '-', koOrder_(o.conditionOrder),
      v_(o.age), map_(LABELS.gender, o.gender), v_(o.receivedAt)
    ]);
  });
  addTable_(body, ov);
  body.appendParagraph('');
  var counts = [['그룹', '조건 순서', '인원']];
  Object.keys(GROUPS).forEach(function (k) {
    counts.push([GROUPS[k], koOrder_(k), String(rows.filter(function (o) { return o.conditionOrder === k; }).length)]);
  });
  addTable_(body, counts);

  // 1~3. 조건별
  conditionSection_(body, rows, 'auto', 1);
  conditionSection_(body, rows, 'semi', 2);
  conditionSection_(body, rows, 'manual', 3);

  // 4. 최종 설문
  body.appendPageBreak();
  body.appendParagraph('4. 최종 설문').setHeading(DocumentApp.ParagraphHeading.HEADING1);
  note_(body, '코드북: 4_최종설문.xlsx');
  var fin = [['참가자 ID', '조건 순서', '가장 좋았던 방식', '그 방식을 고른 이유', '기타 이유']];
  rows.forEach(function (o) {
    fin.push([
      v_(o.participantId), koOrder_(o.conditionOrder), map_(COND_KO, o.bestCondition),
      map_(LABELS.reason, o.bestReason),
      String(o.bestReason) === 'other' ? v_(o.bestReasonOther) : '-'
    ]);
  });
  addTable_(body, fin);
  body.appendParagraph('');
  var best = [['방식', '가장 좋았다고 고른 인원']];
  ['auto', 'semi', 'manual'].forEach(function (c) {
    best.push([COND_KO[c], String(rows.filter(function (o) { return o.bestCondition === c; }).length)]);
  });
  addTable_(body, best);

  doc.saveAndClose();
  var url = doc.getUrl();
  SpreadsheetApp.getUi().alert('구글 문서를 만들었어요.\n\n' + url);
  return url;
}
