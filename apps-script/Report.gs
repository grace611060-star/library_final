// 응답 시트 → 보기 좋은 구글 문서 정리
// Code.gs 와 같은 Apps Script 프로젝트에 새 파일(Report.gs)로 추가하세요.
// 시트를 새로고침하면 상단 메뉴에 [연구 데이터]가 생깁니다.

var COND_KO = { manual: '수동형', semi: '반자율형', auto: '완전자율형' };
var GROUPS = {
  'manual>auto>semi': '그룹 1',
  'auto>semi>manual': '그룹 2',
  'semi>manual>auto': '그룹 3'
};
var LABELS = {
  task: { typing: '노트북 작업(키보드)', reading: '책·필기 공부', video: '인강·영상 시청' },
  position: { window: '창가 쪽', door: '출입구 가까운 쪽', any: '상관없음' },
  outlet: { yes: '필요', no: '불필요' },
  gender: { male: '남성', female: '여성' },
  check: { '1': '내가 직접 골랐다', '2': 'AI 추천을 보고 골랐다', '3': 'AI가 정해 예약했다' },
  reason: {
    fast: '빠르게 끝낼 수 있어서', easy: '쉽고 편해서', control: '원하는 대로 결정할 수 있어서',
    trust: '결과를 믿을 수 있어서', effort: '신경 쓸 일이 적어서', fit: '나에게 맞는 좌석이라서', other: '기타'
  }
};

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
    return id && id.indexOf('TEST') !== 0;
  });
}

function v_(x) { return x === '' || x === null || x === undefined ? '-' : String(x); }
function yn_(x) { return x === '' || x === null || x === undefined ? '-' : (String(x) === '1' ? '예' : '아니오'); }
function map_(table, x) { return x === '' || x === null || x === undefined ? '-' : (table[String(x)] || String(x)); }
function koOrder_(order) {
  return String(order || '').split('>').map(function (c) { return COND_KO[c] || c; }).join(' → ');
}

function condRows_(o, c) {
  var ai = c !== 'manual';
  return [
    ['예약한 열람실', v_(o[c + 'Room'])],
    ['예약한 좌석', v_(o[c + 'Seat'])],
    ['예약까지 걸린 시간(초)', v_(o[c + 'ReserveSec'])],
    ['AI 질문 · 학습 종류', ai ? map_(LABELS.task, o[c + 'Task']) : '해당 없음'],
    ['AI 질문 · 선호 자리', ai ? map_(LABELS.position, o[c + 'Position']) : '해당 없음'],
    ['AI 질문 · 콘센트', ai ? map_(LABELS.outlet, o[c + 'Outlet']) : '해당 없음'],
    ['AI 추천 열람실 선택', c === 'semi' ? yn_(o.semiFollowRoom) : '해당 없음'],
    ['AI 추천 좌석 선택', c === 'semi' ? yn_(o.semiFollowRec) : '해당 없음'],
    ['AI 예약 좌석 변경', c === 'auto' ? yn_(o.autoChanged) : '해당 없음'],
    ['학습 화면 체류(초)', v_(o[c + 'StudySec'])],
    ['학습 건너뛰기', yn_(o[c + 'SkipToExtend'])],
    ['남은 시간 건너뛰기', yn_(o[c + 'SkipToSurvey'])],
    ['연장 여부', v_(o[c + 'Extend']) === '-' ? '-' : (String(o[c + 'Extend']) === '1' ? '연장' : '연장 안 함')],
    ['연장 반응 시간(초)', v_(o[c + 'ExtendSec'])],
    ['좌석 결정 방식 확인', map_(LABELS.check, o[c + 'Check'])],
    ['쉬움 (1~7)', v_(o[c + 'Ease'])],
    ['빠름 (1~7)', v_(o[c + 'Efficiency'])],
    ['통제감 (1~7)', v_(o[c + 'Control'])],
    ['신뢰 (1~7)', v_(o[c + 'Trust'])],
    ['만족 (1~7)', v_(o[c + 'Satisfaction'])]
  ];
}

function styleHeaderRow_(row) {
  for (var i = 0; i < row.getNumCells(); i++) {
    row.getCell(i).setBackgroundColor('#1F3A5F');
    row.getCell(i).editAsText().setForegroundColor('#FFFFFF').setBold(true);
  }
}

function makeReportDoc() {
  var rows = readRows_();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var stamp = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm');
  var doc = DocumentApp.create('도서관 연구 실험 데이터 정리 (' + stamp + ')');
  var body = doc.getBody();
  body.setMarginTop(48).setMarginBottom(48).setMarginLeft(48).setMarginRight(48);

  body.appendParagraph('도서관 열람실 예약 서비스 실험 데이터').setHeading(DocumentApp.ParagraphHeading.TITLE);
  body.appendParagraph('정리 시각: ' + stamp + ' · 참가자 ' + rows.length + '명 · 원본: ' + ss.getName());

  // 1. 참가자 한눈에 보기
  body.appendParagraph('1. 참가자 한눈에 보기').setHeading(DocumentApp.ParagraphHeading.HEADING1);
  var overview = [['참가자 ID', '그룹', '조건 순서', '가장 좋았던 방식', '이유']];
  rows.forEach(function (o) {
    var reason = map_(LABELS.reason, o.bestReason);
    if (String(o.bestReason) === 'other' && o.bestReasonOther) reason += ' (' + o.bestReasonOther + ')';
    overview.push([
      v_(o.participantId),
      GROUPS[o.conditionOrder] || '-',
      koOrder_(o.conditionOrder),
      map_(COND_KO, o.bestCondition),
      reason
    ]);
  });
  var t1 = body.appendTable(overview);
  styleHeaderRow_(t1.getRow(0));

  // 2. 그룹별 인원
  body.appendParagraph('2. 그룹별 인원').setHeading(DocumentApp.ParagraphHeading.HEADING1);
  var counts = [['그룹', '조건 순서', '인원']];
  Object.keys(GROUPS).forEach(function (k) {
    var n = rows.filter(function (o) { return o.conditionOrder === k; }).length;
    counts.push([GROUPS[k], koOrder_(k), String(n)]);
  });
  var t2 = body.appendTable(counts);
  styleHeaderRow_(t2.getRow(0));

  // 3. 참가자별 실험 데이터
  body.appendParagraph('3. 참가자별 실험 데이터').setHeading(DocumentApp.ParagraphHeading.HEADING1);
  rows.forEach(function (o, idx) {
    if (idx > 0) body.appendPageBreak();
    var order = String(o.conditionOrder || '').split('>').filter(String);
    body.appendParagraph(v_(o.participantId) + ' · ' + (GROUPS[o.conditionOrder] || '-'))
      .setHeading(DocumentApp.ParagraphHeading.HEADING2);
    body.appendParagraph('조건 순서: ' + koOrder_(o.conditionOrder));
    body.appendParagraph('나이 ' + v_(o.age) + ' · 성별 ' + map_(LABELS.gender, o.gender) +
      ' · 가장 좋았던 방식: ' + map_(COND_KO, o.bestCondition) +
      (o.testMode && String(o.testMode) === '1' ? ' · ⚠ 테스트 모드 응답(분석 제외)' : ''));

    var head = ['항목'].concat(order.map(function (c, i) { return (i + 1) + '번째 · ' + (COND_KO[c] || c); }));
    var table = [head];
    var per = order.map(function (c) { return condRows_(o, c); });
    if (per.length) {
      per[0].forEach(function (pair, r) {
        table.push([pair[0]].concat(per.map(function (rowsOfCond) { return rowsOfCond[r][1]; })));
      });
    }
    var t = body.appendTable(table);
    styleHeaderRow_(t.getRow(0));
  });

  doc.saveAndClose();
  var url = doc.getUrl();
  SpreadsheetApp.getUi().alert('구글 문서를 만들었어요.\n\n' + url);
  return url;
}
