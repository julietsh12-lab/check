/**
 * =====================================================================
 * 학교 업무 일정 체크리스트 - Google Apps Script
 * 버전: 1.0
 * 대상: 교사 1인 개인 시트 (학기 단위 관리)
 * =====================================================================
 */

// ──────────────────────────────────────────────
// 상수 정의
// ──────────────────────────────────────────────
const SHEET_NAMES = {
  CHECKLIST: '체크리스트',
  ARCHIVE:   '완료 아카이브',
  STATS:     '통계',
};

const COL = {
  DONE:      1,  // 완료 여부 (체크박스)
  TASK:      2,  // 업무명
  CATEGORY:  3,  // 카테고리
  PRIORITY:  4,  // 우선순위
  DUE_DATE:  5,  // 마감일
  DUE_TIME:  6,  // 마감시간
  MEMO:      7,  // 메모
  REG_DATE:  8,  // 등록일
};

const HEADERS = [
  '완료 여부', '업무명', '카테고리', '우선순위',
  '마감일', '마감시간', '메모', '등록일',
];

const CATEGORIES = [
  '수업준비', '행정업무', '생활지도', '연구·연수', '디지털교육연구대회', '기타',
];

const PRIORITIES = ['🔴 높음', '🟡 보통', '🟢 낮음'];

const COLORS = {
  HEADER_BG:        '#1A237E',  // 진한 파란색
  HEADER_FG:        '#FFFFFF',
  HIGH_BG:          '#FFEBEE',  // 높음 - 연빨강
  MED_BG:           '#FFFDE7',  // 보통 - 연노랑
  LOW_BG:           '#E8F5E9',  // 낮음 - 연초록
  DEFAULT_BG:       '#FFFFFF',
  D_DAY:            '#EF5350',  // 빨강
  D_1:              '#FF7043',  // 주황
  D_3:              '#FFF176',  // 노랑
  ARCHIVE_HEADER:   '#37474F',
  STATS_HEADER:     '#0D47A1',
};

// ──────────────────────────────────────────────
// 1. onOpen: 커스텀 메뉴 생성
// ──────────────────────────────────────────────
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('📋 업무관리')
    .addItem('✏️ 새 업무 추가',           'addNewTask')
    .addSeparator()
    .addItem('📦 완료 항목 정리',          'archiveCompletedTasks')
    .addItem('📊 통계 새로고침',           'refreshStats')
    .addSeparator()
    .addItem('📧 오늘의 업무 이메일 발송', 'sendTodayTasksEmail')
    .addSeparator()
    .addItem('🔧 시트 초기 세팅',         'initializeSheets')
    .addItem('🎨 서식 새로고침',           'applyAllFormatting')
    .addToUi();
}

// ──────────────────────────────────────────────
// 2. onEdit: 체크박스 ON 감지 → 아카이브 이동
// ──────────────────────────────────────────────
function onEdit(e) {
  const sheet = e.range.getSheet();
  if (sheet.getName() !== SHEET_NAMES.CHECKLIST) return;

  const row = e.range.getRow();
  const col = e.range.getColumn();

  // 체크박스(완료 여부) 컬럼 변경 감지
  if (col === COL.DONE && row > 1) {
    const val = e.range.getValue();
    if (val === true) {
      // 잠깐 딜레이 후 이동 (체크박스 시각 반영 보장)
      Utilities.sleep(300);
      archiveSingleRow(sheet, row);
    }
  }
}

// ──────────────────────────────────────────────
// 3. 시트 초기 세팅
// ──────────────────────────────────────────────
function initializeSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  setupChecklistSheet(ss);
  setupArchiveSheet(ss);
  setupStatsSheet(ss);

  SpreadsheetApp.getUi().alert(
    '✅ 초기 세팅 완료!\n\n' +
    '• [체크리스트] 시트: 업무 입력 및 관리\n' +
    '• [완료 아카이브] 시트: 완료 항목 자동 보관\n' +
    '• [통계] 시트: 카테고리·기간별 완료율\n\n' +
    '이제 업무를 추가해 보세요! 📋'
  );
}

function setupChecklistSheet(ss) {
  let sheet = ss.getSheetByName(SHEET_NAMES.CHECKLIST);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAMES.CHECKLIST);
    // 첫 번째 시트로 이동
    ss.moveActiveSheet(0);
  } else {
    sheet.clearContents();
    sheet.clearFormats();
  }

  // 헤더 설정
  const headerRange = sheet.getRange(1, 1, 1, HEADERS.length);
  headerRange.setValues([HEADERS]);
  styleHeader(headerRange, COLORS.HEADER_BG);

  // 컬럼 너비 설정 (모바일 친화적)
  sheet.setColumnWidth(COL.DONE,     60);
  sheet.setColumnWidth(COL.TASK,    220);
  sheet.setColumnWidth(COL.CATEGORY,120);
  sheet.setColumnWidth(COL.PRIORITY, 90);
  sheet.setColumnWidth(COL.DUE_DATE,100);
  sheet.setColumnWidth(COL.DUE_TIME, 90);
  sheet.setColumnWidth(COL.MEMO,    200);
  sheet.setColumnWidth(COL.REG_DATE,110);

  // 데이터 유효성 검사 설정 (2~200행)
  const dataRows = 199;
  const startRow = 2;

  // 체크박스
  sheet.getRange(startRow, COL.DONE, dataRows, 1)
    .insertCheckboxes();

  // 카테고리 드롭다운
  const catRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(CATEGORIES, true)
    .setAllowInvalid(false)
    .build();
  sheet.getRange(startRow, COL.CATEGORY, dataRows, 1).setDataValidation(catRule);

  // 우선순위 드롭다운
  const priRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(PRIORITIES, true)
    .setAllowInvalid(false)
    .build();
  sheet.getRange(startRow, COL.PRIORITY, dataRows, 1).setDataValidation(priRule);

  // 마감일 날짜 형식
  sheet.getRange(startRow, COL.DUE_DATE, dataRows, 1)
    .setNumberFormat('yyyy-mm-dd');

  // 마감시간 형식
  sheet.getRange(startRow, COL.DUE_TIME, dataRows, 1)
    .setNumberFormat('HH:mm');

  // 등록일 자동 형식
  sheet.getRange(startRow, COL.REG_DATE, dataRows, 1)
    .setNumberFormat('yyyy-mm-dd HH:mm');

  // 행 고정 및 필터
  sheet.setFrozenRows(1);
  sheet.getRange(1, 1, 1, HEADERS.length).createFilter();

  // 샘플 데이터
  insertSampleData(sheet);
  applyRowFormatting(sheet);
}

function setupArchiveSheet(ss) {
  let sheet = ss.getSheetByName(SHEET_NAMES.ARCHIVE);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAMES.ARCHIVE);
  } else {
    sheet.clearContents();
    sheet.clearFormats();
  }

  const archiveHeaders = [...HEADERS, '완료일시'];
  const headerRange = sheet.getRange(1, 1, 1, archiveHeaders.length);
  headerRange.setValues([archiveHeaders]);
  styleHeader(headerRange, COLORS.ARCHIVE_HEADER);

  sheet.setColumnWidth(1,  60);
  sheet.setColumnWidth(2, 220);
  sheet.setColumnWidth(3, 120);
  sheet.setColumnWidth(4,  90);
  sheet.setColumnWidth(5, 100);
  sheet.setColumnWidth(6,  90);
  sheet.setColumnWidth(7, 200);
  sheet.setColumnWidth(8, 110);
  sheet.setColumnWidth(9, 140);

  sheet.setFrozenRows(1);
}

function setupStatsSheet(ss) {
  let sheet = ss.getSheetByName(SHEET_NAMES.STATS);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAMES.STATS);
  } else {
    sheet.clearContents();
    sheet.clearFormats();
  }

  // 타이틀
  sheet.getRange('A1').setValue('📊 학교 업무 통계 대시보드');
  sheet.getRange('A1').setFontSize(16).setFontWeight('bold').setFontColor(COLORS.STATS_HEADER);
  sheet.getRange('A2').setValue('마지막 업데이트: ' + Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm'));
  sheet.getRange('A2').setFontColor('#757575');

  // 카테고리별 완료율 섹션
  sheet.getRange('A4').setValue('📁 카테고리별 현황');
  styleHeader(sheet.getRange('A4:E4'), COLORS.STATS_HEADER);

  const catHeaders = ['카테고리', '전체', '완료', '미완료', '완료율(%)'];
  sheet.getRange('A5:E5').setValues([catHeaders]).setFontWeight('bold').setBackground('#E3F2FD');

  // 우선순위별 섹션
  sheet.getRange('A12').setValue('🎯 우선순위별 현황');
  styleHeader(sheet.getRange('A12:E12'), COLORS.STATS_HEADER);

  const priHeaders = ['우선순위', '전체', '완료', '미완료', '완료율(%)'];
  sheet.getRange('A13:E13').setValues([priHeaders]).setFontWeight('bold').setBackground('#E3F2FD');

  sheet.setColumnWidth(1, 180);
  sheet.setColumnWidth(2,  80);
  sheet.setColumnWidth(3,  80);
  sheet.setColumnWidth(4,  80);
  sheet.setColumnWidth(5, 100);

  refreshStats();
}

// ──────────────────────────────────────────────
// 4. 샘플 데이터 삽입
// ──────────────────────────────────────────────
function insertSampleData(sheet) {
  const today = new Date();
  const tomorrow = new Date(today); tomorrow.setDate(today.getDate() + 1);
  const inThree  = new Date(today); inThree.setDate(today.getDate() + 3);
  const nextWeek = new Date(today); nextWeek.setDate(today.getDate() + 7);

  const samples = [
    [false, '1학기 수업 계획서 작성',       '수업준비',         '🔴 높음', today,    '09:00', '1학년 국어 단원 재구성 포함',   today],
    [false, '학부모 상담 주간 준비',         '생활지도',         '🔴 높음', tomorrow, '14:00', '상담 일정표 및 자료 준비',       today],
    [false, '교육청 공문 회신',              '행정업무',         '🟡 보통', inThree,  '17:00', '3월 안전교육 계획 포함',         today],
    [false, '디지털교육연구대회 계획서',     '디지털교육연구대회','🔴 높음', nextWeek, '12:00', '주제: AI 활용 개별화 학습',      today],
    [false, '1학기 연수 신청',               '연구·연수',        '🟢 낮음', nextWeek, '18:00', '원격 연수 15시간 이수 목표',     today],
  ];

  sheet.getRange(2, 1, samples.length, HEADERS.length).setValues(samples);
  sheet.getRange(2, COL.DUE_DATE, samples.length, 1).setNumberFormat('yyyy-mm-dd');
  sheet.getRange(2, COL.DUE_TIME, samples.length, 1).setNumberFormat('HH:mm');
  sheet.getRange(2, COL.REG_DATE, samples.length, 1).setNumberFormat('yyyy-mm-dd HH:mm');
}

// ──────────────────────────────────────────────
// 5. 새 업무 추가 (다이얼로그)
// ──────────────────────────────────────────────
function addNewTask() {
  const html = HtmlService.createHtmlOutputFromFile('AddTaskDialog')
    .setWidth(500)
    .setHeight(520);
  SpreadsheetApp.getUi().showModalDialog(html, '✏️ 새 업무 추가');
}

// HTML 폼에서 호출되는 서버 함수
function saveNewTask(taskData) {
  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAMES.CHECKLIST);
  const lastRow = getLastDataRow(sheet);
  const newRow  = lastRow + 1;

  const now     = new Date();
  const dueDate = taskData.dueDate ? new Date(taskData.dueDate) : '';

  sheet.getRange(newRow, COL.DONE).insertCheckboxes();
  sheet.getRange(newRow, COL.TASK).setValue(taskData.task || '');
  sheet.getRange(newRow, COL.CATEGORY).setValue(taskData.category || '기타');
  sheet.getRange(newRow, COL.PRIORITY).setValue(taskData.priority || '🟡 보통');
  sheet.getRange(newRow, COL.DUE_DATE).setValue(dueDate).setNumberFormat('yyyy-mm-dd');
  sheet.getRange(newRow, COL.DUE_TIME).setValue(taskData.dueTime || '').setNumberFormat('HH:mm');
  sheet.getRange(newRow, COL.MEMO).setValue(taskData.memo || '');
  sheet.getRange(newRow, COL.REG_DATE).setValue(now).setNumberFormat('yyyy-mm-dd HH:mm');

  applyRowFormatting(sheet);
  sortByPriority(sheet);
  return '저장 완료';
}

// ──────────────────────────────────────────────
// 6. 완료 항목 아카이브 이동
// ──────────────────────────────────────────────
function archiveCompletedTasks() {
  const ss       = SpreadsheetApp.getActiveSpreadsheet();
  const sheet    = ss.getSheetByName(SHEET_NAMES.CHECKLIST);
  const archive  = ss.getSheetByName(SHEET_NAMES.ARCHIVE);

  if (!sheet || !archive) {
    SpreadsheetApp.getUi().alert('시트를 먼저 초기화 해주세요. (업무관리 → 시트 초기 세팅)');
    return;
  }

  const lastRow = getLastDataRow(sheet);
  if (lastRow < 2) {
    SpreadsheetApp.getUi().alert('이동할 완료 항목이 없습니다.');
    return;
  }

  const data  = sheet.getRange(2, 1, lastRow - 1, HEADERS.length).getValues();
  let   moved = 0;

  // 역순으로 순회해야 행 삭제 시 인덱스가 틀리지 않음
  for (let i = data.length - 1; i >= 0; i--) {
    if (data[i][COL.DONE - 1] === true) {
      const row       = i + 2;
      const rowValues = sheet.getRange(row, 1, 1, HEADERS.length).getValues()[0];
      const archRow   = archive.getLastRow() + 1;

      archive.getRange(archRow, 1, 1, HEADERS.length).setValues([rowValues]);
      archive.getRange(archRow, HEADERS.length + 1).setValue(new Date())
        .setNumberFormat('yyyy-mm-dd HH:mm');

      sheet.deleteRow(row);
      moved++;
    }
  }

  applyRowFormatting(sheet);
  refreshStats();

  SpreadsheetApp.getUi().alert(moved > 0
    ? `✅ ${moved}개 항목을 [완료 아카이브]로 이동했습니다.`
    : 'ℹ️ 완료된 항목이 없습니다.'
  );
}

function archiveSingleRow(sheet, row) {
  const ss      = SpreadsheetApp.getActiveSpreadsheet();
  const archive = ss.getSheetByName(SHEET_NAMES.ARCHIVE);
  if (!archive) return;

  const rowValues = sheet.getRange(row, 1, 1, HEADERS.length).getValues()[0];
  const archRow   = archive.getLastRow() + 1;

  archive.getRange(archRow, 1, 1, HEADERS.length).setValues([rowValues]);
  archive.getRange(archRow, HEADERS.length + 1).setValue(new Date())
    .setNumberFormat('yyyy-mm-dd HH:mm');

  sheet.deleteRow(row);
  applyRowFormatting(sheet);
  refreshStats();
}

// ──────────────────────────────────────────────
// 7. 서식 적용 (행 배경색 + 마감일 강조)
// ──────────────────────────────────────────────
function applyAllFormatting() {
  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAMES.CHECKLIST);
  if (!sheet) return;
  applyRowFormatting(sheet);
  SpreadsheetApp.getUi().alert('🎨 서식을 새로 적용했습니다.');
}

function applyRowFormatting(sheet) {
  const lastRow = getLastDataRow(sheet);
  if (lastRow < 2) return;

  const today    = new Date(); today.setHours(0, 0, 0, 0);
  const dataRows = lastRow - 1;
  const data     = sheet.getRange(2, 1, dataRows, HEADERS.length).getValues();

  for (let i = 0; i < data.length; i++) {
    const row      = i + 2;
    const priority = data[i][COL.PRIORITY - 1];
    const dueDate  = data[i][COL.DUE_DATE - 1];
    const isDone   = data[i][COL.DONE - 1];

    // 기본 행 배경색 (우선순위 기준)
    let rowBg = COLORS.DEFAULT_BG;
    if (!isDone) {
      if (priority === '🔴 높음') rowBg = COLORS.HIGH_BG;
      else if (priority === '🟡 보통') rowBg = COLORS.MED_BG;
      else if (priority === '🟢 낮음') rowBg = COLORS.LOW_BG;
    }
    sheet.getRange(row, 1, 1, HEADERS.length).setBackground(rowBg);

    // 마감일 셀 강조 (완료 항목 제외)
    if (!isDone && dueDate) {
      const due   = new Date(dueDate); due.setHours(0, 0, 0, 0);
      const diff  = Math.round((due - today) / (1000 * 60 * 60 * 24));
      const dueCl = sheet.getRange(row, COL.DUE_DATE);

      if (diff <= 0) {
        dueCl.setBackground(COLORS.D_DAY).setFontWeight('bold').setFontColor('#FFFFFF');
      } else if (diff === 1) {
        dueCl.setBackground(COLORS.D_1).setFontWeight('bold').setFontColor('#FFFFFF');
      } else if (diff <= 3) {
        dueCl.setBackground(COLORS.D_3).setFontWeight('bold').setFontColor('#212121');
      } else {
        dueCl.setBackground(rowBg).setFontWeight('normal').setFontColor('#212121');
      }
    }
  }
}

// ──────────────────────────────────────────────
// 8. 우선순위 높음 항목 상단 정렬
// ──────────────────────────────────────────────
function sortByPriority(sheet) {
  const lastRow = getLastDataRow(sheet);
  if (lastRow < 3) return;

  const dataRange = sheet.getRange(2, 1, lastRow - 1, HEADERS.length);
  // 우선순위(4열) 기준 오름차순 → "🔴 높음" < "🟡 보통" < "🟢 낮음" 유니코드 순
  dataRange.sort({ column: COL.PRIORITY, ascending: true });
  applyRowFormatting(sheet);
}

// ──────────────────────────────────────────────
// 9. 통계 새로고침
// ──────────────────────────────────────────────
function refreshStats() {
  const ss        = SpreadsheetApp.getActiveSpreadsheet();
  const checklist = ss.getSheetByName(SHEET_NAMES.CHECKLIST);
  const archive   = ss.getSheetByName(SHEET_NAMES.ARCHIVE);
  const stats     = ss.getSheetByName(SHEET_NAMES.STATS);

  if (!stats) return;

  // 체크리스트 데이터 읽기
  const clLastRow  = getLastDataRow(checklist);
  const clData     = clLastRow >= 2
    ? checklist.getRange(2, 1, clLastRow - 1, HEADERS.length).getValues()
    : [];

  // 아카이브 데이터 읽기
  const arLastRow  = archive ? archive.getLastRow() : 1;
  const arData     = arLastRow >= 2
    ? archive.getRange(2, 1, arLastRow - 1, HEADERS.length).getValues()
    : [];

  // 업데이트 시각
  stats.getRange('A2').setValue(
    '마지막 업데이트: ' + Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm')
  );

  // 카테고리별 집계
  const catStats = {};
  CATEGORIES.forEach(c => { catStats[c] = { total: 0, done: 0 }; });

  clData.forEach(row => {
    const cat  = row[COL.CATEGORY - 1];
    const done = row[COL.DONE - 1] === true;
    if (catStats[cat]) {
      catStats[cat].total++;
      if (done) catStats[cat].done++;
    }
  });
  arData.forEach(row => {
    const cat = row[COL.CATEGORY - 1];
    if (catStats[cat]) {
      catStats[cat].total++;
      catStats[cat].done++;
    }
  });

  // 카테고리 통계 출력 (6행~11행)
  CATEGORIES.forEach((cat, idx) => {
    const r     = 6 + idx;
    const total = catStats[cat].total;
    const done  = catStats[cat].done;
    const todo  = total - done;
    const rate  = total > 0 ? Math.round((done / total) * 100) : 0;

    stats.getRange(r, 1, 1, 5).setValues([[cat, total, done, todo, rate]]);
    stats.getRange(r, 5).setNumberFormat('0"%"');

    // 완료율 색상
    const bg = rate >= 80 ? '#C8E6C9' : rate >= 50 ? '#FFF9C4' : '#FFCDD2';
    stats.getRange(r, 1, 1, 5).setBackground(bg);
  });

  // 우선순위별 집계
  const priStats = {};
  PRIORITIES.forEach(p => { priStats[p] = { total: 0, done: 0 }; });

  clData.forEach(row => {
    const pri  = row[COL.PRIORITY - 1];
    const done = row[COL.DONE - 1] === true;
    if (priStats[pri]) {
      priStats[pri].total++;
      if (done) priStats[pri].done++;
    }
  });
  arData.forEach(row => {
    const pri = row[COL.PRIORITY - 1];
    if (priStats[pri]) {
      priStats[pri].total++;
      priStats[pri].done++;
    }
  });

  // 우선순위 통계 출력 (14행~16행)
  PRIORITIES.forEach((pri, idx) => {
    const r     = 14 + idx;
    const total = priStats[pri].total;
    const done  = priStats[pri].done;
    const todo  = total - done;
    const rate  = total > 0 ? Math.round((done / total) * 100) : 0;

    stats.getRange(r, 1, 1, 5).setValues([[pri, total, done, todo, rate]]);
    stats.getRange(r, 5).setNumberFormat('0"%"');
  });

  // 전체 요약
  const allTotal = clData.length + arData.length;
  const allDone  = arData.length + clData.filter(r => r[COL.DONE - 1] === true).length;
  const allRate  = allTotal > 0 ? Math.round((allDone / allTotal) * 100) : 0;

  stats.getRange('A18').setValue('📈 전체 현황');
  styleHeader(stats.getRange('A18:E18'), COLORS.STATS_HEADER);
  stats.getRange('A19:E19').setValues([['전체', allTotal, allDone, allTotal - allDone, allRate]])
    .setBackground('#E8EAF6').setFontWeight('bold');
  stats.getRange('E19').setNumberFormat('0"%"');
}

// ──────────────────────────────────────────────
// 10. 이메일 발송 (오늘 마감 항목)
// ──────────────────────────────────────────────
function sendTodayTasksEmail() {
  const ss       = SpreadsheetApp.getActiveSpreadsheet();
  const sheet    = ss.getSheetByName(SHEET_NAMES.CHECKLIST);
  const userEmail = Session.getActiveUser().getEmail();

  const today   = new Date(); today.setHours(0, 0, 0, 0);
  const lastRow = getLastDataRow(sheet);
  if (lastRow < 2) {
    SpreadsheetApp.getUi().alert('ℹ️ 체크리스트에 항목이 없습니다.');
    return;
  }

  const data      = sheet.getRange(2, 1, lastRow - 1, HEADERS.length).getValues();
  const todayTasks = [];
  const urgentTasks = [];

  data.forEach(row => {
    if (row[COL.DONE - 1] === true) return;
    const dueDate = row[COL.DUE_DATE - 1];
    if (!dueDate) return;

    const due  = new Date(dueDate); due.setHours(0, 0, 0, 0);
    const diff = Math.round((due - today) / (1000 * 60 * 60 * 24));

    if (diff === 0) todayTasks.push(row);
    else if (diff < 0) urgentTasks.push(row);   // 이미 지난 마감
  });

  if (todayTasks.length === 0 && urgentTasks.length === 0) {
    SpreadsheetApp.getUi().alert('✅ 오늘 마감 업무가 없습니다!');
    return;
  }

  const subject = `📋 [학교 업무] 오늘의 체크리스트 - ${Utilities.formatDate(today, 'Asia/Seoul', 'M월 d일')}`;
  const body    = buildEmailBody(todayTasks, urgentTasks, today);

  GmailApp.sendEmail(userEmail, subject, '', { htmlBody: body });
  SpreadsheetApp.getUi().alert(`📧 이메일을 ${userEmail} 로 발송했습니다.`);
}

function buildEmailBody(todayTasks, urgentTasks, today) {
  const dateStr = Utilities.formatDate(today, 'Asia/Seoul', 'yyyy년 M월 d일');

  let html = `
  <div style="font-family: 'Noto Sans KR', Arial, sans-serif; max-width: 600px; margin: 0 auto;">
    <div style="background: #1A237E; color: white; padding: 20px; border-radius: 8px 8px 0 0;">
      <h2 style="margin:0;">📋 오늘의 학교 업무 체크리스트</h2>
      <p style="margin:4px 0 0; opacity:.85;">${dateStr}</p>
    </div>
    <div style="background: #f5f5f5; padding: 16px; border-radius: 0 0 8px 8px;">
  `;

  if (urgentTasks.length > 0) {
    html += `
      <div style="background:#FFEBEE; border-left:4px solid #EF5350; padding:12px; margin-bottom:16px; border-radius:4px;">
        <h3 style="margin:0 0 8px; color:#C62828;">⚠️ 마감 초과 업무 (${urgentTasks.length}건)</h3>
        ${buildTaskTable(urgentTasks)}
      </div>
    `;
  }

  if (todayTasks.length > 0) {
    html += `
      <div style="background:#FFF3E0; border-left:4px solid #EF6C00; padding:12px; margin-bottom:16px; border-radius:4px;">
        <h3 style="margin:0 0 8px; color:#E65100;">🔔 오늘 마감 업무 (${todayTasks.length}건)</h3>
        ${buildTaskTable(todayTasks)}
      </div>
    `;
  }

  html += `
      <p style="color:#757575; font-size:12px; margin-top:16px; text-align:center;">
        이 메일은 학교 업무 체크리스트 시트에서 자동 발송되었습니다.
      </p>
    </div>
  </div>`;
  return html;
}

function buildTaskTable(tasks) {
  let rows = '';
  tasks.forEach(row => {
    const task     = row[COL.TASK - 1]     || '';
    const category = row[COL.CATEGORY - 1] || '';
    const priority = row[COL.PRIORITY - 1] || '';
    const dueTime  = row[COL.DUE_TIME - 1]
      ? Utilities.formatDate(new Date(row[COL.DUE_TIME - 1]), 'Asia/Seoul', 'HH:mm')
      : '';
    const memo     = row[COL.MEMO - 1]     || '';

    rows += `
      <tr style="border-bottom:1px solid #e0e0e0;">
        <td style="padding:8px; font-weight:bold;">${task}</td>
        <td style="padding:8px; color:#5C6BC0;">${category}</td>
        <td style="padding:8px;">${priority}</td>
        <td style="padding:8px;">${dueTime}</td>
        <td style="padding:8px; color:#757575; font-size:12px;">${memo}</td>
      </tr>
    `;
  });

  return `
    <table style="width:100%; border-collapse:collapse; font-size:13px;">
      <thead>
        <tr style="background:#E0E0E0;">
          <th style="padding:8px; text-align:left;">업무명</th>
          <th style="padding:8px; text-align:left;">카테고리</th>
          <th style="padding:8px; text-align:left;">우선순위</th>
          <th style="padding:8px; text-align:left;">마감시간</th>
          <th style="padding:8px; text-align:left;">메모</th>
        </tr>
      </thead>
      <tbody>${rows}</tbody>
    </table>
  `;
}

// ──────────────────────────────────────────────
// 11. 일일 트리거용 함수 (오전 7시 자동 실행)
// ──────────────────────────────────────────────
function dailyEmailTrigger() {
  const ss       = SpreadsheetApp.getActiveSpreadsheet();
  const sheet    = ss.getSheetByName(SHEET_NAMES.CHECKLIST);
  const userEmail = Session.getEffectiveUser().getEmail();

  const today   = new Date(); today.setHours(0, 0, 0, 0);
  const lastRow = getLastDataRow(sheet);
  if (lastRow < 2) return;

  const data       = sheet.getRange(2, 1, lastRow - 1, HEADERS.length).getValues();
  const todayTasks = [];
  const urgentTasks = [];

  data.forEach(row => {
    if (row[COL.DONE - 1] === true) return;
    const dueDate = row[COL.DUE_DATE - 1];
    if (!dueDate) return;

    const due  = new Date(dueDate); due.setHours(0, 0, 0, 0);
    const diff = Math.round((due - today) / (1000 * 60 * 60 * 24));

    if (diff === 0)  todayTasks.push(row);
    if (diff < 0)    urgentTasks.push(row);
  });

  if (todayTasks.length === 0 && urgentTasks.length === 0) return;

  const subject = `📋 [학교 업무] 오늘의 체크리스트 - ${Utilities.formatDate(today, 'Asia/Seoul', 'M월 d일')}`;
  const body    = buildEmailBody(todayTasks, urgentTasks, today);
  GmailApp.sendEmail(userEmail, subject, '', { htmlBody: body });

  // 서식도 매일 갱신
  applyRowFormatting(sheet);
  refreshStats();
}

// ──────────────────────────────────────────────
// 12. 트리거 설정 헬퍼 (최초 1회 실행)
// ──────────────────────────────────────────────
function createDailyTrigger() {
  // 기존 트리거 삭제
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === 'dailyEmailTrigger') {
      ScriptApp.deleteTrigger(t);
    }
  });

  // 매일 오전 7시 트리거 생성
  ScriptApp.newTrigger('dailyEmailTrigger')
    .timeBased()
    .everyDays(1)
    .atHour(7)
    .inTimezone('Asia/Seoul')
    .create();

  SpreadsheetApp.getUi().alert(
    '⏰ 일일 트리거가 설정되었습니다!\n\n' +
    '매일 오전 7시에 당일 마감 업무를 이메일로 발송합니다.\n' +
    '(최초 실행 시 Google 계정 권한 승인이 필요합니다)'
  );
}

// ──────────────────────────────────────────────
// 유틸리티 함수
// ──────────────────────────────────────────────
function getLastDataRow(sheet) {
  const data = sheet.getDataRange().getValues();
  for (let i = data.length - 1; i >= 1; i--) {
    if (data[i].some(cell => cell !== '' && cell !== false)) return i + 1;
  }
  return 1;
}

function styleHeader(range, bgColor) {
  range
    .setBackground(bgColor)
    .setFontColor(COLORS.HEADER_FG)
    .setFontWeight('bold')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle');
}
