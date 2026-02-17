/**
 * calendar-meeting-prep - Code.gs
 * 미팅 전 자동 브리핑 문서 생성 (캘린더 이벤트 → 구글 독스)
 */

/**
 * 메인: 다가오는 미팅 브리핑 생성
 */
function generateBriefings() {
  try {
    const events = getUpcomingMeetings_();
    
    if (events.length === 0) {
      Logger.log('예정된 미팅이 없습니다.');
      return;
    }
    
    const results = [];
    events.forEach(function(event) {
      try {
        const doc = createBriefingDoc_(event);
        
        if (CONFIG.DOC.shareWithAttendees) {
          shareWithAttendees_(doc, event);
        }
        
        if (CONFIG.NOTIFICATION.sendEmail) {
          sendBriefingNotification_(doc, event);
        }
        
        results.push({ event: event.getTitle(), docUrl: doc.getUrl(), status: '성공' });
      } catch (error) {
        Logger.log('브리핑 생성 실패 (' + event.getTitle() + '): ' + error.message);
        results.push({ event: event.getTitle(), status: '실패: ' + error.message });
      }
    });
    
    logResults_(results);
    return results;
  } catch (error) {
    Logger.log('브리핑 생성 오류: ' + error.message);
    throw error;
  }
}

/**
 * 다가오는 미팅 이벤트 조회
 */
function getUpcomingMeetings_() {
  const cal = CalendarApp.getCalendarById(CONFIG.CALENDAR.id) || CalendarApp.getDefaultCalendar();
  const now = new Date();
  const endTime = new Date(now.getTime() + CONFIG.CALENDAR.lookAheadHours * 60 * 60 * 1000);
  
  const events = cal.getEvents(now, endTime);
  
  return events.filter(function(event) {
    // 종일 이벤트 제외
    if (CONFIG.CALENDAR.excludeAllDay && event.isAllDayEvent()) return false;
    
    // 패턴 제외
    const title = event.getTitle();
    for (const pattern of CONFIG.CALENDAR.excludePatterns) {
      if (pattern.test(title)) return false;
    }
    
    // 이미 브리핑 생성된 이벤트 확인
    const tag = event.getTag('briefing_created');
    if (tag === 'true') return false;
    
    return true;
  });
}

/**
 * 브리핑 문서 생성
 */
function createBriefingDoc_(event) {
  const title = formatDocName_(event);
  let doc;
  
  if (CONFIG.DOC.templateId) {
    // 템플릿에서 복사
    const templateFile = DriveApp.getFileById(CONFIG.DOC.templateId);
    const folder = CONFIG.DOC.folderId ? DriveApp.getFolderById(CONFIG.DOC.folderId) : DriveApp.getRootFolder();
    const copy = templateFile.makeCopy(title, folder);
    doc = DocumentApp.openById(copy.getId());
  } else {
    doc = DocumentApp.create(title);
    if (CONFIG.DOC.folderId) {
      const file = DriveApp.getFileById(doc.getId());
      DriveApp.getFolderById(CONFIG.DOC.folderId).addFile(file);
      DriveApp.getRootFolder().removeFile(file);
    }
  }
  
  const body = doc.getBody();
  body.clear();
  
  // 헤더
  body.appendParagraph('📋 미팅 브리핑').setHeading(DocumentApp.ParagraphHeading.HEADING1);
  body.appendParagraph('자동 생성: ' + new Date().toLocaleString('ko-KR', { timeZone: 'Asia/Seoul' }))
    .setFontSize(9).setForegroundColor('#999999');
  body.appendHorizontalRule();
  
  // 미팅 기본 정보
  if (CONFIG.SECTIONS.meetingInfo) {
    appendMeetingInfo_(body, event);
  }
  
  // 참석자 목록
  if (CONFIG.SECTIONS.attendeeList) {
    appendAttendeeList_(body, event);
  }
  
  // 안건 (이벤트 설명에서)
  if (CONFIG.SECTIONS.agenda) {
    appendAgenda_(body, event);
  }
  
  // 이전 미팅 노트
  if (CONFIG.SECTIONS.previousNotes) {
    appendPreviousNotes_(body, event);
  }
  
  // 액션 아이템 템플릿
  if (CONFIG.SECTIONS.actionItems) {
    body.appendParagraph('✅ 액션 아이템').setHeading(DocumentApp.ParagraphHeading.HEADING2);
    body.appendTable([
      ['담당자', '항목', '기한', '상태'],
      ['', '', '', '']
    ]);
    body.appendParagraph('');
  }
  
  // 회의록 섹션
  if (CONFIG.SECTIONS.notes) {
    body.appendParagraph('📝 회의록').setHeading(DocumentApp.ParagraphHeading.HEADING2);
    body.appendParagraph('(여기에 회의 내용을 기록하세요)').setForegroundColor('#999999');
    body.appendParagraph('');
  }
  
  doc.saveAndClose();
  
  // 이벤트에 브리핑 태그 설정
  event.setTag('briefing_created', 'true');
  event.setTag('briefing_doc_id', doc.getId());
  
  return doc;
}

/**
 * 미팅 기본 정보 섹션
 */
function appendMeetingInfo_(body, event) {
  body.appendParagraph('📅 미팅 정보').setHeading(DocumentApp.ParagraphHeading.HEADING2);
  
  const startTime = event.getStartTime();
  const endTime = event.getEndTime();
  const duration = Math.round((endTime - startTime) / (1000 * 60));
  
  const info = [
    ['제목', event.getTitle()],
    ['일시', Utilities.formatDate(startTime, 'Asia/Seoul', 'yyyy-MM-dd (E) HH:mm') + ' ~ ' + Utilities.formatDate(endTime, 'Asia/Seoul', 'HH:mm')],
    ['소요시간', duration + '분'],
    ['장소', event.getLocation() || '미정']
  ];
  
  body.appendTable(info);
  body.appendParagraph('');
}

/**
 * 참석자 목록 섹션
 */
function appendAttendeeList_(body, event) {
  const guests = event.getGuestList(true);
  if (guests.length === 0) return;
  
  body.appendParagraph('👥 참석자').setHeading(DocumentApp.ParagraphHeading.HEADING2);
  
  const statusMap = {};
  statusMap[CalendarApp.GuestStatus.YES] = '✅ 참석';
  statusMap[CalendarApp.GuestStatus.NO] = '❌ 불참';
  statusMap[CalendarApp.GuestStatus.MAYBE] = '❓ 미정';
  statusMap[CalendarApp.GuestStatus.INVITED] = '📨 초대됨';
  
  const tableData = [['이름/이메일', '응답 상태']];
  guests.forEach(function(guest) {
    const name = guest.getName() || guest.getEmail();
    const status = statusMap[guest.getGuestStatus()] || '📨 초대됨';
    tableData.push([name, status]);
  });
  
  body.appendTable(tableData);
  body.appendParagraph('');
}

/**
 * 안건 섹션 (이벤트 설명에서 추출)
 */
function appendAgenda_(body, event) {
  body.appendParagraph('📌 안건').setHeading(DocumentApp.ParagraphHeading.HEADING2);
  
  const description = event.getDescription();
  if (description) {
    // HTML 태그 제거 후 텍스트 삽입
    const cleanText = description.replace(/<[^>]*>/g, '\n').replace(/\n{3,}/g, '\n\n').trim();
    body.appendParagraph(cleanText);
  } else {
    body.appendParagraph('(이벤트에 설명이 없습니다. 안건을 추가해 주세요.)').setForegroundColor('#999999');
  }
  body.appendParagraph('');
}

/**
 * 이전 미팅 노트 참조
 */
function appendPreviousNotes_(body, event) {
  const title = event.getTitle();
  
  // 같은 제목의 이전 이벤트 찾기
  const cal = CalendarApp.getCalendarById(CONFIG.CALENDAR.id) || CalendarApp.getDefaultCalendar();
  const pastEnd = new Date();
  const pastStart = new Date(pastEnd.getTime() - 30 * 24 * 60 * 60 * 1000); // 30일 전
  
  const pastEvents = cal.getEvents(pastStart, pastEnd).filter(function(e) {
    return e.getTitle() === title && e.getId() !== event.getId() && e.getTag('briefing_doc_id');
  });
  
  if (pastEvents.length === 0) return;
  
  body.appendParagraph('📂 이전 미팅 문서').setHeading(DocumentApp.ParagraphHeading.HEADING2);
  
  pastEvents.slice(-3).forEach(function(pastEvent) {
    const docId = pastEvent.getTag('briefing_doc_id');
    const date = Utilities.formatDate(pastEvent.getStartTime(), 'Asia/Seoul', 'yyyy-MM-dd');
    try {
      const docUrl = 'https://docs.google.com/document/d/' + docId;
      body.appendParagraph(date + ' - ' + pastEvent.getTitle())
        .setLinkUrl(docUrl)
        .setForegroundColor('#1a73e8');
    } catch (e) {
      body.appendParagraph(date + ' - (문서 접근 불가)').setForegroundColor('#999999');
    }
  });
  body.appendParagraph('');
}

/**
 * 참석자에게 문서 공유
 */
function shareWithAttendees_(doc, event) {
  const file = DriveApp.getFileById(doc.getId());
  const guests = event.getGuestList();
  
  const accessMap = {
    'VIEW': DriveApp.Access.ANYONE_WITH_LINK,
    'COMMENTER': DriveApp.Access.ANYONE_WITH_LINK,
    'EDITOR': DriveApp.Access.ANYONE_WITH_LINK
  };
  
  guests.forEach(function(guest) {
    try {
      const email = guest.getEmail();
      switch (CONFIG.DOC.sharePermission) {
        case 'EDITOR':
          file.addEditor(email);
          break;
        case 'COMMENTER':
          file.addCommenter(email);
          break;
        default:
          file.addViewer(email);
      }
    } catch (e) {
      Logger.log('공유 실패 (' + guest.getEmail() + '): ' + e.message);
    }
  });
}

/**
 * 브리핑 알림 이메일 발송
 */
function sendBriefingNotification_(doc, event) {
  const recipients = [Session.getActiveUser().getEmail()];
  const startTime = Utilities.formatDate(event.getStartTime(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm');
  
  const subject = CONFIG.NOTIFICATION.emailSubjectPrefix + ' ' + event.getTitle() + ' (' + startTime + ')';
  const body = '미팅 브리핑 문서가 준비되었습니다.\n\n'
    + '📅 ' + event.getTitle() + '\n'
    + '⏰ ' + startTime + '\n'
    + '📄 문서: ' + doc.getUrl() + '\n\n'
    + '미팅 전에 안건과 참석자를 확인해 주세요.';
  
  recipients.forEach(function(email) {
    try {
      MailApp.sendEmail({ to: email, subject: subject, body: body });
    } catch (e) {
      Logger.log('알림 발송 실패: ' + e.message);
    }
  });
}

/**
 * 문서 이름 포맷
 */
function formatDocName_(event) {
  const date = Utilities.formatDate(event.getStartTime(), 'Asia/Seoul', 'yyyy-MM-dd');
  return CONFIG.DOC.nameFormat
    .replace('{{제목}}', event.getTitle())
    .replace('{{날짜}}', date);
}

/**
 * 결과 로깅
 */
function logResults_(results) {
  results.forEach(function(r) {
    Logger.log('[' + r.status + '] ' + r.event + (r.docUrl ? ' → ' + r.docUrl : ''));
  });
}

// === 트리거 관리 ===

/**
 * 초기 설정 - 매일 자동 실행 트리거
 */
function setupDailyTrigger() {
  // 기존 트리거 제거
  ScriptApp.getProjectTriggers().forEach(function(trigger) {
    if (trigger.getHandlerFunction() === 'generateBriefings') {
      ScriptApp.deleteTrigger(trigger);
    }
  });
  
  ScriptApp.newTrigger('generateBriefings')
    .timeBased()
    .everyDays(1)
    .atHour(CONFIG.TRIGGER.dailyRunHour)
    .nearMinute(CONFIG.TRIGGER.dailyRunMinute)
    .create();
  
  Logger.log('✅ 매일 ' + CONFIG.TRIGGER.dailyRunHour + '시에 자동 실행되도록 설정되었습니다.');
}

/**
 * 수동 실행 (메뉴용)
 */
function runManually() {
  const results = generateBriefings();
  
  if (!results || results.length === 0) {
    SpreadsheetApp.getUi().alert('예정된 미팅이 없습니다.');
    return;
  }
  
  let msg = '브리핑 생성 결과:\n\n';
  results.forEach(function(r) {
    msg += '• ' + r.event + ': ' + r.status + '\n';
  });
  
  SpreadsheetApp.getUi().alert(msg);
}

/**
 * 커스텀 메뉴 (스프레드시트에서 사용 시)
 */
function onOpen() {
  try {
    SpreadsheetApp.getUi()
      .createMenu('📅 미팅 브리핑')
      .addItem('지금 브리핑 생성', 'runManually')
      .addItem('매일 자동 실행 설정', 'setupDailyTrigger')
      .addToUi();
  } catch (e) {
    // 스프레드시트가 아닌 경우 무시
  }
}
