/**
 * calendar-meeting-prep - Config.gs
 * 미팅 브리핑 문서 생성 설정
 */

const CONFIG = {
  // 캘린더 설정
  CALENDAR: {
    id: 'primary',               // 캘린더 ID ('primary' = 기본)
    lookAheadHours: 24,          // 몇 시간 앞까지 확인
    excludeAllDay: true,         // 종일 이벤트 제외
    excludePatterns: [           // 제외할 이벤트 이름 패턴 (정규식)
      /^점심/,
      /^퇴근/,
      /^출근/
    ]
  },

  // 브리핑 문서 설정
  DOC: {
    templateId: '',              // 템플릿 문서 ID (비워두면 기본 템플릿)
    folderId: '',                // 저장 폴더 ID (비워두면 루트)
    nameFormat: '[브리핑] {{제목}} - {{날짜}}',
    shareWithAttendees: true,    // 참석자에게 문서 공유
    sharePermission: 'COMMENTER' // VIEW, COMMENTER, EDITOR
  },

  // 브리핑 섹션 설정
  SECTIONS: {
    meetingInfo: true,           // 미팅 기본 정보
    attendeeList: true,          // 참석자 목록
    agenda: true,                // 안건 (이벤트 설명에서 추출)
    previousNotes: true,         // 이전 미팅 노트 (같은 제목)
    actionItems: true,           // 액션 아이템 섹션 (빈 템플릿)
    notes: true                  // 회의록 섹션 (빈 템플릿)
  },

  // 트리거 설정
  TRIGGER: {
    runBefore: 60,               // 미팅 몇 분 전에 실행 (이메일 알림)
    dailyRunHour: 8,             // 매일 자동 실행 시각 (0-23)
    dailyRunMinute: 0
  },

  // 알림
  NOTIFICATION: {
    sendEmail: true,             // 브리핑 생성 시 이메일 알림
    emailSubjectPrefix: '[미팅 브리핑]'
  }
};
