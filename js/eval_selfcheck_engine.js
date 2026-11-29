// PLAY온 공단평가 자가진단센터 엔진 V3 (순수 클라이언트 독립 모듈)
// - 재가기관 4종: 방문요양, 방문목욕, 방문간호, 주야간보호
// - 시설기관 2종: 요양원, 공동생활가정
// - 5단계 판정: 미점검(대기), 적합(100%), 주의(60%), 미흡(0점), 해당없음(산정제외)
// - 증빙자료 확인(checkbox), 판단근거 및 메모(textarea), 연결문서생성기 원클릭 이동
// - 법정의무교육: 이수, 수료일, 증빙확인, 비고, 교육점수
// - 면담 Q&A: 대상, 질문, 모범답안, 연습완료, 숙지상태(충분/보통/부족), 면담점수
// - 가중치 65:20:15 PLAY온 자체 산식 고지 및 미완료 시 최종등급 확정 방지
// - 엑셀 4개 시트 XLSX 출력 (항목별 획득점수 포함, 2단 결재란)
// - 기존 '주간보호' 기록 '주야간보호' 자동 매핑 호환성 보장

let currentEvalInstType = '방문요양';

// 6개 기관유형별 독립 인메모리 세션 (탭 전환 시 작성 중 데이터 유실 방지)
const DEFAULT_INST_TYPES = ['방문요양', '방문목욕', '방문간호', '주야간보호', '요양원', '공동생활가정'];

// ----------------------------------------------------
// V4 종사자 직종 구분 표준 체계 및 공통 명단 연동 헬퍼
// 요양보호사, 사회복지사, 간호사, 간호조무사, 물리치료사, 작업치료사, 시설장, 사무원, 조리원, 운전원, 기타(직접입력)
// ----------------------------------------------------
const STANDARD_JOB_TITLES = [
  '요양보호사',
  '사회복지사',
  '간호사',
  '간호조무사',
  '물리치료사',
  '작업치료사',
  '시설장',
  '사무원',
  '조리원',
  '운전원',
  '기타'
];

function getEffectiveJobTitle(r) {
  if (!r) return '';
  const job = (r.jobTitle || '').trim();
  if (job === '기타' || !job) {
    return (r.jobTitleCustom || '').trim() || (job || '기타');
  }
  return job;
}

function renderJobTitleCellHtml(recordId, recordType, jobTitle, jobTitleCustom, onChangeFn) {
  const currentJob = (jobTitle || '').trim();
  const isCustom = currentJob === '기타' || (currentJob !== '' && !STANDARD_JOB_TITLES.includes(currentJob));
  const selectedVal = STANDARD_JOB_TITLES.includes(currentJob) ? currentJob : (currentJob ? '기타' : '요양보호사');
  const customVal = isCustom ? (jobTitleCustom || (!STANDARD_JOB_TITLES.includes(currentJob) ? currentJob : '')) : '';

  const opts = STANDARD_JOB_TITLES.map(title => {
    const isSel = selectedVal === title ? 'selected' : '';
    const label = title === '기타' ? '기타 (직접입력)' : title;
    return `<option value="${title}" ${isSel}>${label}</option>`;
  }).join('');

  return `
    <div class="flex flex-col gap-1">
      <select onchange="${onChangeFn}('${recordId}', 'jobTitle', this.value)" class="w-full px-1.5 py-1 rounded border border-gray-300 bg-white text-xs font-medium focus:ring-1 focus:ring-black">
        ${opts}
      </select>
      <input type="text" 
             id="${recordType}_custom_${recordId}"
             value="${escapeHtml(customVal)}" 
             onchange="${onChangeFn}('${recordId}', 'jobTitleCustom', this.value)" 
             placeholder="직종 직접 입력" 
             class="w-full px-1.5 py-0.5 rounded border border-amber-300 bg-amber-50/70 text-[11px] text-amber-900 focus:outline-none ${isCustom ? '' : 'hidden'}">
    </div>
  `;
}

function getCommonStaffNames() {
  const state = getActiveEvalState();
  if (!state) return [];
  const names = new Set();
  (state.workerEduRecords || []).forEach(r => { if (r.workerName && r.workerName.trim()) names.add(r.workerName.trim()); });
  (state.continuingEduRecords || []).forEach(r => { if (r.workerName && r.workerName.trim()) names.add(r.workerName.trim()); });
  (state.healthCheckRecords || []).forEach(r => { if (r.workerName && r.workerName.trim()) names.add(r.workerName.trim()); });
  return Array.from(names);
}

function syncWorkerJobAcrossRecords(workerName, newJobTitle, newJobTitleCustom) {
  if (!workerName || !workerName.trim()) return;
  const name = workerName.trim();
  const state = getActiveEvalState();
  if (!state) return;

  (state.workerEduRecords || []).forEach(r => {
    if (r.workerName && r.workerName.trim() === name) {
      if (newJobTitle !== undefined) r.jobTitle = newJobTitle;
      if (newJobTitleCustom !== undefined) r.jobTitleCustom = newJobTitleCustom;
    }
  });

  (state.continuingEduRecords || []).forEach(r => {
    if (r.workerName && r.workerName.trim() === name) {
      if (newJobTitle !== undefined) r.jobTitle = newJobTitle;
      if (newJobTitleCustom !== undefined) r.jobTitleCustom = newJobTitleCustom;
    }
  });

  (state.healthCheckRecords || []).forEach(r => {
    if (r.workerName && r.workerName.trim() === name) {
      if (newJobTitle !== undefined) r.jobTitle = newJobTitle;
      if (newJobTitleCustom !== undefined) r.jobTitleCustom = newJobTitleCustom;
    }
  });
}

function autoFillJobFromRoster(record, workerName) {
  if (!workerName || !workerName.trim()) return;
  const name = workerName.trim();
  const state = getActiveEvalState();
  if (!state) return;

  const existing = (state.workerEduRecords || []).find(r => r.workerName && r.workerName.trim() === name && r.jobTitle) ||
                   (state.continuingEduRecords || []).find(r => r.workerName && r.workerName.trim() === name && r.jobTitle) ||
                   (state.healthCheckRecords || []).find(r => r.workerName && r.workerName.trim() === name && r.jobTitle);

  if (existing) {
    record.jobTitle = existing.jobTitle;
    record.jobTitleCustom = existing.jobTitleCustom || '';
  }
}


let evalStateByType = {};

function getTodayStr() {
  const now = new Date();
  const y = now.getFullYear();
  const m = String(now.getMonth() + 1).padStart(2, '0');
  const d = String(now.getDate()).padStart(2, '0');
  return `${y}-${m}-${d}`;
}

DEFAULT_INST_TYPES.forEach(t => {
  evalStateByType[t] = {
    instName: '',
    writer: '시설장/평가담당',
    checkDate: getTodayStr(),
    evalStatus: {},       // p -> '미점검' | '적합' | '주의' | '미흡' | '해당없음'
    evidenceStatus: {},   // p -> boolean
    memoStatus: {},       // p -> string
    legalStatus: {},      // ed -> { status, cert_date, evidence, note }
    interviewStatus: {},  // idx -> { practiced: bool, level: '미점검' | '충분' | '보통' | '부족' }
    
    // V4 4대 증빙 데이터 구조 (종사자별 1인×1과정 및 훈련/검진)
    workerEduRecords: [
      {
        id: 'we_1',
        workerName: '김요양',
        jobTitle: '요양보호사',
        courseName: '노인인권보호교육',
        eduOrg: '한국보건복지인재원',
        eduMethod: '온라인',
        year: '2026',
        cycle: '연간 (4시간)',
        eduDate: '2026-03-15',
        certDate: '2026-03-15',
        certIssueDate: '2026-03-15',
        hasCert: '있음',
        hasLog: '있음',
        hasSign: '해당없음',
        hasMaterial: '있음',
        proofPath: '교육증빙_2026_김요양_인권.pdf',
        status: '적합',
        deficiency: '',
        deadline: ''
      },
      {
        id: 'we_2',
        workerName: '이복지',
        jobTitle: '사회복지사',
        courseName: '노인학대예방 및 신고의무자 교육',
        eduOrg: '중앙노인보호전문기관',
        eduMethod: '집합',
        year: '2026',
        cycle: '연간 (1시간)',
        eduDate: '2026-04-10',
        certDate: '2026-04-10',
        certIssueDate: '2026-04-10',
        hasCert: '있음',
        hasLog: '있음',
        hasSign: '있음',
        hasMaterial: '있음',
        proofPath: '학대예방교육_참석서명부.pdf',
        status: '적합',
        deficiency: '',
        deadline: ''
      },
      {
        id: 'we_3',
        workerName: '박돌봄',
        jobTitle: '요양보호사',
        courseName: '산업안전보건교육 (정기교육)',
        eduOrg: '자체교육',
        eduMethod: '자체',
        year: '2026',
        cycle: '적용제외 확인',
        eduDate: '2026-05-01',
        certDate: '',
        certIssueDate: '',
        hasCert: '해당없음',
        hasLog: '있음',
        hasSign: '있음',
        hasMaterial: '있음',
        proofPath: '자체안전보건점검일지.pdf',
        status: '해당없음',
        deficiency: '사회복지서비스업 정기교육 법령상 적용제외 확인',
        deadline: ''
      }
    ],
    continuingEduRecords: [
      {
        id: 'ce_1',
        workerName: '김요양',
        jobTitle: '요양보호사',
        certDate: '2022-05-20',
        targetYear: '2026',
        recentDate: '2024-06-12',
        eduHours: '8시간',
        eduOrg: '국민건강보험공단 지정교육기관',
        hasCert: '있음',
        isExempt: '대상',
        exemptReason: '해당없음',
        exemptProof: '있음',
        nextYear: '2026',
        status: '적합'
      },
      {
        id: 'ce_2',
        workerName: '최신입',
        jobTitle: '요양보호사',
        certDate: '2026-02-15',
        targetYear: '2026',
        recentDate: '',
        eduHours: '',
        eduOrg: '',
        hasCert: '해당없음',
        isExempt: '면제',
        exemptReason: '당해연도 신규 자격취득자',
        exemptProof: '자격증 사본 확인',
        nextYear: '2028',
        status: '적합'
      }
    ],
    disasterDrillRecords: [
      {
        id: 'dd_1',
        drillName: '상반기 소방안전 및 화재대피 합동훈련',
        drillDate: '2026-04-18',
        drillType: '소방안전 및 화재대피훈련',
        cycle: '반기 1회',
        targetCount: 15,
        attendedCount: 15,
        hasLog: '있음',
        hasRoster: '있음',
        hasPhotos: '있음',
        resultEval: '피난 동선 숙지 양호, 소화기 분사 실습 전원 완료',
        improvement: '야간 근무조 피난 유도선 야광 스티커 추가 부착',
        storagePath: '훈련철_2026상반기_소방.pdf',
        status: '적합'
      }
    ],
    healthCheckRecords: [
      {
        id: 'hc_1',
        workerName: '김요양',
        jobTitle: '요양보호사',
        jobTitleCustom: '',
        hospitalName: '한국건강관리협회',
        checkDate: '2026-01-10',
        certIssueDate: '2026-01-15',
        reportDate: '2026-01-20',
        hasCert: '있음',
        dateCompare: '입사보고일 이전·당일(정상)',
        status: '확인완료',
        note: '정상 판정'
      }
    ]
  };
});

function escapeHtml(str) {
  if (str === null || str === undefined) return '';
  return String(str)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#039;');
}

function getActiveEvalState() {
  if (!evalStateByType[currentEvalInstType]) {
    evalStateByType[currentEvalInstType] = {
      instName: '',
      writer: '시설장/평가담당',
      checkDate: getTodayStr(),
      evalStatus: {},
      evidenceStatus: {},
      memoStatus: {},
      legalStatus: {},
      interviewStatus: {}
    };
  }
  return evalStateByType[currentEvalInstType];
}

function switchEvalSubTab(subTab) {
  const tabs = ['checklist', 'legal', 'continuing', 'disaster', 'health', 'interview'];
  tabs.forEach(t => {
    const el = document.getElementById('ev-subtab-' + t);
    const btn = document.getElementById('ev-tab-btn-' + t);
    if (el) el.classList.toggle('hidden', t !== subTab);
    if (btn) {
      if (t === subTab) {
        btn.className = 'px-3.5 py-2 rounded-lg font-bold text-xs sm:text-sm bg-black text-white shadow-xs whitespace-nowrap cursor-pointer';
      } else {
        btn.className = 'px-3.5 py-2 rounded-lg font-bold text-xs sm:text-sm bg-gray-100 text-gray-700 hover:bg-gray-200 whitespace-nowrap cursor-pointer';
      }
    }
  });
}

function initEvaluationSelfCheck() {
  const data = window.PLAYON_EVAL_DATA;
  if (!data) return;

  loadEvalSavedRecords();
  renderEvalInstTabs();
  syncInputsWithActiveState();
  renderEvalChecklistTab();
  renderEvalLegalTab();
  renderEvalContinuingTab();
  renderEvalDisasterTab();
  renderEvalHealthTab();
  renderEvalInterviewTab();
  updateEvalDashboard();
}

function renderEvalInstTabs() {
  const container = document.getElementById('ev-inst-tabs');
  if (!container) return;

  const homeCareTypes = ['방문요양', '방문목욕', '방문간호', '주야간보호'];
  const facilityTypes = ['요양원', '공동생활가정'];

  function makeBtn(t) {
    const isAct = t === currentEvalInstType;
    return `<button type="button" onclick="selectEvalInstType('${t}')" ` +
      `class="px-3.5 py-2 rounded-lg font-bold text-xs sm:text-sm transition-all cursor-pointer ` +
      (isAct ? 'bg-black text-white shadow-xs' : 'bg-gray-100 text-gray-700 hover:bg-gray-200') + `">` +
      t +
      `</button>`;
  }

  container.innerHTML = `
    <div class="w-full flex flex-col sm:flex-row sm:items-center gap-3">
      <div class="flex items-center gap-1.5 flex-wrap">
        <span class="text-[11px] font-extrabold text-blue-700 bg-blue-50 px-2 py-1 rounded border border-blue-200">재가기관 4종</span>
        ${homeCareTypes.map(makeBtn).join('')}
      </div>
      <div class="hidden sm:block h-5 w-[1px] bg-gray-300"></div>
      <div class="flex items-center gap-1.5 flex-wrap">
        <span class="text-[11px] font-extrabold text-purple-700 bg-purple-50 px-2 py-1 rounded border border-purple-200">시설기관 2종</span>
        ${facilityTypes.map(makeBtn).join('')}
      </div>
    </div>
  `;
}

function saveInputsToActiveState() {
  const st = getActiveEvalState();
  const nameEl = document.getElementById('ev-inst-name');
  const writerEl = document.getElementById('ev-writer');
  const dateEl = document.getElementById('ev-check-date');
  if (nameEl) st.instName = nameEl.value;
  if (writerEl) st.writer = writerEl.value;
  if (dateEl) st.checkDate = dateEl.value;
}

function syncInputsWithActiveState() {
  const st = getActiveEvalState();
  const nameEl = document.getElementById('ev-inst-name');
  const writerEl = document.getElementById('ev-writer');
  const dateEl = document.getElementById('ev-check-date');
  if (nameEl) nameEl.value = st.instName || '';
  if (writerEl) writerEl.value = st.writer || '시설장/평가담당';
  if (dateEl) dateEl.value = st.checkDate || getTodayStr();
}

function selectEvalInstType(type) {
  // '주간보호' 입력 시 '주야간보호'로 자동 매핑
  if (type === '주간보호' || type === '주간보호센터') {
    type = '주야간보호';
  }
  saveInputsToActiveState();
  currentEvalInstType = type;
  renderEvalInstTabs();
  syncInputsWithActiveState();
  renderEvalChecklistTab();
  renderEvalLegalTab();
  renderEvalContinuingTab();
  renderEvalDisasterTab();
  renderEvalHealthTab();
  renderEvalInterviewTab();
  updateEvalDashboard();
}

// ----------------------------------------------------
// 대시보드 점수 및 점검 완료율 계산 (V3 개정)
// - 미점검 항목 가채점 0점 처리 (면담 미점검 40점 오류 원천 제거)
// - 숙지 부족 상태일 때만 40점 적용, 보통 70점, 충분 100점
// - 법정교육 3단계: 미점검(0점), 미이수(0점, 완료집계), 이수(60~100점)
// - 가중치 65:20:15 상한 검증 (평가 최대 65, 교육 최대 20, 면담 최대 15)
// - 미점검 잔여 시 가채점 고지 및 등급 확정 방지
// ----------------------------------------------------
function updateEvalDashboard() {
  const data = window.PLAYON_EVAL_DATA;
  if (!data) return;
  const items = data.EVAL_ITEMS[currentEvalInstType] || [];
  const state = getActiveEvalState();

  // 1. 평가지표 실사 (최대 65점)
  let totalWeight = 0;
  let earnedWeight = 0;
  let evalInspectedCount = 0;
  let suitableCount = 0;
  let cautionCount = 0;
  let poorCount = 0;
  let evalUninspectedCount = 0;
  let naCount = 0;

  items.forEach(it => {
    const w = (it.score || it.weight || 5);
    const p = (it.priority || it.no);
    const st = state.evalStatus[p] || '미점검';

    if (st === '해당없음') {
      // 해당없음은 총 배점 및 획득 배점에서 완전 제외
      naCount++;
      evalInspectedCount++;
    } else {
      totalWeight += w; // 유효 전체 배점 (점검 + 미점검)
      if (st === '적합') {
        earnedWeight += w;
        suitableCount++;
        evalInspectedCount++;
      } else if (st === '주의') {
        earnedWeight += (w * 0.6); // 주의(부분충족) 60%
        cautionCount++;
        evalInspectedCount++;
      } else if (st === '미흡') {
        poorCount++;
        evalInspectedCount++;
      } else {
        // 미점검: 획득점수 0점
        evalUninspectedCount++;
      }
    }
  });

  const evalScore = totalWeight > 0 ? Math.min(65, (earnedWeight / totalWeight) * 65) : 0;

  // 2. 법정의무교육 (최대 20점, 3단계 상태: 미점검/이수/미이수)
  const legalItems = [...(data.LEGAL_EDU_COMMON || []), ...(data.LEGAL_EDU_EXTRA[currentEvalInstType] || [])];
  const curYear = new Date().getFullYear();
  let legalScoreSum = 0;
  let legalCompletedCount = 0;
  let legalUncompletedCount = 0;
  let legalUninspectedCount = 0;

  legalItems.forEach(ed => {
    let info = state.legalStatus[ed];
    if (typeof info !== 'object' || info === null) {
      const isLegacyTrue = info === true;
      info = {
        status: isLegacyTrue ? '이수' : '미점검',
        cert_date: getTodayStr(),
        evidence: isLegacyTrue,
        note: ''
      };
      state.legalStatus[ed] = info;
    }

    const st = info.status || (info.completed === true ? '이수' : '미점검');
    const certDate = info.cert_date || '';
    const inYear = certDate.startsWith(String(curYear));
    const hasEvidence = info.evidence === true;

    if (st === '이수' || st === '적합') {
      legalCompletedCount++;
      // V4 핵심 수정: 증빙이 없으면 60점을 주지 않고 반드시 0점 처리 (증빙주의 원칙 준수)
      if (hasEvidence) {
        legalScoreSum += 100;
      } else {
        legalScoreSum += 0; // 증빙 미확인 시 0점 (60점 결함 완전 제거)
      }
    } else if (st === '미이수' || st === '보완필요') {
      legalUncompletedCount++;
      // 점검 완료이나 미충족/보완필요: 0점
    } else if (st === '해당없음') {
      // 해당없음(예: 산업안전보건 사회복지서비스업 정기교육 적용제외)은 모수에서 제외
    } else {
      // 미점검: 가채점 0점
      legalUninspectedCount++;
    }
  });

  const legalAvg = legalItems.length > 0 ? (legalScoreSum / legalItems.length) : 0;
  const legalScore = Math.min(20, (legalAvg / 100) * 20);

  // 3. 종사자 및 수급자 면담 Q&A (최대 15점, 4단계: 미점검 0점, 부족 40점, 보통 70점, 충분 100점)
  const commonQ = (data.COMMON_INTERVIEW && data.COMMON_INTERVIEW['종사자']) || [];
  const extraQ = (data.INSTITUTION_EXTRA_INTERVIEW && data.INSTITUTION_EXTRA_INTERVIEW[currentEvalInstType]) || [];
  const allQ = [...commonQ, ...extraQ];
  let interviewScoreSum = 0;
  let interviewInspectedCount = 0;
  let interviewUninspectedCount = 0;
  let interviewPracticedCount = 0;

  allQ.forEach((q, idx) => {
    let info = state.interviewStatus[idx];
    if (typeof info !== 'object' || info === null) {
      const isLegacyTrue = info === true;
      info = {
        practiced: isLegacyTrue,
        level: isLegacyTrue ? '충분' : '미점검'
      };
      state.interviewStatus[idx] = info;
    }

    if (info.practiced === true) interviewPracticedCount++;
    const level = info.level || '미점검';

    if (level === '충분') {
      interviewScoreSum += 100;
      interviewInspectedCount++;
    } else if (level === '보통') {
      interviewScoreSum += 70;
      interviewInspectedCount++;
    } else if (level === '부족') {
      interviewScoreSum += 40;
      interviewInspectedCount++;
    } else {
      // 미점검 상태는 반드시 0점 처리 (기존 40점 오류 완전 제거)
      interviewUninspectedCount++;
    }
  });

  const interviewAvg = allQ.length > 0 ? (interviewScoreSum / allQ.length) : 0;
  const interviewScore = Math.min(15, (interviewAvg / 100) * 15);

  // 종합 점수 (100점 만점)
  const totalScore = Math.round(evalScore + legalScore + interviewScore);

  // 전체 진행률 및 미점검 수 합산
  const totalItemsCount = items.length + legalItems.length + allQ.length;
  const totalInspectedCount = evalInspectedCount + (legalCompletedCount + legalUncompletedCount) + interviewInspectedCount;
  const completionRate = totalItemsCount > 0 ? Math.round((totalInspectedCount / totalItemsCount) * 100) : 0;
  const totalUninspectedCount = evalUninspectedCount + legalUninspectedCount + interviewUninspectedCount;

  // V4 미비 증빙 건수 종합 집계
  let missingProofCount = 0;
  // 1) 평가지표 증빙 누락
  items.forEach(it => {
    const p = (it.priority || it.no);
    const st = state.evalStatus[p];
    if ((st === '적합' || st === '주의') && !state.evidenceStatus[p]) {
      missingProofCount++;
    }
  });
  // 2) 법정교육 증빙 누락 또는 보완필요
  legalItems.forEach(ed => {
    const info = state.legalStatus[ed];
    if (info && (info.status === '이수' || info.status === '적합') && !info.evidence) {
      missingProofCount++;
    } else if (info && info.status === '보완필요') {
      missingProofCount++;
    }
  });
  // 3) 종사자별 의무교육 증빙 미제출
  (state.workerEduRecords || []).forEach(r => {
    if (r.hasCert === '없음' || r.hasCert === '미확인' || r.status === '보완필요') {
      missingProofCount++;
    }
  });
  // 4) 보수교육 수료증/면제증빙 미제출
  (state.continuingEduRecords || []).forEach(r => {
    if (r.isExempt === '대상' && (r.hasCert === '없음' || r.hasCert === '미확인')) {
      missingProofCount++;
    } else if (r.isExempt === '면제' && (r.exemptProof === '없음' || r.exemptProof === '미확인')) {
      missingProofCount++;
    }
  });
  // 5) 재난훈련 증빙 미비
  (state.disasterDrillRecords || []).forEach(r => {
    if (r.hasLog !== '있음' || r.hasRoster !== '있음' || r.hasPhotos !== '있음') {
      missingProofCount++;
    }
  });
  // 6) 건강검진 확인증 미첨부
  (state.healthCheckRecords || []).forEach(r => {
    if (r.hasCert !== '있음') {
      missingProofCount++;
    }
  });

  // V4 상단 메타데이터 바 UI 동기화
  const metaInstEl = document.getElementById('ev-meta-inst-type');
  if (metaInstEl) metaInstEl.textContent = currentEvalInstType;
  const metaProgEl = document.getElementById('ev-meta-progress');
  if (metaProgEl) metaProgEl.textContent = completionRate + '%';
  const metaProofEl = document.getElementById('ev-meta-missing-proof');
  if (metaProofEl) metaProofEl.textContent = missingProofCount + '건';

  // UI 반영
  const compEl = document.getElementById('ev-completion-rate');
  const compBar = document.getElementById('ev-completion-bar');
  if (compEl) compEl.textContent = completionRate + '%';
  if (compBar) compBar.style.width = completionRate + '%';

  const scoreEl = document.getElementById('ev-total-score');
  if (scoreEl) {
    if (totalUninspectedCount > 0) {
      scoreEl.innerHTML = totalScore + '<span class="text-xs font-normal text-gray-400 ml-1.5">점 (가채점)</span>';
    } else {
      scoreEl.innerHTML = totalScore + '<span class="text-xs font-normal text-gray-400 ml-1.5">점</span>';
    }
  }

  const gradeEl = document.getElementById('ev-grade-badge');
  if (gradeEl) {
    if (totalUninspectedCount > 0) {
      gradeEl.textContent = '진단 진행 중 (미점검 ' + totalUninspectedCount + '건)';
      gradeEl.className = 'px-3 py-1 rounded-full text-xs font-bold bg-amber-100 text-amber-900 border border-amber-300';
    } else {
      let g = 'D 집중개선';
      let cls = 'bg-rose-100 text-rose-800 border-rose-300';
      if (totalScore >= 90) { g = 'A 우수'; cls = 'bg-emerald-100 text-emerald-800 border-emerald-300'; }
      else if (totalScore >= 80) { g = 'B 양호'; cls = 'bg-blue-100 text-blue-800 border-blue-300'; }
      else if (totalScore >= 70) { g = 'C 보완필요'; cls = 'bg-amber-100 text-amber-800 border-amber-300'; }
      gradeEl.textContent = g;
      gradeEl.className = 'px-3 py-1 rounded-full text-xs font-bold border ' + cls;
    }
  }

  const countSuitable = document.getElementById('ev-count-suitable');
  const countCaution = document.getElementById('ev-count-caution');
  const countPoor = document.getElementById('ev-count-poor');
  const countUninspected = document.getElementById('ev-count-uninspected');
  if (countSuitable) countSuitable.textContent = suitableCount + '건';
  if (countCaution) countCaution.textContent = cautionCount + '건';
  if (countPoor) countPoor.textContent = poorCount + '건';
  if (countUninspected) countUninspected.textContent = evalUninspectedCount + '건' + (naCount > 0 ? ` (제외 ${naCount})` : '');

  const evPart = document.getElementById('ev-score-part-eval');
  const eduPart = document.getElementById('ev-score-part-edu');
  const intPart = document.getElementById('ev-score-part-int');
  if (evPart) evPart.textContent = evalScore.toFixed(1) + ' / 65점';
  if (eduPart) eduPart.textContent = legalScore.toFixed(1) + ' / 20점 (' + legalCompletedCount + '/' + legalItems.length + '이수)';
  if (intPart) intPart.textContent = interviewScore.toFixed(1) + ' / 15점 (' + interviewInspectedCount + '/' + allQ.length + '숙지)';

  renderEvalWeakItems(items);
}

// ----------------------------------------------------
// 문서 생성기 연동 매핑
// ----------------------------------------------------
function jumpToGenerator(genName) {
  if (!genName) return;
  const tabMap = {
    '상담일지': 'counsel',
    '욕구사정': 'needs',
    '급여제공계획/결과평가': 'plan',
    '사례관리': 'case',
    '13지침교육일지': 'education',
    '재난훈련일지': 'disaster',
    '고충처리일지': 'grievance',
    '만족도조사': 'newsletter',
    '상태변화기록지': 'counsel'
  };

  const targetTab = tabMap[genName] || 'counsel';
  if (typeof navigateTab === 'function') {
    navigateTab('forms');
    setTimeout(() => {
      if (typeof switchAutoFormTab === 'function') {
        switchAutoFormTab(targetTab);
      }
    }, 100);
  }
}

// ----------------------------------------------------
// 탭 1: 핵심 평가항목 체크리스트 (5단계 판정 + 증빙 + 메모 + 연결생성기)
// ----------------------------------------------------
function renderEvalChecklistTab() {
  const container = document.getElementById('ev-checklist-container');
  if (!container) return;
  const data = window.PLAYON_EVAL_DATA;
  if (!data) return;
  const items = data.EVAL_ITEMS[currentEvalInstType] || [];
  const state = getActiveEvalState();

  if (items.length === 0) {
    container.innerHTML = '<div class="p-6 text-center text-gray-500">등록된 평가항목이 없습니다.</div>';
    return;
  }

  container.innerHTML = items.map(it => {
    const p = (it.priority || it.no);
    const cur = state.evalStatus[p] || '미점검';
    const evidenceOk = state.evidenceStatus[p] === true;
    const memo = state.memoStatus[p] || '';
    const officialTag = it.officialRef || '공단 평가지표 연계';

    let cardBorder = 'border-gray-200 bg-white';
    let statusBadge = '<span class="px-2 py-0.5 rounded text-[11px] font-bold bg-gray-100 text-gray-600 border border-gray-200">미점검 (대기)</span>';

    if (cur === '적합') {
      cardBorder = 'border-emerald-300 bg-emerald-50/20';
      statusBadge = '<span class="px-2 py-0.5 rounded text-[11px] font-bold bg-emerald-100 text-emerald-800 border border-emerald-300">적합 (100%)</span>';
    } else if (cur === '주의') {
      cardBorder = 'border-amber-300 bg-amber-50/30';
      statusBadge = '<span class="px-2 py-0.5 rounded text-[11px] font-bold bg-amber-100 text-amber-800 border border-amber-300">주의 (60%)</span>';
    } else if (cur === '미흡') {
      cardBorder = 'border-rose-300 bg-rose-50/30';
      statusBadge = '<span class="px-2 py-0.5 rounded text-[11px] font-bold bg-rose-100 text-rose-800 border border-rose-300">미흡 (0점)</span>';
    } else if (cur === '해당없음') {
      cardBorder = 'border-slate-300 bg-slate-50/40';
      statusBadge = '<span class="px-2 py-0.5 rounded text-[11px] font-bold bg-slate-200 text-slate-700 border border-slate-300">해당없음 (제외)</span>';
    }

    const statuses = [
      { key: '미점검', label: '미점검', color: 'text-gray-600' },
      { key: '적합', label: '적합', color: 'text-emerald-700' },
      { key: '주의', label: '주의(60%)', color: 'text-amber-700' },
      { key: '미흡', label: '미흡(0점)', color: 'text-rose-700' },
      { key: '해당없음', label: '해당없음', color: 'text-slate-600' }
    ];

    return `
      <div class="p-4 rounded-xl border ${cardBorder} transition-all shadow-2xs mb-4">
        <!-- 헤더 영역 -->
        <div class="flex flex-col sm:flex-row sm:items-center justify-between gap-2 border-b border-gray-100 pb-2.5 mb-3">
          <div>
            <div class="flex items-center gap-2 mb-1 flex-wrap">
              <span class="text-xs font-black text-white bg-black px-2 py-0.5 rounded">${p}순위</span>
              <span class="text-xs font-bold text-gray-500">${escapeHtml(it.area || '공통')}</span>
              <span class="text-xs font-bold text-blue-700 bg-blue-50 border border-blue-200 px-2 py-0.5 rounded">${escapeHtml(officialTag)}</span>
            </div>
            <h4 class="text-sm sm:text-base font-bold text-gray-900">${escapeHtml(it.name)}</h4>
          </div>
          <div class="flex items-center gap-2 self-start sm:self-center">
            ${statusBadge}
            <span class="text-xs font-extrabold text-gray-800 bg-gray-100 px-2.5 py-1 rounded border border-gray-200">배점 ${(it.score || 5)}점</span>
          </div>
        </div>

        <!-- 준비서류 & 점검사항 -->
        <div class="grid grid-cols-1 md:grid-cols-2 gap-3 text-xs mb-3">
          <div class="bg-gray-50 p-2.5 rounded-lg border border-gray-100">
            <strong class="text-gray-900 block mb-1">📋 필수 구비서류</strong>
            <p class="text-gray-600 leading-relaxed">${escapeHtml((it.docs || []).join(', ')) || '별도 서식 준수'}</p>
          </div>
          <div class="bg-gray-50 p-2.5 rounded-lg border border-gray-100">
            <strong class="text-gray-900 block mb-1">🔍 세부 점검사항 및 기준</strong>
            <ul class="list-disc list-inside text-gray-600 space-y-0.5 leading-relaxed">
              ${(it.checks || []).map(c => `<li>${escapeHtml(c)}</li>`).join('')}
            </ul>
          </div>
        </div>

        <!-- 예상지적 & 개선조치 안내 -->
        <div class="grid grid-cols-1 md:grid-cols-2 gap-3 text-xs mb-3.5 bg-amber-50/40 p-2.5 rounded-lg border border-amber-100">
          <div>
            <strong class="text-rose-900 block mb-0.5">⚠️ 예상 지적사항</strong>
            <p class="text-rose-800 text-[11px] leading-relaxed">${escapeHtml(it.risk || '현장 서류 미비 시 감점 위험')}</p>
          </div>
          <div>
            <strong class="text-emerald-900 block mb-0.5">💡 권장 개선조치</strong>
            <p class="text-emerald-800 text-[11px] leading-relaxed">${escapeHtml(it.improvement || '문서 생성기를 활용해 최신 서식을 구비합니다.')}</p>
          </div>
        </div>

        <!-- 판정 라디오, 증빙 체크박스, 연결 생성기 버튼 -->
        <div class="flex flex-col sm:flex-row sm:items-center justify-between gap-3 bg-gray-50/90 p-3 rounded-lg border border-gray-200 mb-3">
          <div class="flex items-center gap-2 sm:gap-3 flex-wrap">
            <span class="text-xs font-bold text-gray-800">준비상태:</span>
            ${statuses.map(s => `
              <label class="flex items-center gap-1 cursor-pointer text-xs font-semibold ${cur === s.key ? s.color + ' font-bold' : 'text-gray-500'}">
                <input type="radio" name="eval_${p}" value="${s.key}" ${cur === s.key ? 'checked' : ''} onchange="onEvalItemStatusChange(${p}, '${s.key}')" class="focus:ring-gray-400">
                ${s.label}
              </label>
            `).join('')}
          </div>
          <div class="flex items-center gap-3">
            <label class="flex items-center gap-1.5 cursor-pointer text-xs font-bold text-gray-800 bg-white px-2.5 py-1.5 rounded border border-gray-300 hover:bg-gray-50">
              <input type="checkbox" ${evidenceOk ? 'checked' : ''} onchange="onEvalItemEvidenceChange(${p}, this.checked)" class="w-4 h-4 text-emerald-600 rounded">
              <span>증빙자료 확인</span>
            </label>
            ${it.generator ? `
              <button type="button" onclick="jumpToGenerator('${escapeHtml(it.generator)}')" class="px-2.5 py-1.5 rounded bg-blue-600 hover:bg-blue-700 text-white font-bold text-xs flex items-center gap-1 shadow-2xs transition-all cursor-pointer">
                <span class="material-symbols-outlined text-[14px]">auto_stories</span>
                <span>${escapeHtml(it.generator)} 바로작성</span>
              </button>
            ` : ''}
          </div>
        </div>

        <!-- 판단근거 및 메모 입력칸 -->
        <div>
          <label class="text-[11px] font-bold text-gray-600 block mb-1">판단근거 및 현장 실사 메모</label>
          <textarea rows="2" placeholder="판단 근거, 서류철 위치, 특이사항을 기록하세요 (예: 2026년 상반기 결과평가 완료, 보호자 유선확인 서명철 2권 보관)"
            onchange="onEvalItemMemoChange(${p}, this.value)"
            class="w-full px-3 py-1.5 rounded-lg border border-gray-200 text-xs text-gray-800 focus:outline-none focus:border-black bg-white">${escapeHtml(memo)}</textarea>
        </div>
      </div>
    `;
  }).join('');
}

function onEvalItemStatusChange(itemPriority, status) {
  const state = getActiveEvalState();
  state.evalStatus[itemPriority] = status;
  renderEvalChecklistTab();
  updateEvalDashboard();
}

function onEvalItemEvidenceChange(itemPriority, checked) {
  const state = getActiveEvalState();
  state.evidenceStatus[itemPriority] = checked;
  updateEvalDashboard();
}

function onEvalItemMemoChange(itemPriority, text) {
  const state = getActiveEvalState();
  state.memoStatus[itemPriority] = text;
}

// ----------------------------------------------------
// 탭 2: 법정의무교육 이수 점검 (3단계: 미점검 / 이수 / 미이수)
// ----------------------------------------------------
// ----------------------------------------------------
// 탭 2: 법정의무교육 이수 및 종사자별 증빙 관리 (V4 완성형)
// 1) 기관단위 교육목록 (인정증빙/법적근거/산업안전보건 정기교육 적용제외 뱃지)
// 2) 종사자별 1인×1과정 증빙 체크리스트 (20개 컬럼 명세, 행 추가/삭제)
// 3) 과정별 대상자/이수자/미이수자/면제자 자동 집계표
// ----------------------------------------------------
function renderEvalLegalTab() {
  const container = document.getElementById('ev-legal-container');
  if (!container) return;
  const data = window.PLAYON_EVAL_DATA;
  if (!data) return;
  const legalItems = [...(data.LEGAL_EDU_COMMON || []), ...(data.LEGAL_EDU_EXTRA[currentEvalInstType] || [])];
  const state = getActiveEvalState();
  if (!state.workerEduRecords) state.workerEduRecords = [];

  // V4 카탈로그 매핑
  const catalog = data.V4_LEGAL_EDU_CATALOG || [];

  // 집계 데이터 계산
  const courseSummary = {};
  legalItems.forEach(name => {
    courseSummary[name] = {
      target: 0,
      completed: 0,
      certVerified: 0,
      uncompleted: 0,
      missingProof: 0,
      exempt: 0,
      uninspected: 0
    };
  });

  state.workerEduRecords.forEach(r => {
    const cname = r.courseName || '';
    if (!courseSummary[cname]) {
      courseSummary[cname] = { target: 0, completed: 0, certVerified: 0, uncompleted: 0, missingProof: 0, exempt: 0, uninspected: 0 };
    }
    courseSummary[cname].target++;
    if (r.status === '적합') {
      courseSummary[cname].completed++;
      if (r.hasCert === '있음') courseSummary[cname].certVerified++;
    } else if (r.status === '보완필요') {
      courseSummary[cname].missingProof++;
    } else if (r.status === '미충족') {
      courseSummary[cname].uncompleted++;
    } else if (r.status === '해당없음') {
      courseSummary[cname].exempt++;
    } else {
      courseSummary[cname].uninspected++;
    }
  });

  container.innerHTML = `
    <!-- 상단 안내 배너 -->
    <div class="p-4 bg-blue-50 border border-blue-200 rounded-xl text-xs sm:text-sm text-blue-950 leading-relaxed shadow-2xs">
      <div class="flex items-start gap-2.5">
        <span class="material-symbols-outlined text-blue-700 text-lg mt-0.5">verified_user</span>
        <div>
          <strong class="font-bold text-blue-900 block mb-1">법정의무교육 이수 및 증빙 관리 지침 (20% 가중치)</strong>
          <p class="text-xs text-blue-900 leading-normal">
            · <strong>인정 증빙 기준:</strong> 외부 위탁교육은 <span class="font-bold underline">수료증(발급일 확인)</span> 필수, 자체 집합교육은 <span class="font-bold underline">교육일지 + 참석자 서명부 + 교육자료</span> 구비 시 유효합니다.<br>
            · <strong>증빙 누락 엄격 감점 배제:</strong> 증빙이 확인되지 않은 '이수'에 60점을 부여하던 결함을 제거하고, 증빙 확인 완료 시에만 100점을 반영합니다.<br>
            · <strong>산업안전보건 정기교육 적용 제외:</strong> 산업안전보건법 시행령 [별표 1] 제5호에 따라 사회복지 서비스업은 일반 정기안전교육 적용 제외 대상이므로 필수교육 미이수로 감점되지 않습니다.
          </p>
        </div>
      </div>
    </div>

    <!-- 1. 기관 단위 법정교육 목록 현황 카드 -->
    <div class="bg-white p-5 rounded-2xl border border-gray-200 shadow-2xs">
      <h4 class="font-bold text-sm text-gray-900 mb-3 flex items-center justify-between">
        <span>1. 기관 단위 법정의무교육 기본 점검 (${legalItems.length}개 과정)</span>
        <span class="text-xs text-gray-500 font-normal">인정 증빙 확인 시에만 점수 반영</span>
      </h4>
      <div class="grid grid-cols-1 md:grid-cols-2 gap-3">
        ${legalItems.map((ed, idx) => {
          let info = state.legalStatus[ed];
          if (typeof info !== 'object' || info === null) {
            info = { status: '미점검', cert_date: getTodayStr(), evidence: false, note: '' };
            state.legalStatus[ed] = info;
          }
          const curStatus = info.status || '미점검';
          const certDate = info.cert_date || getTodayStr();
          const hasEvidence = info.evidence === true;
          const note = info.note || '';

          const catItem = catalog.find(c => c.name.includes(ed) || ed.includes(c.name));
          const lawRef = catItem ? catItem.lawRef : '장기요양기관 평가기준';
          const isSafety = ed.includes('산업안전');

          return `
            <div class="p-3.5 rounded-xl border ${curStatus === '적합' || curStatus === '이수' ? 'border-emerald-300 bg-emerald-50/15' : (curStatus === '미이수' || curStatus === '보완필요' ? 'border-rose-200 bg-rose-50/15' : 'border-gray-200 bg-white')}">
              <div class="flex items-start justify-between gap-2 mb-2 pb-2 border-b border-gray-100">
                <div>
                  <div class="flex items-center gap-1.5 flex-wrap">
                    <span class="text-xs font-bold text-gray-900">${idx + 1}. ${escapeHtml(ed)}</span>
                    ${isSafety ? '<span class="text-[10px] px-1.5 py-0.5 rounded bg-amber-100 text-amber-800 font-bold border border-amber-300">기준확인필요 (사회복지서비스업 정기교육 적용제외)</span>' : ''}
                  </div>
                  <span class="text-[10px] text-gray-500 block mt-0.5">${escapeHtml(lawRef)}</span>
                </div>
                <div class="flex items-center gap-2">
                  <select onchange="onEvalLegalFieldChange('${escapeHtml(ed)}', 'status', this.value)" class="text-xs px-2 py-1 rounded border border-gray-300 font-bold ${curStatus === '적합' || curStatus === '이수' ? 'bg-emerald-50 text-emerald-800' : (curStatus === '미이수' ? 'bg-rose-50 text-rose-800' : 'bg-gray-50 text-gray-700')}">
                    <option value="미점검" ${curStatus === '미점검' ? 'selected' : ''}>미점검 (0점)</option>
                    <option value="적합" ${curStatus === '적합' || curStatus === '이수' ? 'selected' : ''}>적합 (증빙확인 완료)</option>
                    <option value="보완필요" ${curStatus === '보완필요' ? 'selected' : ''}>보완필요 (증빙미비, 0점)</option>
                    <option value="미이수" ${curStatus === '미이수' ? 'selected' : ''}>미이수 (미충족, 0점)</option>
                    <option value="해당없음" ${curStatus === '해당없음' ? 'selected' : ''}>해당없음 (산정제외)</option>
                  </select>
                </div>
              </div>
              <div class="grid grid-cols-1 sm:grid-cols-3 gap-2 text-xs">
                <div>
                  <label class="text-[10px] text-gray-500 block mb-0.5">수료일자</label>
                  <input type="date" value="${escapeHtml(certDate)}" onchange="onEvalLegalFieldChange('${escapeHtml(ed)}', 'cert_date', this.value)"
                    class="w-full px-2 py-1 rounded border border-gray-300 text-xs bg-white">
                </div>
                <div>
                  <label class="text-[10px] text-gray-500 block mb-0.5">필수 증빙 확인</label>
                  <label class="flex items-center gap-1.5 mt-1 text-xs font-semibold text-gray-800 cursor-pointer">
                    <input type="checkbox" ${hasEvidence ? 'checked' : ''} onchange="onEvalLegalFieldChange('${escapeHtml(ed)}', 'evidence', this.checked)" class="w-4 h-4 text-blue-600 rounded">
                    <span>수료증/서명부 구비</span>
                  </label>
                </div>
                <div>
                  <label class="text-[10px] text-gray-500 block mb-0.5">보완사항 및 비고</label>
                  <input type="text" value="${escapeHtml(note)}" placeholder="미참석자 보완 등" onchange="onEvalLegalFieldChange('${escapeHtml(ed)}', 'note', this.value)"
                    class="w-full px-2 py-1 rounded border border-gray-300 text-xs bg-white">
                </div>
              </div>
            </div>
          `;
        }).join('')}
      </div>
    </div>

    <!-- 2. 종사자별 1인×1과정 교육 증빙 체크리스트 테이블 (20개 컬럼 명세) -->
    <div class="bg-white p-5 rounded-2xl border border-gray-200 shadow-2xs">
      <div class="flex flex-col sm:flex-row sm:items-center justify-between gap-3 mb-3">
        <div>
          <h4 class="font-bold text-sm text-gray-900 flex items-center gap-2">
            <span>2. 종사자별 교육 증빙 체크리스트</span>
            <span class="px-2 py-0.5 rounded text-[11px] bg-blue-100 text-blue-800 font-bold">${state.workerEduRecords.length}건 등록됨</span>
          </h4>
          <p class="text-xs text-gray-500 mt-0.5">종사자 1명 × 교육 1과정 = 1행으로 증빙(수료증·일지·서명부·교재)을 정밀 관리합니다.</p>
        </div>
        <button type="button" onclick="addWorkerEduRow()" class="px-3.5 py-1.5 rounded-lg bg-black text-white hover:bg-gray-800 text-xs font-bold flex items-center gap-1 transition-all cursor-pointer">
          <span class="material-symbols-outlined text-[16px]">add</span>
          종사자 교육 행 추가
        </button>
      </div>

      <div class="overflow-x-auto border border-gray-200 rounded-xl">
        <table class="w-full text-xs text-left border-collapse min-w-[1300px]">
          <thead class="bg-gray-100 text-gray-700 font-bold border-b border-gray-200">
            <tr>
              <th class="p-2 w-12 text-center">번호</th>
              <th class="p-2 w-24">종사자명</th>
              <th class="p-2 w-28 text-rose-700 font-bold"><span class="text-rose-600 mr-0.5">*</span>직종 (필수)</th>
              <th class="p-2 w-36">교육과정명</th>
              <th class="p-2 w-28">교육기관</th>
              <th class="p-2 w-20">교육방법</th>
              <th class="p-2 w-24">수료일자</th>
              <th class="p-2 w-20">수료증</th>
              <th class="p-2 w-20">교육일지</th>
              <th class="p-2 w-20">참석서명부</th>
              <th class="p-2 w-20">교육자료</th>
              <th class="p-2 w-32">증빙보관위치</th>
              <th class="p-2 w-24">점검결과</th>
              <th class="p-2 w-32">미비사항</th>
              <th class="p-2 w-24">보완기한</th>
              <th class="p-2 w-16 text-center">관리</th>
            </tr>
          </thead>
          <tbody class="divide-y divide-gray-200 bg-white">
            ${state.workerEduRecords.length === 0 ? '<tr><td colspan="16" class="p-6 text-center text-gray-400">등록된 종사자 교육 증빙 기록이 없습니다. 상단 [행 추가] 버튼을 눌러 추가하세요.</td></tr>' : ''}
            ${state.workerEduRecords.map((r, idx) => `
              <tr class="hover:bg-gray-50/80">
                <td class="p-2 text-center text-gray-500 font-bold">${idx + 1}</td>
                <td class="p-2"><input type="text" list="eval-common-workers-list" value="${escapeHtml(r.workerName || '')}" onchange="onWorkerEduChange('${r.id}', 'workerName', this.value)" class="w-full px-1.5 py-1 rounded border border-gray-300 bg-white" placeholder="이름"></td>
                <td class="p-2">${renderJobTitleCellHtml(r.id, 'we', r.jobTitle, r.jobTitleCustom, 'onWorkerEduChange')}</td>
                <td class="p-2"><input type="text" value="${escapeHtml(r.courseName || '')}" onchange="onWorkerEduChange('${r.id}', 'courseName', this.value)" class="w-full px-1.5 py-1 rounded border border-gray-300 bg-white" placeholder="교육명"></td>
                <td class="p-2"><input type="text" value="${escapeHtml(r.eduOrg || '')}" onchange="onWorkerEduChange('${r.id}', 'eduOrg', this.value)" class="w-full px-1.5 py-1 rounded border border-gray-300 bg-white" placeholder="기관명"></td>
                <td class="p-2">
                  <select onchange="onWorkerEduChange('${r.id}', 'eduMethod', this.value)" class="w-full px-1.5 py-1 rounded border border-gray-300 bg-white">
                    <option value="온라인" ${r.eduMethod === '온라인' ? 'selected' : ''}>온라인</option>
                    <option value="집합" ${r.eduMethod === '집합' ? 'selected' : ''}>집합</option>
                    <option value="자체" ${r.eduMethod === '자체' ? 'selected' : ''}>자체</option>
                    <option value="기타" ${r.eduMethod === '기타' ? 'selected' : ''}>기타</option>
                  </select>
                </td>
                <td class="p-2"><input type="date" value="${escapeHtml(r.certDate || '')}" onchange="onWorkerEduChange('${r.id}', 'certDate', this.value)" class="w-full px-1.5 py-1 rounded border border-gray-300 bg-white"></td>
                <td class="p-2">
                  <select onchange="onWorkerEduChange('${r.id}', 'hasCert', this.value)" class="w-full px-1 py-1 rounded border border-gray-300 bg-white">
                    <option value="있음" ${r.hasCert === '있음' ? 'selected' : ''}>있음</option>
                    <option value="없음" ${r.hasCert === '없음' ? 'selected' : ''}>없음</option>
                    <option value="미확인" ${r.hasCert === '미확인' ? 'selected' : ''}>미확인</option>
                    <option value="해당없음" ${r.hasCert === '해당없음' ? 'selected' : ''}>해당없음</option>
                  </select>
                </td>
                <td class="p-2">
                  <select onchange="onWorkerEduChange('${r.id}', 'hasLog', this.value)" class="w-full px-1 py-1 rounded border border-gray-300 bg-white">
                    <option value="있음" ${r.hasLog === '있음' ? 'selected' : ''}>있음</option>
                    <option value="없음" ${r.hasLog === '없음' ? 'selected' : ''}>없음</option>
                    <option value="미확인" ${r.hasLog === '미확인' ? 'selected' : ''}>미확인</option>
                  </select>
                </td>
                <td class="p-2">
                  <select onchange="onWorkerEduChange('${r.id}', 'hasSign', this.value)" class="w-full px-1 py-1 rounded border border-gray-300 bg-white">
                    <option value="있음" ${r.hasSign === '있음' ? 'selected' : ''}>있음</option>
                    <option value="없음" ${r.hasSign === '없음' ? 'selected' : ''}>없음</option>
                    <option value="해당없음" ${r.hasSign === '해당없음' ? 'selected' : ''}>해당없음</option>
                  </select>
                </td>
                <td class="p-2">
                  <select onchange="onWorkerEduChange('${r.id}', 'hasMaterial', this.value)" class="w-full px-1 py-1 rounded border border-gray-300 bg-white">
                    <option value="있음" ${r.hasMaterial === '있음' ? 'selected' : ''}>있음</option>
                    <option value="없음" ${r.hasMaterial === '없음' ? 'selected' : ''}>없음</option>
                    <option value="미확인" ${r.hasMaterial === '미확인' ? 'selected' : ''}>미확인</option>
                  </select>
                </td>
                <td class="p-2"><input type="text" value="${escapeHtml(r.proofPath || '')}" onchange="onWorkerEduChange('${r.id}', 'proofPath', this.value)" class="w-full px-1.5 py-1 rounded border border-gray-300 bg-white" placeholder="파일명/위치"></td>
                <td class="p-2">
                  <select onchange="onWorkerEduChange('${r.id}', 'status', this.value)" class="w-full px-1.5 py-1 rounded border font-bold ${r.status === '적합' ? 'border-emerald-400 bg-emerald-50 text-emerald-800' : (r.status === '보완필요' ? 'border-amber-400 bg-amber-50 text-amber-800' : (r.status === '미충족' ? 'border-rose-400 bg-rose-50 text-rose-800' : 'border-gray-300 bg-white text-gray-700'))}">
                    <option value="미점검" ${r.status === '미점검' ? 'selected' : ''}>미점검</option>
                    <option value="적합" ${r.status === '적합' ? 'selected' : ''}>적합</option>
                    <option value="보완필요" ${r.status === '보완필요' ? 'selected' : ''}>보완필요</option>
                    <option value="미충족" ${r.status === '미충족' ? 'selected' : ''}>미충족</option>
                    <option value="해당없음" ${r.status === '해당없음' ? 'selected' : ''}>해당없음</option>
                  </select>
                </td>
                <td class="p-2"><input type="text" value="${escapeHtml(r.deficiency || '')}" onchange="onWorkerEduChange('${r.id}', 'deficiency', this.value)" class="w-full px-1.5 py-1 rounded border border-gray-300 bg-white" placeholder="미비사유"></td>
                <td class="p-2"><input type="date" value="${escapeHtml(r.deadline || '')}" onchange="onWorkerEduChange('${r.id}', 'deadline', this.value)" class="w-full px-1.5 py-1 rounded border border-gray-300 bg-white"></td>
                <td class="p-2 text-center">
                  <button type="button" onclick="deleteWorkerEduRow('${r.id}')" class="text-rose-600 hover:text-rose-800 p-1 rounded cursor-pointer" title="삭제">
                    <span class="material-symbols-outlined text-[16px]">delete</span>
                  </button>
                </td>
              </tr>
            `).join('')}
          </tbody>
        </table>
      </div>
    </div>

    <!-- 3. 교육 대상자 및 이수현황 자동 집계표 -->
    <div class="bg-white p-5 rounded-2xl border border-gray-200 shadow-2xs">
      <h4 class="font-bold text-sm text-gray-900 mb-3 flex items-center justify-between">
        <span>3. 교육과정별 대상자 및 이수현황 자동 집계표</span>
        <span class="text-xs text-gray-500 font-normal">종사자 명단 연계 실시간 집계</span>
      </h4>
      <div class="overflow-x-auto border border-gray-200 rounded-xl">
        <table class="w-full text-xs text-left border-collapse">
          <thead class="bg-gray-100 text-gray-700 font-bold border-b border-gray-200">
            <tr>
              <th class="p-2.5">교육과정명</th>
              <th class="p-2.5 text-center">대상 종사자수</th>
              <th class="p-2.5 text-center">이수인원</th>
              <th class="p-2.5 text-center">수료증 확인</th>
              <th class="p-2.5 text-center">미이수 인원</th>
              <th class="p-2.5 text-center">증빙 미제출</th>
              <th class="p-2.5 text-center">면제 인원</th>
              <th class="p-2.5 text-center">미점검 인원</th>
              <th class="p-2.5 text-center">교육 이수율</th>
              <th class="p-2.5 text-center">증빙 확인율</th>
            </tr>
          </thead>
          <tbody class="divide-y divide-gray-200 bg-white">
            ${Object.keys(courseSummary).map(cname => {
              const cs = courseSummary[cname];
              const validTarget = cs.target - cs.exempt;
              const eduRate = validTarget > 0 ? Math.round((cs.completed / validTarget) * 100) : (cs.target > 0 && cs.exempt === cs.target ? 100 : 0);
              const proofRate = validTarget > 0 ? Math.round((cs.certVerified / validTarget) * 100) : 0;
              return `
                <tr class="hover:bg-gray-50/60">
                  <td class="p-2.5 font-bold text-gray-900">${escapeHtml(cname)}</td>
                  <td class="p-2.5 text-center">${cs.target}명</td>
                  <td class="p-2.5 text-center font-bold text-emerald-700">${cs.completed}명</td>
                  <td class="p-2.5 text-center text-blue-700">${cs.certVerified}명</td>
                  <td class="p-2.5 text-center text-rose-600">${cs.uncompleted}명</td>
                  <td class="p-2.5 text-center text-amber-600 font-bold">${cs.missingProof}명</td>
                  <td class="p-2.5 text-center text-gray-500">${cs.exempt}명</td>
                  <td class="p-2.5 text-center text-gray-400">${cs.uninspected}명</td>
                  <td class="p-2.5 text-center font-extrabold ${eduRate >= 100 ? 'text-emerald-700' : 'text-amber-700'}">${eduRate}%</td>
                  <td class="p-2.5 text-center font-extrabold ${proofRate >= 100 ? 'text-blue-700' : 'text-gray-600'}">${proofRate}%</td>
                </tr>
              `;
            }).join('')}
          </tbody>
        </table>
      </div>
    </div>

    <datalist id="eval-common-workers-list">${getCommonStaffNames().map(n => `<option value="${escapeHtml(n)}">`).join("")}</datalist>  `;
}

function onEvalLegalFieldChange(ed, field, val) {
  const state = getActiveEvalState();
  if (typeof state.legalStatus[ed] !== 'object' || state.legalStatus[ed] === null) {
    state.legalStatus[ed] = { status: '미점검', cert_date: getTodayStr(), evidence: false, note: '' };
  }
  state.legalStatus[ed][field] = val;
  if (field === 'status') {
    state.legalStatus[ed].completed = (val === '적합' || val === '이수');
    renderEvalLegalTab();
  }
  updateEvalDashboard();
}

function addWorkerEduRow() {
  const state = getActiveEvalState();
  if (!state.workerEduRecords) state.workerEduRecords = [];
  const newId = 'we_' + Date.now();
  state.workerEduRecords.push({
    id: newId,
    workerName: '',
    jobTitle: '요양보호사',
    courseName: '노인인권보호교육',
    eduOrg: '',
    eduMethod: '온라인',
    year: String(new Date().getFullYear()),
    cycle: '연간',
    eduDate: getTodayStr(),
    certDate: getTodayStr(),
    certIssueDate: '',
    hasCert: '미확인',
    hasLog: '미확인',
    hasSign: '해당없음',
    hasMaterial: '미확인',
    proofPath: '',
    status: '미점검',
    deficiency: '',
    deadline: ''
  });
  renderEvalLegalTab();
  updateEvalDashboard();
}

function deleteWorkerEduRow(id) {
  const state = getActiveEvalState();
  if (!state.workerEduRecords) return;
  state.workerEduRecords = state.workerEduRecords.filter(r => r.id !== id);
  renderEvalLegalTab();
  updateEvalDashboard();
}

function onWorkerEduChange(id, field, val) {
  const state = getActiveEvalState();
  if (!state.workerEduRecords) return;
  const row = state.workerEduRecords.find(r => r.id === id);
  if (row) {
    row[field] = val;
    if (field === 'jobTitle') {
      const customEl = document.getElementById(`we_custom_${id}`);
      if (customEl) {
        if (val === '기타') { customEl.classList.remove('hidden'); customEl.focus(); }
        else { customEl.classList.add('hidden'); }
      }
    }
    if (field === 'workerName') {
      autoFillJobFromRoster(row, val);
    }
    syncWorkerJobAcrossRecords(row.workerName, row.jobTitle, row.jobTitleCustom);
    updateEvalDashboard();
  }
}

// ----------------------------------------------------
// 탭 3: 직종별 보수교육 증빙 관리 (V4 신규)
// 요양보호사 2년 주기 8시간 및 사회복지사/간호사 보수교육, 면제 사유 확인
// ----------------------------------------------------
function renderEvalContinuingTab() {
  const container = document.getElementById('ev-continuing-container');
  if (!container) return;
  const state = getActiveEvalState();
  if (!state.continuingEduRecords) state.continuingEduRecords = [];

  container.innerHTML = `
    <div class="p-4 bg-purple-50 border border-purple-200 rounded-xl text-xs sm:text-sm text-purple-950 leading-relaxed shadow-2xs">
      <div class="flex items-start gap-2.5">
        <span class="material-symbols-outlined text-purple-700 text-lg mt-0.5">school</span>
        <div>
          <strong class="font-bold text-purple-900 block mb-1">직종별 보수교육 및 면제 관리 지침</strong>
          <p class="text-xs text-purple-900 leading-normal">
            · <strong>요양보호사 보수교육:</strong> 노인복지법 제39조의2에 따라 장기요양기관 근무 요양보호사는 2년마다 8시간 보수교육이 의무입니다.<br>
            · <strong>면제 기준 적용:</strong> 자격취득일만으로 임의 확정하지 않고, <span class="font-bold underline">당해연도 신규 취득, 직전연도 인정범위, 공인 유예 사유</span> 및 증빙을 대조하여 판정합니다. 면제자는 미이수자로 집계되지 않습니다.<br>
            · <strong>타 직종(사회복지사·간호사 등):</strong> 각 직종별 법령상 연간 8시간 이상 보수교육 이수 및 수료증 첨부를 점검합니다.
          </p>
        </div>
      </div>
    </div>

    <div class="bg-white p-5 rounded-2xl border border-gray-200 shadow-2xs">
      <div class="flex flex-col sm:flex-row sm:items-center justify-between gap-3 mb-3">
        <div>
          <h4 class="font-bold text-sm text-gray-900 flex items-center gap-2">
            <span>직종별 보수교육 및 면제 증빙 점검부</span>
            <span class="px-2 py-0.5 rounded text-[11px] bg-purple-100 text-purple-800 font-bold">${state.continuingEduRecords.length}명 관리 중</span>
          </h4>
          <p class="text-xs text-gray-500 mt-0.5">자격취득일, 대상연도, 교육기관, 수료증 및 면제 사유를 기록합니다.</p>
        </div>
        <button type="button" onclick="addContinuingEduRow()" class="px-3.5 py-1.5 rounded-lg bg-black text-white hover:bg-gray-800 text-xs font-bold flex items-center gap-1 transition-all cursor-pointer">
          <span class="material-symbols-outlined text-[16px]">add</span>
          종사자 보수교육 행 추가
        </button>
      </div>

      <div class="overflow-x-auto border border-gray-200 rounded-xl">
        <table class="w-full text-xs text-left border-collapse min-w-[1200px]">
          <thead class="bg-gray-100 text-gray-700 font-bold border-b border-gray-200">
            <tr>
              <th class="p-2 w-12 text-center">번호</th>
              <th class="p-2 w-24">종사자명</th>
              <th class="p-2 w-28 text-rose-700 font-bold"><span class="text-rose-600 mr-0.5">*</span>직종 (필수)</th>
              <th class="p-2 w-28">자격취득일</th>
              <th class="p-2 w-20">대상연도</th>
              <th class="p-2 w-24">최근수료일</th>
              <th class="p-2 w-20">교육시간</th>
              <th class="p-2 w-32">교육기관</th>
              <th class="p-2 w-20">수료증</th>
              <th class="p-2 w-20">면제여부</th>
              <th class="p-2 w-36">면제사유</th>
              <th class="p-2 w-28">면제증빙</th>
              <th class="p-2 w-24">다음대상연도</th>
              <th class="p-2 w-24">점검상태</th>
              <th class="p-2 w-16 text-center">관리</th>
            </tr>
          </thead>
          <tbody class="divide-y divide-gray-200 bg-white">
            ${state.continuingEduRecords.length === 0 ? '<tr><td colspan="15" class="p-6 text-center text-gray-400">등록된 보수교육 기록이 없습니다. 상단 [행 추가] 버튼을 눌러 추가하세요.</td></tr>' : ''}
            ${state.continuingEduRecords.map((r, idx) => `
              <tr class="hover:bg-gray-50/80">
                <td class="p-2 text-center text-gray-500 font-bold">${idx + 1}</td>
                <td class="p-2"><input type="text" list="eval-common-workers-list" value="${escapeHtml(r.workerName || '')}" onchange="onContinuingEduChange('${r.id}', 'workerName', this.value)" class="w-full px-1.5 py-1 rounded border border-gray-300 bg-white" placeholder="이름"></td>
                <td class="p-2">${renderJobTitleCellHtml(r.id, 'ce', r.jobTitle, r.jobTitleCustom, 'onContinuingEduChange')}</td>
                <td class="p-2"><input type="date" value="${escapeHtml(r.certDate || '')}" onchange="onContinuingEduChange('${r.id}', 'certDate', this.value)" class="w-full px-1.5 py-1 rounded border border-gray-300 bg-white"></td>
                <td class="p-2"><input type="text" value="${escapeHtml(r.targetYear || '')}" onchange="onContinuingEduChange('${r.id}', 'targetYear', this.value)" class="w-full px-1.5 py-1 rounded border border-gray-300 bg-white" placeholder="2026"></td>
                <td class="p-2"><input type="date" value="${escapeHtml(r.recentDate || '')}" onchange="onContinuingEduChange('${r.id}', 'recentDate', this.value)" class="w-full px-1.5 py-1 rounded border border-gray-300 bg-white"></td>
                <td class="p-2"><input type="text" value="${escapeHtml(r.eduHours || '')}" onchange="onContinuingEduChange('${r.id}', 'eduHours', this.value)" class="w-full px-1.5 py-1 rounded border border-gray-300 bg-white" placeholder="8시간"></td>
                <td class="p-2"><input type="text" value="${escapeHtml(r.eduOrg || '')}" onchange="onContinuingEduChange('${r.id}', 'eduOrg', this.value)" class="w-full px-1.5 py-1 rounded border border-gray-300 bg-white" placeholder="기관명"></td>
                <td class="p-2">
                  <select onchange="onContinuingEduChange('${r.id}', 'hasCert', this.value)" class="w-full px-1 py-1 rounded border border-gray-300 bg-white">
                    <option value="있음" ${r.hasCert === '있음' ? 'selected' : ''}>있음</option>
                    <option value="없음" ${r.hasCert === '없음' ? 'selected' : ''}>없음</option>
                    <option value="미확인" ${r.hasCert === '미확인' ? 'selected' : ''}>미확인</option>
                    <option value="해당없음" ${r.hasCert === '해당없음' ? 'selected' : ''}>해당없음</option>
                  </select>
                </td>
                <td class="p-2">
                  <select onchange="onContinuingEduChange('${r.id}', 'isExempt', this.value)" class="w-full px-1 py-1 rounded border border-gray-300 font-bold ${r.isExempt === '면제' ? 'bg-purple-50 text-purple-800' : 'bg-white text-gray-800'}">
                    <option value="대상" ${r.isExempt === '대상' ? 'selected' : ''}>대상</option>
                    <option value="면제" ${r.isExempt === '면제' ? 'selected' : ''}>면제</option>
                  </select>
                </td>
                <td class="p-2">
                  <select onchange="onContinuingEduChange('${r.id}', 'exemptReason', this.value)" class="w-full px-1 py-1 rounded border border-gray-300 bg-white text-[11px]">
                    <option value="해당없음" ${r.exemptReason === '해당없음' ? 'selected' : ''}>해당없음 (교육대상)</option>
                    <option value="당해연도 신규 자격취득자" ${r.exemptReason === '당해연도 신규 자격취득자' ? 'selected' : ''}>당해연도 신규 취득</option>
                    <option value="직전연도 10월 이후 이수/취득" ${r.exemptReason === '직전연도 10월 이후 이수/취득' ? 'selected' : ''}>직전연도 인정범위</option>
                    <option value="질병·입원·휴직 등 공인유예" ${r.exemptReason === '질병·입원·휴직 등 공인유예' ? 'selected' : ''}>공인 유예 승인</option>
                    <option value="비대상 (장기요양 미종사)" ${r.exemptReason === '비대상 (장기요양 미종사)' ? 'selected' : ''}>장기요양 미종사</option>
                  </select>
                </td>
                <td class="p-2"><input type="text" value="${escapeHtml(r.exemptProof || '')}" onchange="onContinuingEduChange('${r.id}', 'exemptProof', this.value)" class="w-full px-1.5 py-1 rounded border border-gray-300 bg-white" placeholder="자격증사본 등"></td>
                <td class="p-2"><input type="text" value="${escapeHtml(r.nextYear || '')}" onchange="onContinuingEduChange('${r.id}', 'nextYear', this.value)" class="w-full px-1.5 py-1 rounded border border-gray-300 bg-white" placeholder="2028"></td>
                <td class="p-2">
                  <select onchange="onContinuingEduChange('${r.id}', 'status', this.value)" class="w-full px-1.5 py-1 rounded border font-bold ${r.status === '적합' ? 'border-emerald-400 bg-emerald-50 text-emerald-800' : (r.status === '보완필요' ? 'border-amber-400 bg-amber-50 text-amber-800' : 'border-rose-400 bg-rose-50 text-rose-800')}">
                    <option value="미점검" ${r.status === '미점검' ? 'selected' : ''}>미점검</option>
                    <option value="적합" ${r.status === '적합' ? 'selected' : ''}>적합</option>
                    <option value="보완필요" ${r.status === '보완필요' ? 'selected' : ''}>보완필요</option>
                    <option value="미충족" ${r.status === '미충족' ? 'selected' : ''}>미충족</option>
                  </select>
                </td>
                <td class="p-2 text-center">
                  <button type="button" onclick="deleteContinuingEduRow('${r.id}')" class="text-rose-600 hover:text-rose-800 p-1 rounded cursor-pointer" title="삭제">
                    <span class="material-symbols-outlined text-[16px]">delete</span>
                  </button>
                </td>
              </tr>
            `).join('')}
          </tbody>
        </table>
      </div>
    </div>

    <datalist id="eval-common-workers-list">${getCommonStaffNames().map(n => `<option value="${escapeHtml(n)}">`).join("")}</datalist>  `;
}

function addContinuingEduRow() {
  const state = getActiveEvalState();
  if (!state.continuingEduRecords) state.continuingEduRecords = [];
  state.continuingEduRecords.push({
    id: 'ce_' + Date.now(),
    workerName: '',
    jobTitle: '요양보호사',
    certDate: '',
    targetYear: String(new Date().getFullYear()),
    recentDate: '',
    eduHours: '8시간',
    eduOrg: '국민건강보험공단 지정교육기관',
    hasCert: '미확인',
    isExempt: '대상',
    exemptReason: '해당없음',
    exemptProof: '',
    nextYear: '',
    status: '미점검'
  });
  renderEvalContinuingTab();
  updateEvalDashboard();
}

function deleteContinuingEduRow(id) {
  const state = getActiveEvalState();
  if (!state.continuingEduRecords) return;
  state.continuingEduRecords = state.continuingEduRecords.filter(r => r.id !== id);
  renderEvalContinuingTab();
  updateEvalDashboard();
}

function onContinuingEduChange(id, field, val) {
  const state = getActiveEvalState();
  if (!state.continuingEduRecords) return;
  const row = state.continuingEduRecords.find(r => r.id === id);
  if (row) {
    row[field] = val;
    if (field === 'jobTitle') {
      const customEl = document.getElementById(`ce_custom_${id}`);
      if (customEl) {
        if (val === '기타') { customEl.classList.remove('hidden'); customEl.focus(); }
        else { customEl.classList.add('hidden'); }
      }
    }
    if (field === 'workerName') {
      autoFillJobFromRoster(row, val);
    }
    syncWorkerJobAcrossRecords(row.workerName, row.jobTitle, row.jobTitleCustom);
    updateEvalDashboard();
  }
}

// ----------------------------------------------------
// 탭 4: 재난상황훈련 증빙 관리 (V4 신규)
// 소방안전·화재대피, 지진·풍수해, CPR/응급처치 모의훈련
// 필수 증빙: 훈련일지, 참석명단, 현장사진 (수료증 불필요 명시)
// ----------------------------------------------------
function renderEvalDisasterTab() {
  const container = document.getElementById('ev-disaster-container');
  if (!container) return;
  const state = getActiveEvalState();
  if (!state.disasterDrillRecords) state.disasterDrillRecords = [];

  container.innerHTML = `
    <div class="p-4 bg-orange-50 border border-orange-200 rounded-xl text-xs sm:text-sm text-orange-950 leading-relaxed shadow-2xs">
      <div class="flex items-start gap-2.5">
        <span class="material-symbols-outlined text-orange-700 text-lg mt-0.5">local_fire_department</span>
        <div>
          <strong class="font-bold text-orange-900 block mb-1">재난상황훈련 및 모의훈련 증빙 지침</strong>
          <p class="text-xs text-orange-900 leading-normal">
            · <strong>필수 증빙 요건:</strong> <span class="font-bold underline">훈련계획서 + 훈련일지 + 참석자 서명부 + 현장 사진</span>을 완비해야 합니다.<br>
            · <strong>수료증 부존재 원칙:</strong> 자체 또는 소방서 합동 훈련은 수료증이 발급되는 과정이 아니므로, <span class="font-bold text-orange-800">수료증 누락으로 감점하지 않습니다.</span><br>
            · <strong>실시 주기:</strong> 입소시설(요양원/공동생활가정) 및 주야간보호는 반기 1회 이상(연 2회), 방문기관은 연 1회 이상 실시 권고를 확인합니다.
          </p>
        </div>
      </div>
    </div>

    <div class="bg-white p-5 rounded-2xl border border-gray-200 shadow-2xs">
      <div class="flex flex-col sm:flex-row sm:items-center justify-between gap-3 mb-3">
        <div>
          <h4 class="font-bold text-sm text-gray-900 flex items-center gap-2">
            <span>재난상황훈련 실시기록 및 증빙 체크리스트</span>
            <span class="px-2 py-0.5 rounded text-[11px] bg-orange-100 text-orange-800 font-bold">${state.disasterDrillRecords.length}회 훈련 등록됨</span>
          </h4>
          <p class="text-xs text-gray-500 mt-0.5">소방대피, 자연재난, 응급상황 훈련의 일지, 명단, 사진 구비 상태를 관리합니다.</p>
        </div>
        <button type="button" onclick="addDisasterDrillRow()" class="px-3.5 py-1.5 rounded-lg bg-black text-white hover:bg-gray-800 text-xs font-bold flex items-center gap-1 transition-all cursor-pointer">
          <span class="material-symbols-outlined text-[16px]">add</span>
          재난훈련 실시 행 추가
        </button>
      </div>

      <div class="overflow-x-auto border border-gray-200 rounded-xl">
        <table class="w-full text-xs text-left border-collapse min-w-[1250px]">
          <thead class="bg-gray-100 text-gray-700 font-bold border-b border-gray-200">
            <tr>
              <th class="p-2 w-12 text-center">번호</th>
              <th class="p-2 w-40">훈련명</th>
              <th class="p-2 w-24">실시일자</th>
              <th class="p-2 w-36">훈련유형</th>
              <th class="p-2 w-20">주기</th>
              <th class="p-2 w-20">대상인원</th>
              <th class="p-2 w-20">참여인원</th>
              <th class="p-2 w-20">훈련일지</th>
              <th class="p-2 w-20">참석서명부</th>
              <th class="p-2 w-20">현장사진</th>
              <th class="p-2 w-44">결과평가/소견</th>
              <th class="p-2 w-40">개선 및 보완조치</th>
              <th class="p-2 w-28">보관위치</th>
              <th class="p-2 w-24">점검결과</th>
              <th class="p-2 w-16 text-center">관리</th>
            </tr>
          </thead>
          <tbody class="divide-y divide-gray-200 bg-white">
            ${state.disasterDrillRecords.length === 0 ? '<tr><td colspan="15" class="p-6 text-center text-gray-400">등록된 재난훈련 기록이 없습니다. 상단 [행 추가] 버튼을 눌러 추가하세요.</td></tr>' : ''}
            ${state.disasterDrillRecords.map((r, idx) => `
              <tr class="hover:bg-gray-50/80">
                <td class="p-2 text-center text-gray-500 font-bold">${idx + 1}</td>
                <td class="p-2"><input type="text" value="${escapeHtml(r.drillName || '')}" onchange="onDisasterDrillChange('${r.id}', 'drillName', this.value)" class="w-full px-1.5 py-1 rounded border border-gray-300 bg-white" placeholder="예: 상반기 소방훈련"></td>
                <td class="p-2"><input type="date" value="${escapeHtml(r.drillDate || '')}" onchange="onDisasterDrillChange('${r.id}', 'drillDate', this.value)" class="w-full px-1.5 py-1 rounded border border-gray-300 bg-white"></td>
                <td class="p-2">
                  <select onchange="onDisasterDrillChange('${r.id}', 'drillType', this.value)" class="w-full px-1.5 py-1 rounded border border-gray-300 bg-white text-[11px]">
                    <option value="소방안전 및 화재대피훈련" ${r.drillType === '소방안전 및 화재대피훈련' ? 'selected' : ''}>소방안전 및 화재대피</option>
                    <option value="자연재난 (지진·풍수해) 대피훈련" ${r.drillType === '자연재난 (지진·풍수해) 대피훈련' ? 'selected' : ''}>자연재난 (지진·풍수해)</option>
                    <option value="응급상황 (질식·CPR) 모의훈련" ${r.drillType === '응급상황 (질식·CPR) 모의훈련' ? 'selected' : ''}>응급상황 (질식·CPR)</option>
                  </select>
                </td>
                <td class="p-2"><input type="text" value="${escapeHtml(r.cycle || '반기 1회')}" onchange="onDisasterDrillChange('${r.id}', 'cycle', this.value)" class="w-full px-1.5 py-1 rounded border border-gray-300 bg-white"></td>
                <td class="p-2"><input type="number" value="${r.targetCount || 0}" onchange="onDisasterDrillChange('${r.id}', 'targetCount', Number(this.value))" class="w-full px-1.5 py-1 rounded border border-gray-300 bg-white"></td>
                <td class="p-2"><input type="number" value="${r.attendedCount || 0}" onchange="onDisasterDrillChange('${r.id}', 'attendedCount', Number(this.value))" class="w-full px-1.5 py-1 rounded border border-gray-300 bg-white"></td>
                <td class="p-2">
                  <select onchange="onDisasterDrillChange('${r.id}', 'hasLog', this.value)" class="w-full px-1 py-1 rounded border border-gray-300 bg-white">
                    <option value="있음" ${r.hasLog === '있음' ? 'selected' : ''}>있음</option>
                    <option value="없음" ${r.hasLog === '없음' ? 'selected' : ''}>없음</option>
                  </select>
                </td>
                <td class="p-2">
                  <select onchange="onDisasterDrillChange('${r.id}', 'hasRoster', this.value)" class="w-full px-1 py-1 rounded border border-gray-300 bg-white">
                    <option value="있음" ${r.hasRoster === '있음' ? 'selected' : ''}>있음</option>
                    <option value="없음" ${r.hasRoster === '없음' ? 'selected' : ''}>없음</option>
                  </select>
                </td>
                <td class="p-2">
                  <select onchange="onDisasterDrillChange('${r.id}', 'hasPhotos', this.value)" class="w-full px-1 py-1 rounded border border-gray-300 bg-white">
                    <option value="있음" ${r.hasPhotos === '있음' ? 'selected' : ''}>있음</option>
                    <option value="없음" ${r.hasPhotos === '없음' ? 'selected' : ''}>없음</option>
                  </select>
                </td>
                <td class="p-2"><input type="text" value="${escapeHtml(r.resultEval || '')}" onchange="onDisasterDrillChange('${r.id}', 'resultEval', this.value)" class="w-full px-1.5 py-1 rounded border border-gray-300 bg-white" placeholder="평가내용"></td>
                <td class="p-2"><input type="text" value="${escapeHtml(r.improvement || '')}" onchange="onDisasterDrillChange('${r.id}', 'improvement', this.value)" class="w-full px-1.5 py-1 rounded border border-gray-300 bg-white" placeholder="보완사항"></td>
                <td class="p-2"><input type="text" value="${escapeHtml(r.storagePath || '')}" onchange="onDisasterDrillChange('${r.id}', 'storagePath', this.value)" class="w-full px-1.5 py-1 rounded border border-gray-300 bg-white" placeholder="철철위치"></td>
                <td class="p-2">
                  <select onchange="onDisasterDrillChange('${r.id}', 'status', this.value)" class="w-full px-1.5 py-1 rounded border font-bold ${r.status === '적합' ? 'border-emerald-400 bg-emerald-50 text-emerald-800' : 'border-amber-400 bg-amber-50 text-amber-800'}">
                    <option value="미점검" ${r.status === '미점검' ? 'selected' : ''}>미점검</option>
                    <option value="적합" ${r.status === '적합' ? 'selected' : ''}>적합</option>
                    <option value="보완필요" ${r.status === '보완필요' ? 'selected' : ''}>보완필요</option>
                  </select>
                </td>
                <td class="p-2 text-center">
                  <button type="button" onclick="deleteDisasterDrillRow('${r.id}')" class="text-rose-600 hover:text-rose-800 p-1 rounded cursor-pointer" title="삭제">
                    <span class="material-symbols-outlined text-[16px]">delete</span>
                  </button>
                </td>
              </tr>
            `).join('')}
          </tbody>
        </table>
      </div>
    </div>
  `;
}

function addDisasterDrillRow() {
  const state = getActiveEvalState();
  if (!state.disasterDrillRecords) state.disasterDrillRecords = [];
  state.disasterDrillRecords.push({
    id: 'dd_' + Date.now(),
    drillName: '',
    drillDate: getTodayStr(),
    drillType: '소방안전 및 화재대피훈련',
    cycle: '반기 1회',
    targetCount: 10,
    attendedCount: 10,
    hasLog: '있음',
    hasRoster: '있음',
    hasPhotos: '있음',
    resultEval: '',
    improvement: '',
    storagePath: '',
    status: '미점검'
  });
  renderEvalDisasterTab();
  updateEvalDashboard();
}

function deleteDisasterDrillRow(id) {
  const state = getActiveEvalState();
  if (!state.disasterDrillRecords) return;
  state.disasterDrillRecords = state.disasterDrillRecords.filter(r => r.id !== id);
  renderEvalDisasterTab();
  updateEvalDashboard();
}

function onDisasterDrillChange(id, field, val) {
  const state = getActiveEvalState();
  if (!state.disasterDrillRecords) return;
  const row = state.disasterDrillRecords.find(r => r.id === id);
  if (row) {
    row[field] = val;
    updateEvalDashboard();
  }
}

// ----------------------------------------------------
// 탭 5: 종사자 건강검진 증빙 관리 (V4 신규)
// 채용 시 건강검진 및 연 1회 일반검진, 입사보고일 vs 검진일 비교
// ----------------------------------------------------
function renderEvalHealthTab() {
  const container = document.getElementById('ev-health-container');
  if (!container) return;
  const state = getActiveEvalState();
  if (!state.healthCheckRecords) state.healthCheckRecords = [];

  container.innerHTML = `
    <div class="p-4 bg-teal-50 border border-teal-200 rounded-xl text-xs sm:text-sm text-teal-950 leading-relaxed shadow-2xs">
      <div class="flex items-start gap-2.5">
        <span class="material-symbols-outlined text-teal-700 text-lg mt-0.5">health_and_safety</span>
        <div>
          <strong class="font-bold text-teal-900 block mb-1">종사자 건강검진 증빙 관리 지침</strong>
          <p class="text-xs text-teal-900 leading-normal">
            · <strong>검진 요건:</strong> 노인복지법 시행규칙 제29조에 따라 전 종사자는 채용 시 건강검진 및 연 1회 이상 정기 건강검진을 받아야 합니다.<br>
            · <strong>날짜 비교 규칙:</strong> <span class="font-bold underline">검진일자(D)가 입사보고일자(F) 이전 또는 당일</span>이어야 정상으로 관리됩니다.<br>
            · <strong>참고용 비교 안내:</strong> 본 날짜 비교는 기관 자체 점검용 참고 지표이며, 법적 적합성을 자동으로 확정하지 않습니다.
          </p>
        </div>
      </div>
    </div>

    <div class="bg-white p-5 rounded-2xl border border-gray-200 shadow-2xs">
      <div class="flex flex-col sm:flex-row sm:items-center justify-between gap-3 mb-3">
        <div>
          <h4 class="font-bold text-sm text-gray-900 flex items-center gap-2">
            <span>종사자 건강검진 실시현황 및 확인증 관리부</span>
            <span class="px-2 py-0.5 rounded text-[11px] bg-teal-100 text-teal-800 font-bold">${state.healthCheckRecords.length}명 등록됨</span>
          </h4>
          <p class="text-xs text-gray-500 mt-0.5">검진일자와 입사보고일자를 비교하여 채용 전 검진 완료 여부를 점검합니다.</p>
        </div>
        <button type="button" onclick="addHealthCheckRow()" class="px-3.5 py-1.5 rounded-lg bg-black text-white hover:bg-gray-800 text-xs font-bold flex items-center gap-1 transition-all cursor-pointer">
          <span class="material-symbols-outlined text-[16px]">add</span>
          건강검진 행 추가
        </button>
      </div>

      <div class="overflow-x-auto border border-gray-200 rounded-xl">
        <table class="w-full text-xs text-left border-collapse min-w-[1100px]">
          <thead class="bg-gray-100 text-gray-700 font-bold border-b border-gray-200">
            <tr>
              <th class="p-2 w-12 text-center">번호</th>
              <th class="p-2 w-28">종사자명</th>
              <th class="p-2 w-28 text-rose-700 font-bold"><span class="text-rose-600 mr-0.5">*</span>직종 (필수)</th>
              <th class="p-2 w-36">검진병원명</th>
              <th class="p-2 w-28">검진일자</th>
              <th class="p-2 w-28">확인증 발급일</th>
              <th class="p-2 w-28">입사보고일자</th>
              <th class="p-2 w-24">확인증 첨부</th>
              <th class="p-2 w-36">날짜비교 (참고)</th>
              <th class="p-2 w-24">점검상태</th>
              <th class="p-2 w-32">비고</th>
              <th class="p-2 w-16 text-center">관리</th>
            </tr>
          </thead>
          <tbody class="divide-y divide-gray-200 bg-white">
            ${state.healthCheckRecords.length === 0 ? '<tr><td colspan="12" class="p-6 text-center text-gray-400">등록된 건강검진 기록이 없습니다. 상단 [행 추가] 버튼을 눌러 추가하세요.</td></tr>' : ''}
            ${state.healthCheckRecords.map((r, idx) => {
              let compText = '날짜 미입력';
              let compCls = 'text-gray-400';
              if (r.checkDate && r.reportDate) {
                if (r.checkDate <= r.reportDate) {
                  compText = '입사보고일 이전·당일 (정상)';
                  compCls = 'text-emerald-700 font-bold';
                } else {
                  compText = '입사보고일 이후 (지연주의)';
                  compCls = 'text-amber-700 font-bold';
                }
              }
              return `
                <tr class="hover:bg-gray-50/80">
                  <td class="p-2 text-center text-gray-500 font-bold">${idx + 1}</td>
                  <td class="p-2"><input type="text" list="eval-common-workers-list" value="${escapeHtml(r.workerName || '')}" onchange="onHealthCheckChange('${r.id}', 'workerName', this.value)" class="w-full px-1.5 py-1 rounded border border-gray-300 bg-white" placeholder="이름"></td>
                  <td class="p-2">${renderJobTitleCellHtml(r.id, "hc", r.jobTitle, r.jobTitleCustom, "onHealthCheckChange")}</td>
                  <td class="p-2"><input type="text" value="${escapeHtml(r.hospitalName || '')}" onchange="onHealthCheckChange('${r.id}', 'hospitalName', this.value)" class="w-full px-1.5 py-1 rounded border border-gray-300 bg-white" placeholder="병원명"></td>
                  <td class="p-2"><input type="date" value="${escapeHtml(r.checkDate || '')}" onchange="onHealthCheckChange('${r.id}', 'checkDate', this.value)" class="w-full px-1.5 py-1 rounded border border-gray-300 bg-white"></td>
                  <td class="p-2"><input type="date" value="${escapeHtml(r.certIssueDate || '')}" onchange="onHealthCheckChange('${r.id}', 'certIssueDate', this.value)" class="w-full px-1.5 py-1 rounded border border-gray-300 bg-white"></td>
                  <td class="p-2"><input type="date" value="${escapeHtml(r.reportDate || '')}" onchange="onHealthCheckChange('${r.id}', 'reportDate', this.value)" class="w-full px-1.5 py-1 rounded border border-gray-300 bg-white"></td>
                  <td class="p-2">
                    <select onchange="onHealthCheckChange('${r.id}', 'hasCert', this.value)" class="w-full px-1 py-1 rounded border border-gray-300 bg-white">
                      <option value="있음" ${r.hasCert === '있음' ? 'selected' : ''}>있음</option>
                      <option value="없음" ${r.hasCert === '없음' ? 'selected' : ''}>없음</option>
                    </select>
                  </td>
                  <td class="p-2 ${compCls}">${compText}</td>
                  <td class="p-2">
                    <select onchange="onHealthCheckChange('${r.id}', 'status', this.value)" class="w-full px-1.5 py-1 rounded border font-bold ${r.status === '확인완료' ? 'border-emerald-400 bg-emerald-50 text-emerald-800' : 'border-gray-300 bg-white text-gray-700'}">
                      <option value="미확인" ${r.status === '미확인' ? 'selected' : ''}>미확인</option>
                      <option value="확인완료" ${r.status === '확인완료' ? 'selected' : ''}>확인완료</option>
                      <option value="보완필요" ${r.status === '보완필요' ? 'selected' : ''}>보완필요</option>
                    </select>
                  </td>
                  <td class="p-2"><input type="text" value="${escapeHtml(r.note || '')}" onchange="onHealthCheckChange('${r.id}', 'note', this.value)" class="w-full px-1.5 py-1 rounded border border-gray-300 bg-white" placeholder="특이사항"></td>
                  <td class="p-2 text-center">
                    <button type="button" onclick="deleteHealthCheckRow('${r.id}')" class="text-rose-600 hover:text-rose-800 p-1 rounded cursor-pointer" title="삭제">
                      <span class="material-symbols-outlined text-[16px]">delete</span>
                    </button>
                  </td>
                </tr>
              `;
            }).join('')}
          </tbody>
        </table>
      </div>
    </div>

    <datalist id="eval-common-workers-list">${getCommonStaffNames().map(n => `<option value="${escapeHtml(n)}">`).join("")}</datalist>  `;
}

function addHealthCheckRow() {
  const state = getActiveEvalState();
  if (!state.healthCheckRecords) state.healthCheckRecords = [];
  state.healthCheckRecords.push({
    id: 'hc_' + Date.now(),
    workerName: '',
    hospitalName: '',
    checkDate: '',
    certIssueDate: '',
    reportDate: '',
    hasCert: '없음',
    dateCompare: '날짜 미입력',
    status: '미확인',
    note: ''
  });
  renderEvalHealthTab();
  updateEvalDashboard();
}

function deleteHealthCheckRow(id) {
  const state = getActiveEvalState();
  if (!state.healthCheckRecords) return;
  state.healthCheckRecords = state.healthCheckRecords.filter(r => r.id !== id);
  renderEvalHealthTab();
  updateEvalDashboard();
}

function onHealthCheckChange(id, field, val) {
  const state = getActiveEvalState();
  if (!state.healthCheckRecords) return;
  const row = state.healthCheckRecords.find(r => r.id === id);
  if (row) {
    row[field] = val;
    if (field === 'jobTitle') {
      const customEl = document.getElementById(`hc_custom_${id}`);
      if (customEl) {
        if (val === '기타') { customEl.classList.remove('hidden'); customEl.focus(); }
        else { customEl.classList.add('hidden'); }
      }
    }
    if (field === 'workerName') {
      autoFillJobFromRoster(row, val);
    }
    syncWorkerJobAcrossRecords(row.workerName, row.jobTitle, row.jobTitleCustom);
    updateEvalDashboard();
  }
}

// ----------------------------------------------------
// 탭 3: 종사자 면담 Q&A 숙지 점검 (기본값 '미점검' 0점, 부족 40점, 보통 70점, 충분 100점)
// ----------------------------------------------------
function renderEvalInterviewTab() {
  const container = document.getElementById('ev-interview-container');
  if (!container) return;
  const data = window.PLAYON_EVAL_DATA;
  if (!data) return;
  const commonQ = (data.COMMON_INTERVIEW && data.COMMON_INTERVIEW['종사자']) || [];
  const extraQ = (data.INSTITUTION_EXTRA_INTERVIEW && data.INSTITUTION_EXTRA_INTERVIEW[currentEvalInstType]) || [];
  const allQ = [...commonQ, ...extraQ];
  const state = getActiveEvalState();

  container.innerHTML = `
    <div class="mb-3 p-3 bg-purple-50 border border-purple-200 rounded-lg text-xs text-purple-900 leading-relaxed">
      <strong>🗣️ 현장 실사 종사자·수급자 면담 점검 (15% 가중치):</strong> 공단 평가관 면담에 대비하여 종사자 및 보호자가 숙지해야 할 핵심 질문과 모범 답변을 점검합니다.<br>
      · 기본 상태는 <strong>[미점검(0점)]</strong>이며, 실제 모의면담 실시 후 숙지상태를 평가합니다.<br>
      · <strong>부족</strong>: 40점 | <strong>보통</strong>: 70점 | <strong>충분</strong>: 100점 (미점검 시 0점 적용으로 과대평가 원천 방지)
    </div>
    <div class="space-y-3">
      ${allQ.map((item, idx) => {
        let info = state.interviewStatus[idx];
        if (typeof info !== 'object' || info === null) {
          const isLegacyTrue = info === true;
          info = {
            practiced: isLegacyTrue,
            level: isLegacyTrue ? '충분' : '미점검'
          };
          state.interviewStatus[idx] = info;
        }
        const practiced = info.practiced === true;
        const level = info.level || '미점검';
        const isCommon = idx < commonQ.length;
        const isInspected = level !== '미점검';

        return `
          <div class="p-3.5 rounded-xl border ${isInspected ? (level === '부족' ? 'border-amber-300 bg-amber-50/20' : 'border-emerald-300 bg-emerald-50/20') : 'border-gray-200 bg-white'} shadow-2xs">
            <div class="flex flex-col sm:flex-row sm:items-center justify-between gap-2 mb-2">
              <div>
                <span class="text-[10px] px-2 py-0.5 rounded font-bold ${isCommon ? 'bg-gray-100 text-gray-700' : 'bg-purple-100 text-purple-700'} mr-1.5">
                  ${isCommon ? '종사자 공통' : currentEvalInstType + ' 특화'}
                </span>
                <span class="text-xs sm:text-sm font-extrabold text-gray-900">Q${idx + 1}. ${escapeHtml(item.q)}</span>
              </div>
              <div class="flex items-center gap-3 shrink-0">
                <label class="flex items-center gap-1 cursor-pointer text-xs font-bold text-gray-700 bg-gray-50 px-2 py-1 rounded border border-gray-200">
                  <input type="checkbox" ${practiced ? 'checked' : ''} onchange="onEvalInterviewFieldChange(${idx}, 'practiced', this.checked)" class="w-3.5 h-3.5 text-emerald-600 rounded">
                  <span>연습완료</span>
                </label>
                <div class="flex items-center gap-1">
                  <span class="text-[11px] font-bold text-gray-500">숙지상태:</span>
                  <select onchange="onEvalInterviewFieldChange(${idx}, 'level', this.value)" class="text-xs px-2.5 py-1 rounded-lg border border-gray-300 bg-white font-bold text-gray-900 focus:border-black">
                    <option value="미점검" ${level === '미점검' ? 'selected' : ''}>미점검 (0점)</option>
                    <option value="부족" ${level === '부족' ? 'selected' : ''}>부족 (40점)</option>
                    <option value="보통" ${level === '보통' ? 'selected' : ''}>보통 (70점)</option>
                    <option value="충분" ${level === '충분' ? 'selected' : ''}>충분 (100점)</option>
                  </select>
                </div>
              </div>
            </div>
            <div class="bg-gray-50 p-3 rounded-lg text-xs text-gray-800 border border-gray-100 leading-relaxed">
              <strong class="text-gray-900 block mb-0.5">💬 모범 답변 가이드:</strong>
              <p>${escapeHtml(item.a)}</p>
            </div>
          </div>
        `;
      }).join('')}
    </div>
  `;
}

function onEvalInterviewFieldChange(idx, field, val) {
  const state = getActiveEvalState();
  if (typeof state.interviewStatus[idx] !== 'object' || state.interviewStatus[idx] === null) {
    state.interviewStatus[idx] = { practiced: false, level: '미점검' };
  }
  state.interviewStatus[idx][field] = val;
  if (field === 'level') {
    renderEvalInterviewTab();
  }
  updateEvalDashboard();
}

// ----------------------------------------------------
// 취약지표 및 개선 가이드 렌더링
// ----------------------------------------------------
function renderEvalWeakItems(items) {
  const container = document.getElementById('ev-weak-items-list');
  if (!container) return;
  const state = getActiveEvalState();

  const weak = items.filter(it => {
    const p = (it.priority || it.no);
    const st = state.evalStatus[p];
    return st === '주의' || st === '미흡';
  });

  const uninspected = items.filter(it => {
    const p = (it.priority || it.no);
    const st = state.evalStatus[p] || '미점검';
    return st === '미점검';
  });

  let html = '';

  if (uninspected.length > 0) {
    html += `
      <div class="p-3 rounded-lg bg-amber-50 border border-amber-200 text-xs text-amber-900 mb-3 flex items-center justify-between">
        <span><strong>⏳ 미점검 지표 안내:</strong> 아직 판정되지 않은 지표가 <strong>${uninspected.length}건</strong> 있습니다. 전수 점검을 완료해야 최종 등급이 확정됩니다.</span>
      </div>
    `;
  }

  if (weak.length === 0) {
    if (uninspected.length === 0) {
      html += '<p class="text-xs text-emerald-700 font-bold py-2">🎉 모든 지표가 적합으로 판정되었습니다. 감점 위험이 없는 우수한 평가 준비 상태입니다.</p>';
    } else {
      html += '<p class="text-xs text-gray-500 py-2">현재 점검 완료된 항목 중 주의/미흡으로 판정된 취약 지표가 없습니다.</p>';
    }
    container.innerHTML = html;
    return;
  }

  html += weak.map(it => {
    const p = (it.priority || it.no);
    const st = state.evalStatus[p];
    const isPoor = st === '미흡';
    const cardCls = isPoor ? 'bg-rose-50 border-rose-200 text-rose-950' : 'bg-amber-50 border-amber-200 text-amber-950';
    const badgeCls = isPoor ? 'bg-rose-100 text-rose-800' : 'bg-amber-100 text-amber-800';

    return `
      <div class="p-3 rounded-lg ${cardCls} border text-xs mb-2">
        <div class="flex items-center justify-between font-bold mb-1">
          <span>[지표 ${p}] ${escapeHtml(it.name)} <span class="px-1.5 py-0.5 rounded text-[10px] ${badgeCls}">${st}</span></span>
          <span class="${isPoor ? 'text-rose-700' : 'text-amber-700'}">배점 ${(it.score || 5)}점</span>
        </div>
        <p class="text-gray-700 mt-1"><strong>⚠️ 예상지적:</strong> ${escapeHtml(it.risk || '평가 감점 위험')}</p>
        <p class="text-gray-800 mt-1"><strong>💡 개선조치:</strong> ${escapeHtml(it.improvement || '')}</p>
      </div>
    `;
  }).join('');

  container.innerHTML = html;
}

// ----------------------------------------------------
// A4 인쇄 미리보기 (2칸 결재란, 항목별 점수 포함)
// ----------------------------------------------------
function printEvalDocument() {
  saveInputsToActiveState();
  const state = getActiveEvalState();
  const instName = state.instName || '기관명 미기재';
  const writer = state.writer || '시설장';
  const checkDate = state.checkDate || getTodayStr();

  const totalScoreText = (document.getElementById('ev-total-score') || {}).textContent || '0점';
  const gradeText = (document.getElementById('ev-grade-badge') || {}).textContent || '-';

  const data = window.PLAYON_EVAL_DATA;
  const items = data.EVAL_ITEMS[currentEvalInstType] || [];

  const itemRows = items.map(it => {
    const p = (it.priority || it.no);
    const st = state.evalStatus[p] || '미점검';
    const w = (it.score || 5);
    let earned = 0;
    let color = '#6b7280';
    if (st === '적합') { earned = w; color = '#047857'; }
    else if (st === '주의') { earned = (w * 0.6).toFixed(1); color = '#b45309'; }
    else if (st === '미흡') { earned = 0; color = '#b91c1c'; }
    else if (st === '해당없음') { earned = '-'; color = '#64748b'; }

    return `
      <tr>
        <td style="border:1px solid #000; padding:6px; text-align:center;">${p}</td>
        <td style="border:1px solid #000; padding:6px;">
          <strong>${escapeHtml(it.name)}</strong>
          <span style="display:block; font-size:10px; color:#1e40af;">${escapeHtml(it.officialRef || '')}</span>
        </td>
        <td style="border:1px solid #000; padding:6px; text-align:center;">${w}점</td>
        <td style="border:1px solid #000; padding:6px; text-align:center; font-weight:bold; color:${color};">${st}</td>
        <td style="border:1px solid #000; padding:6px; text-align:center; font-weight:bold;">${earned}${st !== '해당없음' && st !== '미점검' ? '점' : ''}</td>
        <td style="border:1px solid #000; padding:6px; font-size:11px;">${escapeHtml((it.docs || []).join(', '))}</td>
        <td style="border:1px solid #000; padding:6px; font-size:11px;">${escapeHtml(state.memoStatus[p] || '')}</td>
      </tr>
    `;
  }).join('');

  const win = window.open('', '_blank');
  win.document.write(`
    <!DOCTYPE html>
    <html lang="ko">
    <head>
      <meta charset="UTF-8">
      <title>공단평가 자가진단표 - ${escapeHtml(instName)}</title>
      <style>
        @page { size: A4 landscape; margin: 12mm; }
        body { font-family: 'Malgun Gothic', 'Apple SD Gothic Neo', sans-serif; font-size: 11px; color: #000; line-height: 1.4; }
        table { width: 100%; border-collapse: collapse; margin-top: 8px; }
        th, td { border: 1px solid #000; padding: 6px; }
        th { background-color: #f3f4f6; text-align: center; font-weight: bold; }
        .approval { width: 144px; float: right; margin-bottom: 8px; text-align: center; }
        .header-box { overflow: hidden; margin-bottom: 10px; border-bottom: 2px solid #000; padding-bottom: 8px; }
        .title { float: left; font-size: 18px; font-weight: 900; margin-top: 6px; }
      </style>
    </head>
    <body>
      <div class="header-box">
        <div class="title">공단평가 자가진단서 (${escapeHtml(currentEvalInstType)})</div>
        <table class="approval">
          <tr><th style="width:50%">담당자</th><th style="width:50%">시설장</th></tr>
          <tr style="height:42px"><td>서명/인</td><td>서명/인</td></tr>
        </table>
      </div>

      <table style="margin-bottom:10px;">
        <tr>
          <th>기관명</th><td>${escapeHtml(instName)}</td>
          <th>기관유형</th><td>${escapeHtml(currentEvalInstType)}</td>
          <th>점검일자</th><td>${escapeHtml(checkDate)}</td>
          <th>작성자</th><td>${escapeHtml(writer)}</td>
        </tr>
        <tr>
          <th>자체 종합점수</th><td style="font-weight:bold;">${escapeHtml(totalScoreText)}</td>
          <th>모의 평가등급</th><td style="font-weight:bold;">${escapeHtml(gradeText)}</td>
          <th>산출 기준</th><td colspan="3">평가지표 65% + 법정의무교육 20% + 직원면담 15% (PLAY온 자체 산식)</td>
        </tr>
      </table>

      <h4 style="margin:12px 0 6px 0; font-size:12px; font-weight:bold;">1. 평가지표 실사 점검 내역</h4>
      <table>
        <thead>
          <tr>
            <th style="width:6%">순위</th>
            <th style="width:26%">평가항목명</th>
            <th style="width:8%">배점</th>
            <th style="width:10%">판정</th>
            <th style="width:10%">획득점수</th>
            <th style="width:22%">준비서류</th>
            <th style="width:18%">판단근거/메모</th>
          </tr>
        </thead>
        <tbody>
          ${itemRows}
        </tbody>
      </table>

      <p style="margin-top:16px; font-size:10px; color:#555; text-align:center; line-height:1.4;">
        ※ 본 자가진단서는 국민건강보험공단 노인장기요양기관 평가 매뉴얼을 준용하여 내부 점검용으로 작성된 문서입니다.<br>
        표기된 종합점수는 PLAY온 자체 가중치(65:20:15) 산출 결과이며, 공단 공식 최종 등급과 구별됩니다.
      </p>
      <script>
        window.onload = function() { window.print(); };
      <\/script>
    </body>
    </html>
  `);
  win.document.close();
}

// ----------------------------------------------------
// 엑셀 4개 시트 생성 및 다운로드 (SheetJS 기반)
// - 시트 1: 평가자가진단서 (항목별 획득점수, 준비서류, 점검사항, 개선조치, 메모 포함)
// - 시트 2: 법정의무교육 (수료일, 증빙확인, 비고, 교육점수)
// - 시트 3: 면담QA (대상, 질문, 모범답안, 연습완료, 숙지상태, 면담점수)
// - 시트 4: 기관점검현황 (진행률, 평가점수, 교육점수, 면담점수, 종합점수, 모의등급)
// ----------------------------------------------------
function buildEvalExcelWorkbook() {
  saveInputsToActiveState();
  const state = getActiveEvalState();
  const instName = state.instName || '기관명';
  const writer = state.writer || '시설장';
  const checkDate = state.checkDate || getTodayStr();
  const totalScoreText = (document.getElementById('ev-total-score') || {}).textContent || '0점';
  const gradeText = (document.getElementById('ev-grade-badge') || {}).textContent || '-';

  const data = window.PLAYON_EVAL_DATA;
  const items = data.EVAL_ITEMS[currentEvalInstType] || [];
  const curYear = new Date().getFullYear();
  const wb = XLSX.utils.book_new();

  // Sheet 1: 평가자가진단서
  const ws1_data = [
    ["공단평가 자체 자가진단서 (PLAY온 모의점검)"],
    ["기관명", instName, "기관유형", currentEvalInstType, "점검일자", checkDate, "작성자", writer, "담당자 서명", "", "시설장 서명", ""],
    ["종합 진단점수", totalScoreText, "모의 등급", gradeText, "산출기준", "평가지표 65% + 법정교육 20% + 직원면담 15% (PLAY온 자체 산식)"],
    [],
    ["우선순위", "영역", "평가항목", "배점", "상태", "항목별획득점수", "증빙확인", "준비서류", "점검사항", "부족항목(지적위험)", "개선조치", "판단근거/메모", "연결생성기"]
  ];

  items.forEach(it => {
    const p = (it.priority || it.no);
    const st = state.evalStatus[p] || '미점검';
    const w = (it.score || 5);
    let earned = 0;
    if (st === '적합') earned = w;
    else if (st === '주의') earned = Number((w * 0.6).toFixed(1));
    else if (st === '미흡') earned = 0;
    else if (st === '해당없음') earned = '해당없음(제외)';
    else earned = 0;

    const evidenceOk = state.evidenceStatus[p] ? '예' : '아니오';
    const memo = state.memoStatus[p] || '';

    ws1_data.push([
      p,
      it.area || '공통',
      it.name,
      w,
      st,
      earned,
      evidenceOk,
      (it.docs || []).join(', '),
      (it.checks || []).join(' / '),
      st === '적합' ? '' : (it.risk || ''),
      st === '적합' ? '현재 상태 유지' : (it.improvement || ''),
      memo,
      it.generator || ''
    ]);
  });

  const ws1 = XLSX.utils.aoa_to_sheet(ws1_data);
  XLSX.utils.book_append_sheet(wb, ws1, "평가자가진단서");

  // Sheet 2: 법정의무교육
  const legalItems = [...(data.LEGAL_EDU_COMMON || []), ...(data.LEGAL_EDU_EXTRA[currentEvalInstType] || [])];
  const ws2_data = [
    ["법정의무교육 및 필수교육 이수 점검표"],
    ["기관명", instName, "점검일자", checkDate, "작성자", writer, "담당자 서명", "", "시설장 서명", ""],
    [],
    ["연번", "교육명", "구분", "점검상태", "수료일", "해당연도이수", "증빙확인", "비고", "교육점수"]
  ];

  legalItems.forEach((ed, idx) => {
    const info = state.legalStatus[ed] || {};
    const st = info.status || (info.completed === true ? '이수' : '미점검');
    const certDate = info.cert_date || '';
    const inYear = st === '이수' && certDate.startsWith(String(curYear));
    const evidence = info.evidence === true;
    const note = info.note || '';
    let score = 0;
    if (st === '이수') {
      if (inYear && evidence) score = 100;
      else score = 60;
    } else {
      score = 0; // 미점검, 미이수: 0점
    }

    ws2_data.push([
      idx + 1,
      ed,
      (data.LEGAL_EDU_COMMON || []).includes(ed) ? "공통의무" : "기관특화",
      st,
      certDate,
      inYear ? "예" : "아니오",
      evidence ? "예" : "아니오",
      note,
      score
    ]);
  });

  const ws2 = XLSX.utils.aoa_to_sheet(ws2_data);
  XLSX.utils.book_append_sheet(wb, ws2, "법정의무교육");

  // Sheet 3: 면담QA
  const commonQ = (data.COMMON_INTERVIEW && data.COMMON_INTERVIEW['종사자']) || [];
  const extraQ = (data.INSTITUTION_EXTRA_INTERVIEW && data.INSTITUTION_EXTRA_INTERVIEW[currentEvalInstType]) || [];
  const allQ = [...commonQ, ...extraQ];
  const ws3_data = [
    ["종사자 및 수급자 면담 Q&A 점검표"],
    ["기관명", instName, "점검일자", checkDate, "작성자", writer, "담당자 서명", "", "시설장 서명", ""],
    [],
    ["연번", "대상", "질문", "모범답안", "연습완료", "숙지상태", "면담점수"]
  ];

  allQ.forEach((item, idx) => {
    const info = state.interviewStatus[idx] || {};
    const practiced = info.practiced === true;
    const level = info.level || '미점검';
    const isCommon = idx < commonQ.length;
    let score = 0;
    if (level === '충분') score = 100;
    else if (level === '보통') score = 70;
    else if (level === '부족') score = 40;
    else score = 0; // 미점검은 0점 (과대평가 차단)

    ws3_data.push([
      idx + 1,
      isCommon ? "종사자 공통" : currentEvalInstType + " 특화",
      item.q,
      item.a,
      practiced ? "예" : "아니오",
      level,
      score
    ]);
  });

  const ws3 = XLSX.utils.aoa_to_sheet(ws3_data);
  XLSX.utils.book_append_sheet(wb, ws3, "면담QA");

  // Sheet 4: 기관점검현황
  const ws4_data = [
    ["기관 자체평가 관리 및 점검 이력 현황"],
    ["기관명", instName, "최근점검일", checkDate, "작성자", writer, "담당자 서명", "", "시설장 서명", ""],
    [],
    ["연번", "점검일자", "기관명", "기관유형", "진행률", "평가점수(65%)", "교육점수(20%)", "면담점수(15%)", "종합점수", "모의등급", "담당자", "취약항목수"]
  ];

  const savedRecords = getEvalSavedRecords();
  savedRecords.forEach((r, idx) => {
    ws4_data.push([
      idx + 1,
      r.checkDate,
      r.instName,
      r.instType,
      (r.completionRate || 0) + '%',
      (r.evalPartScore || 0) + '점',
      (r.eduPartScore || 0) + '점',
      (r.intPartScore || 0) + '점',
      r.totalScore + '점',
      r.grade,
      r.writer,
      r.weakCount || 0
    ]);
  });

  if (savedRecords.length === 0) {
    const evText = (document.getElementById('ev-score-part-eval') || {}).textContent || '0';
    const eduText = (document.getElementById('ev-score-part-edu') || {}).textContent || '0';
    const intText = (document.getElementById('ev-score-part-int') || {}).textContent || '0';
    const compText = (document.getElementById('ev-completion-rate') || {}).textContent || '0%';
    ws4_data.push([
      1,
      checkDate,
      instName,
      currentEvalInstType,
      compText,
      evText,
      eduText,
      intText,
      totalScoreText,
      gradeText,
      writer,
      0
    ]);
  }

  const ws4 = XLSX.utils.aoa_to_sheet(ws4_data);
  XLSX.utils.book_append_sheet(wb, ws4, "기관점검현황");

  // V4 신규 Sheet 5: 의무교육_종사자별
  const ws5_data = [
    ["종사자별 법정의무교육 이수 및 증빙 체크리스트"],
    ["기관명", instName, "기관유형", currentEvalInstType, "점검일자", checkDate],
    [],
    ["번호", "종사자명", "직종", "교육과정명", "교육기관", "교육방법", "수료일자", "수료증여부", "교육일지", "참석서명부", "교육자료", "증빙보관위치", "점검결과", "미비사항", "보완기한"]
  ];
  (state.workerEduRecords || []).forEach((r, idx) => {
    ws5_data.push([
      idx + 1,
      r.workerName || '',
      getEffectiveJobTitle(r),
      r.courseName || '',
      r.eduOrg || '',
      r.eduMethod || '',
      r.certDate || '',
      r.hasCert || '',
      r.hasLog || '',
      r.hasSign || '',
      r.hasMaterial || '',
      r.proofPath || '',
      r.status || '',
      r.deficiency || '',
      r.deadline || ''
    ]);
  });
  const ws5 = XLSX.utils.aoa_to_sheet(ws5_data);
  XLSX.utils.book_append_sheet(wb, ws5, "의무교육_종사자별");

  // V4 신규 Sheet 6: 보수교육_종사자별
  const ws6_data = [
    ["종사자 직종별 보수교육 및 면제 관리 대장"],
    ["기관명", instName, "기관유형", currentEvalInstType, "점검일자", checkDate],
    [],
    ["번호", "종사자명", "직종", "자격취득일", "대상연도", "최근수료일", "교육시간", "교육기관", "수료증", "면제여부", "면제사유", "면제증빙", "다음대상연도", "점검상태"]
  ];
  (state.continuingEduRecords || []).forEach((r, idx) => {
    ws6_data.push([
      idx + 1,
      r.workerName || '',
      getEffectiveJobTitle(r),
      r.certDate || '',
      r.targetYear || '',
      r.recentDate || '',
      r.eduHours || '',
      r.eduOrg || '',
      r.hasCert || '',
      r.isExempt || '',
      r.exemptReason || '',
      r.exemptProof || '',
      r.nextYear || '',
      r.status || ''
    ]);
  });
  const ws6 = XLSX.utils.aoa_to_sheet(ws6_data);
  XLSX.utils.book_append_sheet(wb, ws6, "보수교육_종사자별");

  // V4 신규 Sheet 7: 재난훈련_증빙
  const ws7_data = [
    ["재난상황훈련 실시기록 및 다중 증빙 관리 대장"],
    ["기관명", instName, "기관유형", currentEvalInstType, "점검일자", checkDate, "수료증규정", "자체훈련 수료증 불필요(감점금지)"],
    [],
    ["번호", "훈련명", "실시일자", "훈련유형", "주기", "대상인원", "참여인원", "훈련일지", "참석서명부", "현장사진", "결과평가", "개선보완조치", "보관위치", "점검결과"]
  ];
  (state.disasterDrillRecords || []).forEach((r, idx) => {
    ws7_data.push([
      idx + 1,
      r.drillName || '',
      r.drillDate || '',
      r.drillType || '',
      r.cycle || '',
      r.targetCount || 0,
      r.attendedCount || 0,
      r.hasLog || '',
      r.hasRoster || '',
      r.hasPhotos || '',
      r.resultEval || '',
      r.improvement || '',
      r.storagePath || '',
      r.status || ''
    ]);
  });
  const ws7 = XLSX.utils.aoa_to_sheet(ws7_data);
  XLSX.utils.book_append_sheet(wb, ws7, "재난훈련_증빙");

  // V4 신규 Sheet 8: 건강검진_종사자별
  const ws8_data = [
    ["종사자 건강검진 실시현황 및 확인증 관리 대장"],
    ["기관명", instName, "기관유형", currentEvalInstType, "점검일자", checkDate, "비교안내", "입사보고일 vs 검진일 비교는 참고용이며 법적 적합성을 자동 확정하지 않습니다."],
    [],
    ["번호", "종사자명", "직종", "검진병원명", "검진일자", "확인증발급일", "입사보고일자", "확인증첨부", "날짜비교(참고)", "점검상태", "비고"]
  ];
  (state.healthCheckRecords || []).forEach((r, idx) => {
    let compText = '날짜 미입력';
    if (r.checkDate && r.reportDate) {
      compText = r.checkDate <= r.reportDate ? '입사보고일 이전·당일(정상)' : '입사보고일 이후(지연주의)';
    }
    ws8_data.push([
      idx + 1,
      r.workerName || '',
      getEffectiveJobTitle(r),
      r.hospitalName || '',
      r.checkDate || '',
      r.certIssueDate || '',
      r.reportDate || '',
      r.hasCert || '',
      compText,
      r.status || '',
      r.note || ''
    ]);
  });
  const ws8 = XLSX.utils.aoa_to_sheet(ws8_data);
  XLSX.utils.book_append_sheet(wb, ws8, "건강검진_종사자별");

  return { wb, fileName: `공단평가_자가진단결과서_${currentEvalInstType}_${instName}_${checkDate}.xlsx` };
}

function exportEvalExcel() {
  if (typeof XLSX === 'undefined') {
    alert('엑셀 라이브러리(SheetJS)를 로드 중입니다. 잠시 후 다시 시도해 주세요.');
    return;
  }
  const { wb, fileName } = buildEvalExcelWorkbook();
  XLSX.writeFile(wb, fileName);
}

function getEvalExcelBase64() {
  if (typeof XLSX === 'undefined') return null;
  const { wb } = buildEvalExcelWorkbook();
  return XLSX.write(wb, { type: 'base64', bookType: 'xlsx' });
}

// ----------------------------------------------------
// 기관 단위 점검 이력 로컬 저장 및 복원
// - 수급자 개인정보 배제
// - 기존 '주간보호' 기록 '주야간보호' 자동 매핑 복원
// - 원본 저장자료 삭제/덮어쓰기 금지
// ----------------------------------------------------
const EVAL_STORAGE_KEY = 'playon_selfcheck_records';

function getEvalSavedRecords() {
  try {
    const raw = localStorage.getItem(EVAL_STORAGE_KEY);
    return raw ? JSON.parse(raw) : [];
  } catch (e) {
    console.error('점검 이력 로드 오류:', e);
    return [];
  }
}

function saveEvalRecord() {
  saveInputsToActiveState();
  const state = getActiveEvalState();
  const instName = (state.instName || '').trim() || '미기재기관';
  const writer = (state.writer || '').trim() || '시설장';
  const checkDate = state.checkDate || getTodayStr();
  const totalScoreText = (document.getElementById('ev-total-score') || {}).textContent || '0점';
  const gradeText = (document.getElementById('ev-grade-badge') || {}).textContent || '-';

  const data = window.PLAYON_EVAL_DATA;
  const items = data.EVAL_ITEMS[currentEvalInstType] || [];

  const inspectedCount = items.filter(it => {
    const st = state.evalStatus[(it.priority || it.no)];
    return st && st !== '미점검';
  }).length;
  const completionRate = items.length > 0 ? Math.round((inspectedCount / items.length) * 100) : 0;
  const uninspectedCount = items.length - inspectedCount;

  const weakItems = items.filter(it => {
    const st = state.evalStatus[(it.priority || it.no)];
    return st === '주의' || st === '미흡';
  });

  const evText = (document.getElementById('ev-score-part-eval') || {}).textContent || '0';
  const eduText = (document.getElementById('ev-score-part-edu') || {}).textContent || '0';
  const intText = (document.getElementById('ev-score-part-int') || {}).textContent || '0';

  const records = getEvalSavedRecords();
  const newRecord = {
    id: Date.now(),
    instName: instName,
    instType: currentEvalInstType,
    writer: writer,
    checkDate: checkDate,
    completionRate: completionRate,
    uninspectedCount: uninspectedCount,
    totalScore: parseInt(totalScoreText) || 0,
    grade: gradeText,
    evalPartScore: evText,
    eduPartScore: eduText,
    intPartScore: intText,
    evalStatus: { ...state.evalStatus },
    evidenceStatus: { ...state.evidenceStatus },
    memoStatus: { ...state.memoStatus },
    legalStatus: JSON.parse(JSON.stringify(state.legalStatus || {})),
    interviewStatus: JSON.parse(JSON.stringify(state.interviewStatus || {})),
    weakCount: weakItems.length,
    workerEduRecords: JSON.parse(JSON.stringify(state.workerEduRecords || [])),
    continuingEduRecords: JSON.parse(JSON.stringify(state.continuingEduRecords || [])),
    disasterDrillRecords: JSON.parse(JSON.stringify(state.disasterDrillRecords || [])),
    healthCheckRecords: JSON.parse(JSON.stringify(state.healthCheckRecords || [])),
    savedAt: new Date().toISOString()
  };

  records.unshift(newRecord);
  localStorage.setItem(EVAL_STORAGE_KEY, JSON.stringify(records.slice(0, 50)));

  alert('[' + currentEvalInstType + ' / ' + instName + '] 자체 점검 결과가 안전하게 저장되었습니다.\n하단 이력 목록에서 [불러오기]로 언제든 다시 확인하실 수 있습니다.');
  loadEvalSavedRecords();
}

function loadEvalSavedRecords() {
  const container = document.getElementById('ev-saved-records-list');
  if (!container) return;
  const records = getEvalSavedRecords();

  if (records.length === 0) {
    container.innerHTML = '<p class="text-xs text-gray-400 py-2">저장된 기관별 자체 점검 이력이 없습니다.</p>';
    return;
  }

  container.innerHTML = records.map(r => {
    // 화면 표시 시 '주간보호'를 '주야간보호'로 친절 표기
    let displayType = r.instType || '방문요양';
    let typeBadge = `[${escapeHtml(displayType)}]`;
    if (displayType === '주간보호' || displayType === '주간보호센터') {
      typeBadge = `[주야간보호]`;
    }

    return `
      <div class="p-3 rounded-lg border border-gray-200 bg-white shadow-2xs flex flex-col sm:flex-row sm:items-center justify-between gap-2 text-xs mb-2">
        <div>
          <div class="flex items-center gap-1.5 mb-1">
            <span class="px-2 py-0.5 rounded font-black text-xs bg-black text-white">${typeBadge}</span>
            <strong class="text-gray-900 text-sm">${escapeHtml(r.instName)}</strong>
            <span class="text-gray-500 text-xs ml-2">${escapeHtml(r.checkDate)}</span>
          </div>
          <div class="text-gray-600 flex items-center gap-2 flex-wrap">
            <span>진단점수: <strong>${r.totalScore}점</strong></span>
            <span>· 등급: <span class="font-bold text-gray-900">${escapeHtml(r.grade)}</span></span>
            <span>· 완료율: <strong>${r.completionRate || 0}%</strong></span>
            <span>· 취약지표: <strong class="${r.weakCount > 0 ? 'text-rose-600' : 'text-gray-600'}">${r.weakCount || 0}건</strong></span>
          </div>
        </div>
        <div class="flex items-center gap-2 self-end sm:self-center shrink-0">
          <span class="text-[11px] text-gray-400 mr-1">작성자: ${escapeHtml(r.writer || '시설장')}</span>
          <button type="button" onclick="restoreEvalSavedRecord(${r.id})" class="px-3 py-1.5 rounded-lg bg-black text-white hover:bg-gray-800 font-bold text-xs transition-all shadow-2xs cursor-pointer">
            불러오기
          </button>
          <button type="button" onclick="deleteEvalSavedRecord(${r.id})" class="px-2.5 py-1.5 rounded-lg bg-gray-100 text-rose-600 hover:bg-rose-50 font-bold text-xs transition-all cursor-pointer">
            삭제
          </button>
        </div>
      </div>
    `;
  }).join('');
}

function restoreEvalSavedRecord(recordId) {
  const records = getEvalSavedRecords();
  const record = records.find(r => r.id === recordId);
  if (!record) {
    alert('해당 점검 기록을 찾을 수 없습니다.');
    return;
  }

  // 1. 기관유형 매핑 ('주간보호' -> '주야간보호')
  let targetType = record.instType;
  if (targetType === '주간보호' || targetType === '주간보호센터') {
    targetType = '주야간보호';
  }
  currentEvalInstType = targetType;

  // 2. 상태 복원
  if (!evalStateByType[currentEvalInstType]) {
    evalStateByType[currentEvalInstType] = {};
  }
  const state = evalStateByType[currentEvalInstType];
  state.instName = record.instName || '';
  state.writer = record.writer || '시설장/평가담당';
  state.checkDate = record.checkDate || getTodayStr();
  state.evalStatus = { ...(record.evalStatus || {}) };
  state.evidenceStatus = { ...(record.evidenceStatus || {}) };
  state.memoStatus = { ...(record.memoStatus || {}) };

  // 구버전 데이터 호환성 보장: 과거 false/미지정 값은 미점검으로 안전 처리
  const rawLegal = record.legalStatus || {};
  const normalizedLegal = {};
  Object.keys(rawLegal).forEach(k => {
    const val = rawLegal[k];
    if (typeof val === 'object' && val !== null) {
      normalizedLegal[k] = {
        status: val.status || (val.completed === true ? '이수' : '미점검'),
        cert_date: val.cert_date || getTodayStr(),
        evidence: val.evidence === true,
        note: val.note || ''
      };
    } else {
      normalizedLegal[k] = {
        status: val === true ? '이수' : '미점검',
        cert_date: getTodayStr(),
        evidence: val === true,
        note: ''
      };
    }
  });
  state.legalStatus = normalizedLegal;

  const rawInterview = record.interviewStatus || {};
  const normalizedInterview = {};
  Object.keys(rawInterview).forEach(k => {
    const val = rawInterview[k];
    if (typeof val === 'object' && val !== null) {
      normalizedInterview[k] = {
        practiced: val.practiced === true,
        level: val.level || '미점검'
      };
    } else {
      normalizedInterview[k] = {
        practiced: val === true,
        level: val === true ? '충분' : '미점검'
      };
    }
  });
  state.interviewStatus = normalizedInterview;

  // V4 4대 증빙 데이터 복원
  state.workerEduRecords = Array.isArray(record.workerEduRecords) ? JSON.parse(JSON.stringify(record.workerEduRecords)) : (state.workerEduRecords || []);
  state.continuingEduRecords = Array.isArray(record.continuingEduRecords) ? JSON.parse(JSON.stringify(record.continuingEduRecords)) : (state.continuingEduRecords || []);
  state.disasterDrillRecords = Array.isArray(record.disasterDrillRecords) ? JSON.parse(JSON.stringify(record.disasterDrillRecords)) : (state.disasterDrillRecords || []);
  state.healthCheckRecords = Array.isArray(record.healthCheckRecords) ? JSON.parse(JSON.stringify(record.healthCheckRecords)) : (state.healthCheckRecords || []);

  // 3. UI 동기화 (V4 6개 탭 전수 동기화)
  renderEvalInstTabs();
  syncInputsWithActiveState();
  renderEvalChecklistTab();
  renderEvalLegalTab();
  renderEvalContinuingTab();
  renderEvalDisasterTab();
  renderEvalHealthTab();
  renderEvalInterviewTab();
  updateEvalDashboard();

  alert('[' + currentEvalInstType + ' / ' + record.instName + '] ' + record.checkDate + ' 점검 기록을 성공적으로 불러왔습니다.');
}

function deleteEvalSavedRecord(recordId) {
  if (!confirm('선택하신 기관의 자가진단 기록을 삭제하시겠습니까?')) return;
  let records = getEvalSavedRecords();
  records = records.filter(r => r.id !== recordId);
  localStorage.setItem(EVAL_STORAGE_KEY, JSON.stringify(records));
  loadEvalSavedRecords();
}

// Global Window Exposures
window.initEvaluationSelfCheck = initEvaluationSelfCheck;
window.selectEvalInstType = selectEvalInstType;
window.onEvalItemStatusChange = onEvalItemStatusChange;
window.onEvalItemEvidenceChange = onEvalItemEvidenceChange;
window.onEvalItemMemoChange = onEvalItemMemoChange;
window.onEvalLegalFieldChange = onEvalLegalFieldChange;
window.onEvalInterviewFieldChange = onEvalInterviewFieldChange;
window.saveEvalRecord = saveEvalRecord;
window.loadEvalSavedRecords = loadEvalSavedRecords;
window.restoreEvalSavedRecord = restoreEvalSavedRecord;
window.deleteEvalSavedRecord = deleteEvalSavedRecord;
window.printEvalDocument = printEvalDocument;
window.exportEvalExcel = exportEvalExcel;
window.getEvalExcelBase64 = getEvalExcelBase64;
window.buildEvalExcelWorkbook = buildEvalExcelWorkbook;
window.switchEvalSubTab = switchEvalSubTab;
window.jumpToGenerator = jumpToGenerator;
window.renderEvalContinuingTab = renderEvalContinuingTab;
window.renderEvalDisasterTab = renderEvalDisasterTab;
window.renderEvalHealthTab = renderEvalHealthTab;
window.addWorkerEduRow = addWorkerEduRow;
window.deleteWorkerEduRow = deleteWorkerEduRow;
window.onWorkerEduChange = onWorkerEduChange;
window.addContinuingEduRow = addContinuingEduRow;
window.deleteContinuingEduRow = deleteContinuingEduRow;
window.onContinuingEduChange = onContinuingEduChange;
window.addDisasterDrillRow = addDisasterDrillRow;
window.deleteDisasterDrillRow = deleteDisasterDrillRow;
window.onDisasterDrillChange = onDisasterDrillChange;
window.addHealthCheckRow = addHealthCheckRow;
window.deleteHealthCheckRow = deleteHealthCheckRow;
window.onHealthCheckChange = onHealthCheckChange;
