// 발표 자료 v2 (장수 제한 없음). 실행: node build_deck2.js
const pptxgen = require('pptxgenjs');
const SK = '/root/.claude/skills/synced/b09188c3-4889-4bd8-b551-d0a19e63b56f_facbcb1f-1d3a-4bc4-bdfb-98f8c08ef25b/pptx';
const { applyTheme } = require(SK + '/scripts/apply_theme.js');
const FIG = '/home/user/pango-gmp/research/figures/';
const THEME = { name: 'DC Study', headFontFace: 'Malgun Gothic', bodyFontFace: 'Malgun Gothic',
  colors: { dk1: '222222', lt1: 'FFFFFF', dk2: '5E5A55', lt2: 'EFEFEF', accent1: '8E8A84', accent2: 'DAD6D0', accent3: '3A3836', accent4: '8C8C8C', accent5: '5E5A55', accent6: 'C8C5C0', hlink: '3A3836', folHlink: '8C8C8C' } };
const pres = new pptxgen(); pres.layout = 'LAYOUT_WIDE';
pres.theme = { headFontFace: THEME.headFontFace, bodyFontFace: THEME.bodyFontFace };
pres.title = '온톨로지 기반 AI 에이전트를 활용한 데이터센터 초기 설계 검토 프레임워크 연구'; pres.author = '임상철';
const C = pres.SchemeColor;
pres.defineSlideMaster({ title: 'COVER', background: { color: 'FFFFFF' }, objects: [] });
pres.defineSlideMaster({ title: 'CONTENT', background: { color: 'FFFFFF' }, objects: [
  { placeholder: { options: { name: 'title', type: 'title', x: 1.5, y: 0.4, w: 11.2, h: 0.75, fontSize: 30, bold: true, color: '222222', valign: 'middle', align: 'left', margin: 0 }, text: '' } },
  { line: { x: 0.6, y: 1.3, w: 12.1, h: 0, line: { color: 'D4D4D4', width: 1 } } },
  { text: { text: '한양대학교 공학대학원 | 디자인 컴퓨팅', options: { x: 0.6, y: 7.05, w: 6, h: 0.3, fontSize: 10, color: '8C8C8C', margin: 0 } } }],
  slideNumber: { x: 12.2, y: 7.05, w: 0.5, h: 0.3, fontSize: 10, color: '8C8C8C', align: 'right' } });
const T = (s, text, o) => s.addText(text, Object.assign({ isTextBox: true, margin: 0 }, o));
const SUB = {"연구 동기": "Motivation", "개발한 검토 앱 3종": "<그림 1>", "연구 문제: SECI 예비 분석": "<표 1>", "연구 문제와 연구 질문": "What's the research problem to be addressed?", "연구의 필요성": "Why does it need addressing (significance)?", "데이터센터 공간구성과 앱의 위치": "<그림 2>", "연구 동향": "How are the current existing research?", "연구 방법: 연구 과정": "<그림 3> DSRM, Peffers et al.(2007)", "연구 방법: 4단계": "How was the problem addressed?", "AI 에이전트 구성과 원칙": "3단계", "비교 평가와 가설": "4단계", "지식 이론 검증과 예비 시제품": "<그림 4> 평가 범위 제외", "예비 시제품: 실행 화면": "평가 범위 제외", "기대 결과": "What are the expected outcomes of the research?", "연구의 기여": "What are the contributions to the area?"};
const tw = (t, fs) => [...t].reduce((a, ch) => a + (/[\u3131-\uD79D]/.test(ch) ? 1.0 : (ch === ' ' ? 0.33 : 0.55)), 0) * fs / 72 * 1.02;
const bubble = (s, x, y, w = 0.7, h = 0.5) => {
  s.addShape(pres.ShapeType.roundRect, { x, y, w, h, fill: { color: '8E8A84' }, rectRadius: 0.08 });
  s.addShape(pres.ShapeType.rtTriangle, { x: x + 0.12, y: y + h - 0.02, w: 0.16, h: 0.14, fill: { color: '8E8A84' }, flipV: true });
  T(s, '•••', { x, y, w, h, fontSize: 13, bold: true, color: 'FFFFFF', align: 'center', valign: 'middle' }); };
const NOTES = (() => { try { return JSON.parse(require('fs').readFileSync(__dirname + '/kim_notes.json', 'utf8')); } catch (e) { return {}; } })();
const LAB = (s, t) => T(s, t, { x: 7.2, y: 0.12, w: 5.5, h: 0.28, fontSize: 10, color: '8C8C8C', align: 'right' });
const content = (title, lab, notes) => { notes = NOTES[title] || notes; const s = pres.addSlide({ masterName: 'CONTENT' }); s.addText(title, { placeholder: 'title' }); LAB(s, lab);
  bubble(s, 0.6, 0.53);
  const sub = SUB[title]; if (sub) T(s, sub, { x: 1.5 + Math.min(tw(title, 30), 9.5) + 0.2, y: 0.62, w: 12.7 - (1.7 + Math.min(tw(title, 30), 9.5)), h: 0.4, fontSize: 12, color: '8C8C8C', valign: 'bottom' });
  if (notes) s.addNotes(notes); return s; };
const card = (s, x, y, w, h, head, body, o = {}) => {
  s.addShape(pres.ShapeType.roundRect, { x, y, w, h, fill: { color: o.fill || C.background2 }, rectRadius: 0.1 });
  T(s, head, { x: x + 0.2, y: y + 0.12, w: w - 0.4, h: o.hh || 0.5, fontSize: o.hs || 18, bold: true, color: o.hc || C.text1, valign: 'middle', align: o.al || 'center' });
  if (body) T(s, body, { x: x + 0.2, y: y + (o.hh || 0.5) + 0.15, w: w - 0.4, h: h - (o.hh || 0.5) - 0.25, fontSize: o.bs || 15, color: o.bc || '555555', valign: 'top', align: o.al || 'center' });
};
const img = (s, f, x, y, w, h, url) => s.addImage(Object.assign({ path: FIG + f, x, y, w, h, sizing: { type: 'contain', w, h } }, url ? { hyperlink: { url, tooltip: '배포된 앱 열기' } } : {}));
const src = (s, t, y = 6.7) => T(s, t, { x: 0.6, y, w: 12.1, h: 0.28, fontSize: 11, color: C.accent4 });
const bullets = (s, items, x, y, w, h, fs = 16) => s.addText(items.map((t, i) => ({ text: t, options: { bullet: { indent: 18 }, breakLine: i < items.length - 1, paraSpaceAfter: 8 } })), { x, y, w, h, fontSize: fs, color: C.text1, valign: 'top', margin: 0 });

const L1 = '1. 연구 동기  |  관련 이슈에 관심을 가진 동기', L2 = '2. 연구 문제  |  해결하고 싶은 문제', L3 = '3. 연구의 필요성  |  왜 해결이 필요한지', L4 = '4. 연구 동향  |  연구동향 파악', L5 = '5. 연구 방법  |  연구방법', L6 = '6. 기대 결과  |  기대하는 결과', L7 = '7. 연구의 기여  |  분야에 대한 기여';
const tag = (s, t, x, y, w = 0.9) => { s.addShape(pres.ShapeType.roundRect, { x, y, w, h: 0.34, fill: { color: C.accent3 }, rectRadius: 0.06 });
  T(s, t, { x, y, w, h: 0.34, fontSize: 12, bold: true, color: C.background1, align: 'center', valign: 'middle' }); };
const H = (t) => ({ text: t, options: { bold: true, fill: { color: 'D9D9D9' }, color: '222222', align: 'center' } });
const URL = { a: 'https://power-redundancy-calculator.vercel.app', b: 'https://datahall-section-check.vercel.app', c: 'https://generator-calc.vercel.app', p: 'https://dc-infra-ontolog.vercel.app' };
const LK = (t, u, o = {}) => ({ text: t, options: Object.assign({ hyperlink: { url: u, tooltip: '배포된 앱 열기' }, color: '1F4E9E', underline: true }, o) });
const TB = { color: '333333', valign: 'middle', border: { type: 'solid', pt: 0.75, color: 'BFBFBF' } };

// 1 표지
{ const s = pres.addSlide({ masterName: 'COVER' }); LAB(s, '제목');
  bubble(s, 6.27, 0.9, 0.8, 0.58);
  T(s, '온톨로지 기반 AI 에이전트를 활용한', { x: 0.6, y: 1.75, w: 12.1, h: 0.9, fontSize: 40, bold: true, color: '9A968F', align: 'center', valign: 'middle' });
  T(s, '데이터센터 초기 설계 검토 프레임워크 연구', { x: 0.6, y: 2.6, w: 12.1, h: 0.9, fontSize: 40, bold: true, color: '222222', align: 'center', valign: 'middle' });
  T(s, '— 실무자가 개발한 Micro-App의 검증·통합과 종합 검토의견서 도출을 중심으로 —', { x: 0.6, y: 3.8, w: 12.1, h: 0.45, fontSize: 19, color: '333333', align: 'center' });
  T(s, 'A Framework for Early-Stage Data Center Design Review Using an Ontology-Based AI Agent:\nVerifying and Integrating Practitioner-Developed Micro-Apps to Derive Comprehensive Review Reports', { x: 0.6, y: 4.35, w: 12.1, h: 0.7, fontSize: 13, color: '666666', align: 'center' });
  T(s, '디자인 컴퓨팅 연구계획서 발표', { x: 0.6, y: 5.2, w: 12.1, h: 0.35, fontSize: 13, color: '9A9A9A', align: 'center' });
  s.addShape(pres.ShapeType.line, { x: 0.6, y: 5.75, w: 12.1, h: 0, line: { color: 'C8C8C8', width: 1 } });
  T(s, [{ text: '한양대학교 공학대학원 건축학전공  임상철 (2026160492)', options: { bold: true } }, { text: '     |     ', options: { color: 'BBBBBB' } }, { text: '담당교수 김미정' }, { text: '     |     ', options: { color: 'BBBBBB' } }, { text: '2026년 12월' }], { x: 0.6, y: 6.0, w: 12.1, h: 0.4, fontSize: 13, color: '333333', align: 'center' });
  s.addNotes(NOTES['표지'] || '안녕하십니까.'); }

// 2 연구 동기
{ const s = content('연구 동기', L1);
  const st = [['협력업체 계약 전\n\n유사 사례, 경험,\n비공식 도움으로\n건축 규모 산정', C.accent5], ['본설계 단계\n\n전문 분야 검토 결과로\n전기실·발전기실·데이터홀\n규모와 층고 변경', C.accent5], ['도메인 지식으로\n앱 개발\n\nAI 바이브 코딩으로\n마이크로앱 3종 개발,\n실무 시범 적용', C.accent4], ['남은 과제\n\n전문가 검증,\n기준 사례 시험,\n앱의 통합', C.accent3]];
  st.forEach((b, i) => { const x = 0.6 + i * 3.1;
    s.addShape(pres.ShapeType.roundRect, { x, y: 1.6, w: 2.75, h: 2.6, fill: { color: b[1] }, rectRadius: 0.1 });
    T(s, b[0], { x: x + 0.12, y: 1.6, w: 2.51, h: 2.6, fontSize: 14, bold: true, color: C.background1, align: 'center', valign: 'middle' });
    if (i < 3) s.addShape(pres.ShapeType.rightArrow, { x: x + 2.77, y: 2.7, w: 0.3, h: 0.4, fill: { color: C.accent4 } }); });
  card(s, 0.6, 4.5, 12.1, 1.85, '앱으로 정량적이고 신속한 검토는 가능', '설계 의사결정의 근거로 쓰려면 → 앱에 담긴 지식의 전문가 검증과 기준 사례 시험이 필요\n분야별로 개발된 앱을 통합해 종합 검토하는 → 온톨로지 기반 AI 에이전트 연구가 필요', { fill: 'F7F7F7', hs: 19, bs: 15.5, hc: C.accent1, hh: 0.55 }); }

// 3 앱 3종 <그림 1>
{ const s = content('개발한 검토 앱 3종', L1);
  const A = [['fig_app1_b_diagram_crop.png', '(a) 전력 이중화 검토', '이중화·변압기 → 전기실(평면)', 'power-redundancy-calculator.vercel.app'], ['fig_caseB_crop.png', '(b) 데이터홀 단면 검토', '랙·냉각 장비 → 층고·건물 규모', 'datahall-section-check.vercel.app'], ['fig_caseC_crop.png', '(c) 발전기실 급·배기 검토', '급·배기 풍량 → 입면·층고', 'generator-calc.vercel.app']];
  A.forEach((c, i) => { const x = 0.6 + i * 4.1;
    s.addShape(pres.ShapeType.rect, { x, y: 1.5, w: 3.9, h: 3.1, fill: { color: 'F4F4F4' }, line: { color: 'D4D4D4', width: 0.75 } });
    img(s, c[0], x + 0.05, 1.55, 3.8, 3.0, 'https://' + c[3]);
    T(s, [LK(c[1], 'https://' + c[3])], { x, y: 4.7, w: 3.9, h: 0.4, fontSize: 16, bold: true, align: 'center' });
    T(s, c[2], { x, y: 5.08, w: 3.9, h: 0.32, fontSize: 13, color: C.accent4, align: 'center' });
    T(s, [{ text: c[3], options: { hyperlink: { url: 'https://' + c[3], tooltip: '배포된 앱 열기' }, color: '1F4E9E', underline: true } }], { x, y: 5.4, w: 3.9, h: 0.28, fontSize: 11, align: 'center' }); });
  T(s, '초기 기획설계 시 공간·규모 검토를 위해 필요한 전문 분야 아이템 앱 3가지 · 현재 실무에 시범 적용 중', { x: 0.6, y: 5.85, w: 12.1, h: 0.4, fontSize: 14, color: C.text1, align: 'center' });
  src(s, '<그림 1> 개발한 검토 앱 3종의 실행 화면 · 자료: 개발 앱 실행 화면, 2026.11 (시범 적용 단계)'); }

// 4 SECI <표 1>
{ const s = content('연구 문제: SECI 예비 분석', L2);
  T(s, '초기 기획설계에 전문 분야 지식을 반영한 앱을 적용해 설계의 정합성을 높이려면 앱의 지식과 결과의 검증, 앱 간의 지식 연계 및 종합적인 결과 도출이 필요 → 개발된 3가지 앱을 Nonaka & Takeuchi(1995)의 지식 변환 이론(SECI)을 기반으로 예비 분석', { x: 0.6, y: 1.42, w: 12.1, h: 0.6, fontSize: 14, color: C.text1 });
  const rows = [[H('SECI 단계'), H('지식 변환'), H('단계 정의'), H('세부 요소'), H('세부 내용')],
    ['공동화', '암묵지 → 암묵지', '전문 업체 협의 및 실무 경험을 통해 지식을 습득하는 과정', '협력업체 협의, 실무 경험(기술 항목)', '전기 용량에 따른 장비 대수, 용량 분배 방법'],
    ['표출화', '암묵지 → 형식지', '습득한 전문 지식을 앱의 입력 변수, 산식, 근거 및 결과 값으로 명확하게 공개', '전문 검토 영역, 적정 변수·단위 입력, 산식·규칙 근거, 근거·가정 표시, 출력·공간 표현', '전기·설비 공학 산식 및 공식, 계수 등을 도입한 계산값 도출 및 공유'],
    ['연결화', '형식지 → 형식지', '앱들의 결과와 도출된 지식 결과의 관계를 분석하는 과정', '문서-코드 일치, 기준 사례 시험, 자체 점검, 지식 원본 관리', '분야별 결과 정리 및 근거 정리'],
    ['내면화', '형식지 → 암묵지', '앱의 배포 및 활용을 통한 지식 습득, 테스트하고 피드백을 받는 과정', '배포·접근, 의견 수집·처리', '팀원, 전문가에게 배포하고 공유하고 피드백 반영']].map((r, j) => j === 0 ? r : r.map((c, k) => ({ text: c, options: { align: k < 2 ? 'center' : 'left', bold: k === 0 } })));
  s.addTable(rows, Object.assign({ x: 0.6, y: 2.15, w: 12.1, colW: [1.2, 1.6, 3.0, 3.5, 2.8], fontSize: 12, rowH: [0.4, 0.65, 0.85, 0.7, 0.65] }, TB));
  card(s, 0.6, 5.55, 12.1, 0.75, '→ 앱의 지식·결과 검증과 앱 간 지식 연계, 종합 결과 도출이 연구 문제', '', { fill: 'F7F7F7', hs: 16, hh: 0.5, hc: C.accent1 });
  src(s, '<표 1> SECI 4단계에 따른 앱 3종의 로직 분석 · 자료: Nonaka & Takeuchi(1995)의 SECI 모형을 참고하여 재구성, 2026.11 버전 기준', 6.45); }

// 5 지식 유형과 RQ
{ const s = content('연구 문제와 연구 질문', L2);
  const k = [['선언적', '입력값·기준', true], ['절차적', '산식·계산 순서', true], ['상황적', '설계 조건과 연결 관계', false], ['전략적', '검토 순서와 종합 판단', false]];
  k.forEach((c, i) => { const x = 0.6 + i * 3.1;
    card(s, x, 1.5, 2.85, 1.35, c[0], c[1], { fill: c[2] ? C.background2 : 'F7F7F7', hs: 19, bs: 15, hc: c[2] ? C.text1 : C.accent1 }); });
  T(s, '기존 앱: 명시화·구현', { x: 0.6, y: 2.9, w: 5.95, h: 0.35, fontSize: 13, color: C.accent4, align: 'center' });
  T(s, '추가 반영 필요 → 온톨로지로 구조화, AI 에이전트로 종합 검토', { x: 6.8, y: 2.9, w: 5.9, h: 0.35, fontSize: 13, bold: true, color: C.accent1, align: 'center' });
  const q = [['RQ1', '개별 검토 앱의 지식을 온톨로지로 통합할 경우 설비와 건축 공간 간의 상황적 지식을 어떻게 표현할 수 있는가?'],
    ['RQ2', 'LLM 기반 AI 에이전트를 통해 개별 앱과 온톨로지를 연계하고, 산식과 근거를 기반으로 한 종합 검토의견서를 도출할 수 있는가?'],
    ['RQ3', '기존 수작업 검토 방식 및 온톨로지 없이 LLM과 앱을 연동한 방식에 대비하여 요건 입력, 과정과 결과의 정합성, 근거·산식의 적합성, 검토 소요 시간 및 변경 대응속도에 어떠한 차이가 있는가?']];
  q.forEach((c, i) => { const y = 3.45 + i * 0.95; tag(s, c[0], 0.6, y + 0.2);
    T(s, c[1], { x: 1.7, y, w: 11.0, h: 0.8, fontSize: 15, color: C.text1, valign: 'middle' }); });
  src(s, '지식 유형: de Jong & Ferguson-Hessler(1996), 이병수(2016)'); }

// 6 필요성
{ const s = content('연구의 필요성', L3);
  const w = [['초기 단계의 결정', '규모와 설계 방향 결정\n성능·생애주기 비용에 큰 영향', 'Bragança et al.(2014)'], ['메인 층 : 기계·전기실\n≈ 1 : 1', '전문 분야 검토 결과가\n규모·공간 구성에 직접 영향', '김재성·이원재(2018)'], ['데이터센터 전력 수요\n2030년까지 2배 이상', '초기 계획설계에서\n전문 분야 검토의 중요성 증가', 'IEA(2025)']];
  w.forEach((c, i) => { const x = 0.6 + i * 4.1;
    s.addShape(pres.ShapeType.roundRect, { x, y: 1.55, w: 3.9, h: 2.8, fill: { color: C.accent5 }, rectRadius: 0.1 });
    T(s, c[0], { x: x + 0.2, y: 1.7, w: 3.5, h: 1.0, fontSize: 19, bold: true, color: C.background1, valign: 'middle', align: 'center' });
    T(s, c[1], { x: x + 0.2, y: 2.75, w: 3.5, h: 0.9, fontSize: 14.5, color: C.background1, valign: 'middle', align: 'center' });
    T(s, c[2], { x: x + 0.2, y: 3.8, w: 3.5, h: 0.35, fontSize: 12, color: C.accent6, align: 'center' }); });
  card(s, 0.6, 4.6, 12.1, 1.85, '전문 분야 검토가 부족한 기획설계안은', '사업 진행 여부의 판단, 이후 설계 변경과 사업비 증가에 영향\n→ 협력업체의 정식 검토 이전에 건축가가 검토 항목을 식별하고 근거 기반의 정량 검토를 수행하는 방법이 필요\n연구 대상: 건축물 규모(평면적, 단면 층고)와 전기·설비 시스템 인프라 규모에 영향을 미치는 검토 요소', { fill: 'F7F7F7', hs: 18, bs: 14.5, hc: C.accent1 }); }

// 7 공간구성 <그림 2>
{ const s = content('데이터센터 공간구성과 앱의 위치', L3);
  img(s, 'fig_2_1_space.png', 0.6, 1.5, 12.1, 3.6);
  const r = [['(a) 전력 이중화', '서포팅 인프라 · 전기실 평면'], ['(b) 데이터홀 단면', '볼륨(층고) · 건물 규모'], ['(c) 발전기실 급·배기', '서포팅 인프라 · 입면과 층고']];
  r.forEach((c, i) => { const x = 0.6 + i * 4.1;
    s.addShape(pres.ShapeType.roundRect, { x, y: 5.3, w: 3.9, h: 0.75, fill: { color: C.background2 }, rectRadius: 0.08 });
    T(s, [LK(c[0], [URL.a, URL.b, URL.c][i], { bold: true, breakLine: true, align: 'center' }), { text: c[1], options: { color: '555555', align: 'center' } }], { x: x + 0.1, y: 5.3, w: 3.7, h: 0.75, fontSize: 13, align: 'center', valign: 'middle' }); });
  src(s, '<그림 2> 데이터센터의 공간구성과 앱 3종의 검토 위치 · 자료: 이명진(2021)의 그림 1을 참고하여 재구성, 면적 비율은 김재성·이원재(2018)', 6.4); }

// 8 연구 동향 <표 2>
{ const s = content('연구 동향', L4);
  const rows = [[H('저자(연도)'), H('주요 내용'), H('본 연구의 차용점'), H('본 연구와의 차이')],
    ['이병수 외(2016)', '매스 규모산정 지식의 BIM 구조화', '설계 지식을 도구로 구조화', '건축설계 각론 법규 지식 중심, 전기설비 시스템 연계는 다루지 않음'],
    ['김혜정 외(2019)', 'AI 기반 디자인 대안 생성', '대안 생성의 자동화', '형태 대안 중심 (구조, 디자인)'],
    ['이용주(2020)', '전문가 시스템 기반 친환경 설계지원', '전문 분야 지식의 시스템화', '친환경 분야 중심'],
    ['Chen et al.(2024)', 'LLM·딥러닝·온톨로지 결합 규정 검토', '온톨로지와 LLM의 결합 구조', '규정 문서 해석 중심, 계산 도구 연동은 다루지 않음'],
    ['Dong et al.(2025)', 'LLM 다중 에이전트의 BIM 설계 조정', '에이전트의 도구 호출 구조', 'BIM 코디네이터의 병목과 업무 비효율을 개선'],
    ['김재성·이원재(2018), 이명진(2021)', '데이터센터의 실 프로그램·공간구성', '스페이스 프로그램의 구성 요소', '용량 산정과 조건 변경 검토 방법은 제시하지 않음'],
    ['Cai & Gou(2026)', '데이터센터 냉각 전략 종합', '냉각과 건축 요소(층고, 랙 배치)의 관계', '냉각 효율 중심, 전력·공간 계획과의 연결은 다루지 않음']].map((r, j) => j === 0 ? r : r.map((c, k) => ({ text: c, options: { align: k === 0 ? 'center' : 'left' } })));
  s.addTable(rows, Object.assign({ x: 0.6, y: 1.45, w: 12.1, colW: [2.3, 3.1, 2.8, 3.9], fontSize: 11.5, rowH: 0.52 }, TB));
  T(s, [{ text: '연구 공백  ', options: { bold: true, color: C.accent1 } }, { text: '실무자가 전문 지식으로 개발한 검토 앱을 검증·통합하여, 설비 용량 변화에 따른 건축 공간의 영향을 종합 검토하는 프레임워크는 확인되지 않음' }], { x: 0.6, y: 5.85, w: 12.1, h: 0.6, fontSize: 14.5, color: C.text1 });
  src(s, '<표 2> 선행연구 비교', 6.6); }

// 9 DSRM <그림 3>
{ const s = content('연구 방법: 연구 과정', L5);
  T(s, '문헌조사, 사례 분석, 전문가 검증, 프레임워크 개발 및 비교 평가 · 전체 연구 과정은 DSRM을 기반으로 구성, 4단계로 진행', { x: 0.6, y: 1.4, w: 12.1, h: 0.4, fontSize: 14, color: C.text1 });
  img(s, 'fig_dsrm_process.png', 0.6, 1.85, 12.1, 4.47);
  src(s, '<그림 3> 연구 과정(DSRM 6단계) · 자료: Peffers et al.(2007)의 DSRM 6단계를 참고하여 재구성', 6.45); }

// 10 4단계
{ const s = content('연구 방법: 4단계', L5);
  const st = [['1단계\n앱 통합 및 지식 원본 정리', '앱 3가지의 입력 변수·산식·기준값·출처를 Markdown 지식 문서로 정리, 전문 분야 확인을 거친 기준값과 가정한 값 구분, 앱의 계산 기능을 API로 구성', 'RQ1'],
    ['2단계\n온톨로지 구축', '설계 가정·전문 시스템·계산 결과·건축 공간·설계 제약·검토 근거·설계 결정 정의, LLM 후보 → 연구자·실무자 검토로 확정, OWL/RDF 구축, SPARQL·SHACL 검증', 'RQ1'],
    ['3단계\nAI 에이전트 구성', '기본적으로 학습된 지식을 기반으로 검토, 분야별 앱을 호출·사용하여 수치 근거 도출, 영향 관계는 온톨로지로 확인, LLM이 결과 취합·종합 검토 의견 도출', 'RQ2'],
    ['4단계\n비교 평가', '조건 A(스케치·유사 사례) · B(LLM+앱, 설계자 종합결론) · C(LLM+앱+온톨로지, AI 종합결론) 비교', 'RQ3']];
  st.forEach((c, i) => { const x = 0.6 + i * 3.1;
    s.addShape(pres.ShapeType.roundRect, { x, y: 1.55, w: 2.85, h: 4.0, fill: { color: i === 3 ? 'F7F7F7' : C.background2 }, rectRadius: 0.1 });
    T(s, c[0], { x: x + 0.15, y: 1.65, w: 2.55, h: 0.85, fontSize: 16.5, bold: true, color: C.text1, align: 'center', valign: 'middle' });
    T(s, c[1], { x: x + 0.2, y: 2.55, w: 2.45, h: 2.45, fontSize: 13, color: '555555', valign: 'top' });
    tag(s, c[2], x + 0.97, 5.08);
    if (i < 3) s.addShape(pres.ShapeType.rightArrow, { x: x + 2.87, y: 3.4, w: 0.22, h: 0.36, fill: { color: C.accent4 } }); });
  s.addShape(pres.ShapeType.roundRect, { x: 0.6, y: 5.75, w: 12.1, h: 0.7, fill: { color: C.accent5 }, rectRadius: 0.08 });
  T(s, [{ text: 'RQ와 단계  ', options: { bold: true, color: C.accent6 } }, { text: 'RQ1은 1·2단계, RQ2는 3단계, RQ3은 4단계에서 분석하도록 구성', options: { color: C.background1 } }], { x: 0.75, y: 5.75, w: 11.8, h: 0.7, fontSize: 14, valign: 'middle', align: 'center' }); }

// 11 3단계 프레임워크와 원칙 (도형)
{ const s = content('AI 에이전트 구성과 원칙', L5);
  const bx = [['설계 요건 입력', '수전용량 · IT 용량\n냉각 방식 · 이중화 수준', 'FFFFFF', ''], ['LLM 기반 AI 에이전트', '학습된 지식을 기반으로 검토\n분야별 앱 호출·사용\n검토 결과 취합·종합 검토 의견', 'EEF3FA', 'RQ2'], ['분야별 검토 앱 (수치 계산)', '(a) 전력 이중화 검토\n(b) 데이터홀 단면 검토\n(c) 발전기실 급·배기 검토', 'FFFFFF', ''], ['종합 검토의견서', '검토 요건 · 산정 결과 · 근거\n(앱의 입력 링크) · 건축 공간에\n미치는 영향 · 추가 검토 사항', 'FFFFFF', 'RQ2·RQ3']];
  bx.forEach((c, i) => { const x = 0.6 + i * 3.1;
    s.addShape(pres.ShapeType.roundRect, { x, y: 1.55, w: 2.75, h: 2.35, fill: { color: c[2] }, line: { color: '555555', width: 1.25 }, rectRadius: 0.08 });
    T(s, c[0], { x: x + 0.12, y: 1.65, w: 2.5, h: 0.45, fontSize: 14, bold: true, color: C.text1 });
    const body = i === 2 ? [LK('(a) 전력 이중화 검토', URL.a, { breakLine: true }), LK('(b) 데이터홀 단면 검토', URL.b, { breakLine: true }), LK('(c) 발전기실 급·배기 검토', URL.c)] : c[1];
    T(s, body, { x: x + 0.12, y: 2.15, w: 2.5, h: 1.6, fontSize: 12.5, color: '444444', valign: 'top' });
    if (c[3]) tag(s, c[3], x + 2.75 - (c[3].length > 3 ? 1.15 : 0.75), 1.2, c[3].length > 3 ? 1.1 : 0.7);
    if (i < 3) T(s, i === 1 ? '⇄' : '→', { x: x + 2.75, y: 2.5, w: 0.35, h: 0.45, fontSize: 20, color: '333333', align: 'center' }); });
  s.addShape(pres.ShapeType.roundRect, { x: 0.6, y: 4.05, w: 12.1, h: 0.6, fill: { color: 'F0FDF4' }, line: { color: '16A34A', width: 1.25, dashType: 'dash' }, rectRadius: 0.06 });
  T(s, [{ text: '온톨로지  ', options: { bold: true } }, { text: '분야별 검토 항목 간의 영향 관계(설비 용량 → 전기실·발전기실·데이터홀)와 출처·가정 표현' }], { x: 0.75, y: 4.05, w: 10.9, h: 0.6, fontSize: 13.5, color: C.text1, valign: 'middle' });
  tag(s, 'RQ1', 11.75, 4.18, 0.8);
  const r = [['수치', '수치적 결과는 검토 앱의 산식을 기반으로 도출 · 근거 없이 도출된 결과는 오답으로 분류'], ['관계', '온톨로지에 표현된 관계는 설계 지식의 구조화를 위한 것으로, 물리적 인과관계가 실증된 것을 의미하지 않음'], ['구분', '검토의견서의 결과는 확인된 사실과 추론을 기반으로 추측한 미확정 사항을 구분']];
  r.forEach((c, i) => { const y = 4.85 + i * 0.55;
    s.addShape(pres.ShapeType.roundRect, { x: 0.6, y, w: 12.1, h: 0.47, fill: { color: C.background2 }, rectRadius: 0.06 });
    T(s, [{ text: c[0] + '   ', options: { bold: true, color: C.accent1 } }, { text: c[1] }], { x: 0.8, y, w: 11.7, h: 0.47, fontSize: 13.5, color: C.text1, valign: 'middle' }); });
  src(s, '온톨로지 기반 AI 에이전트의 구성 (자료: 저자 작성)', 6.55); }

// 12 비교 평가
{ const s = content('비교 평가와 가설', L5);
  T(s, '데이터센터 초기 검토 가정 · 수전용량, IT 용량 입력, 냉각 방식 적용을 검토 조건으로 설정  ·  B·C는 동일한 계산 앱과 참고 자료 접근 조건', { x: 0.6, y: 1.42, w: 12.1, h: 0.4, fontSize: 14, color: C.accent4 });
  const c3 = [['A', '기존 검토 방식\n스케치, 유사 사례 참조'], ['B', 'LLM + 개별 검토 앱\n종합결론은 설계자가 도출'], ['C', 'LLM + 앱 + 온톨로지\n종합결론까지 AI가 도출']];
  c3.forEach((c, i) => card(s, 0.6 + i * 2.55, 1.95, 2.35, 1.95, '조건 ' + c[0], c[1], { fill: i === 2 ? C.accent2 : C.background2, hs: 18, bs: 13.5 }));
  card(s, 8.4, 1.95, 4.3, 1.95, '평가 지표', '요건 입력 · 과정과 결과의 정합성\n근거와 검토 산식의 적합성 · 검토 소요 시간\n변경에 따른 대응속도', { fill: 'F7F7F7', hs: 18, bs: 13.5, hc: C.accent1 });
  const h = [['H1', '조건 B와 C는 조건 A에 비해 요건 입력이 명확하고, 검토 소요 시간과 변경 대응속도가 우수할 것이다.'], ['H2', '조건 C는 조건 B에 비해 설계자의 종합결론 소요 시간이 짧고, 과정과 결과의 정합성이 높을 것이다.'], ['H3', '조건 C는 조건 A에 비해 근거·산식의 적합성이 높고, 정량적인 검토를 기반으로 신속한 공간 산정이 가능할 것이다.']];
  h.forEach((c, i) => { const y = 4.15 + i * 0.6; tag(s, c[0], 0.6, y + 0.08, 0.8);
    T(s, c[1], { x: 1.6, y, w: 11.1, h: 0.5, fontSize: 14.5, color: C.text1, valign: 'middle' }); });
  T(s, '평가: 건축설계 실무자, 분야별 전문가 · 동일한 참가자가 3가지 검토 조건별 프로세스를 보고 의견 제시  ·  분석: 반복 사용, 검토 의견 취합, 수정 반영 → 하나의 비교 그래프', { x: 0.6, y: 6.05, w: 12.1, h: 0.4, fontSize: 12.5, color: C.accent4 }); }

// 13 지식 이론 검증과 예비 시제품 <그림 4>
{ const s = content('지식 이론 검증과 예비 시제품', L5);
  const v = [['검증', '개발 전후의 앱을 대상으로 분야별 실무 전문가 2~3인이 동일한 SECI 점검표를 활용하여 진행'], ['기록', '세부 요소별 판정 근거 기록, 전문가 간 판정에 차이가 있는 경우 협의 과정 및 결과 기록'], ['분석', '점수로 합산하지 않고 지식 변환 단계별 보완 사항과 개선 내용을 기술'], ['연결화', '앱 간 지식 연결의 한계가 온톨로지 적용으로 개선되었는지 분석 · 분석 및 비교 평가에서는 앱 버전 고정']];
  v.forEach((c, i) => { const y = 1.5 + i * 0.58;
    s.addShape(pres.ShapeType.roundRect, { x: 0.6, y, w: 12.1, h: 0.5, fill: { color: C.background2 }, rectRadius: 0.06 });
    T(s, [{ text: c[0] + '   ', options: { bold: true, color: C.accent1 } }, { text: c[1] }], { x: 0.8, y, w: 11.7, h: 0.5, fontSize: 13.5, color: C.text1, valign: 'middle' }); });
  img(s, 'fig_plan_proto.png', 0.6, 3.9, 8.2, 2.5, URL.p);
  T(s, [LK('예비 시제품', URL.p, { bold: true, breakLine: true }), { text: ' ', options: { breakLine: true } }, { text: '기존 검토 앱을 AI 에이전트와 연계하고, 수전용량 검토 지식을 JSON으로 구조화한 임시 시제품', options: { breakLine: true } }, { text: ' ', options: { breakLine: true } }, { text: '개별 앱의 호출 및 연계 가능성을 확인한 단계(평가 범위 제외). OWL/RDF 및 SHACL 기반 온톨로지 구현과 종합 검토의견서의 품질 검증은 본 연구에서 진행' }], { x: 9.0, y: 3.9, w: 3.7, h: 2.5, fontSize: 12, color: C.text1, valign: 'top' });
  src(s, '<그림 4> 임시 시제품의 온톨로지 기록 예(왼쪽)와 실행 화면(오른쪽) · 자료: 저자 개발 시제품 운영 안내서(수치는 예시)와 실행 화면(가상 조건 질의), 2026.12', 6.5);
  T(s, [{ text: 'dc-infra-ontolog.vercel.app', options: { hyperlink: { url: 'https://dc-infra-ontolog.vercel.app', tooltip: '시제품 열기' }, color: '1F4E9E', underline: true } }], { x: 9.0, y: 6.15, w: 3.7, h: 0.28, fontSize: 11 }); }

// 14 기대 결과
{ const s = content('기대 결과', L6);
  const o = [['검증·보완된 마이크로앱', '분야별 전문 지식 반영\n실무자·분야별 전문가 검증으로\n지식 보완·보정, 완성도 향상'], ['종합 검토의견서 작성 앱', '앱의 지식을 온톨로지로 구축\nAI 에이전트로 설계 조건 입력에서\n종합 검토의견서 도출까지']];
  o.forEach((c, i) => { const x = 0.6 + i * 6.15;
    s.addShape(pres.ShapeType.ellipse, { x: x + 2.55, y: 1.5, w: 0.8, h: 0.8, fill: { color: C.accent1 } });
    T(s, String(i + 1), { x: x + 2.55, y: 1.5, w: 0.8, h: 0.8, fontSize: 24, bold: true, color: C.background1, align: 'center', valign: 'middle' });
    card(s, x, 2.5, 5.95, 2.2, c[0], c[1], { hs: 19, bs: 15, hh: 0.6 }); });
  card(s, 0.6, 5.0, 12.1, 1.35, '평가', '검토 조건(A·B·C)에 따른 요건 입력, 과정과 결과의 정합성, 근거·산식의 적합성, 검토 소요 시간 및 변경 대응속도의 차이를 확인', { fill: 'F7F7F7', hs: 17, bs: 15, hc: C.accent1 }); }

// 15 기여
{ const s = content('연구의 기여', L7);
  card(s, 0.6, 1.5, 5.9, 3.5, '학문적 기여', '· 건축설계 실무자가 전문 분야 지식을 기반으로 개발한 검토 앱으로 지식의 확장이 가능함, 이를 통합하여 정량적인 근거를 제시하는 프레임워크 제안\n\n· 선언적·절차적 지식을 상황적·전략적 지식으로 확장하는 방법\n\n· 계산 앱·온톨로지·LLM의 역할을 구분한 설계 검토 시스템의 구성과 검증 방법', { hs: 20, bs: 13.5, al: 'left' });
  card(s, 6.8, 1.5, 5.9, 3.5, '실무적 기여', '· 데이터센터 초기 기획설계에서 건축가의 전문 분야 검토 영역 확장, 설비 용량과 공간 규모의 정량 검토 지원\n\n· 초기 기획설계의 정확도 향상, 설계 변경·재작업과 시간·비용 리스크 감소\n\n· 개인의 실무 지식을 앱과 지식 문서로 구조화해 조직의 설계 지식 관리 체계로 활용, 수행 프로젝트·지식 공유 기반의 종합 지성', { hs: 20, bs: 13.5, al: 'left' });
  card(s, 0.6, 5.25, 12.1, 1.15, '한계와 후속 연구', '데이터센터라는 한정된 시설 유형과 연구자가 개발한 앱이 대상 · 전문 분야의 검토 비중이 높은 다른 건물, 특수 시설로의 적용 가능성 검증은 후속 연구의 범위', { fill: 'F7F7F7', hs: 16, bs: 14, hc: C.accent1, hh: 0.4 }); }

// 11 참고문헌
{ const s = content('참고문헌', '참고문헌');
  const R = ['김재성, 이원재. (2018). 2000년대 이후 국내 데이터센터의 실(room) 프로그램과 공간구성에 관한 연구. 한국문화공간건축학회논문집, 61, 149–157.',
'김혜정, 김미경, 전한종. (2019). 인공지능 기술을 활용한 BIM 설계의 디자인 대안 생성 프로세스에 관한 기초적 연구. 대한건축학회 학술발표대회 논문집, 39(2), 136–139.',
'이명진. (2021). 데이터센터의 공간구성. 대한설비공학회 동계학술발표대회 논문집, 160–163.',
'이병수. (2016). 건축기획단계 매스 규모산정을 위한 지식기반 BIM 시스템 구현 [석사학위논문, 한양대학교 대학원].',
'이병수, 지승열, 전한종. (2016). 건축기획 매스 규모산정의 설계지식 재현을 위한 지식기반 BIM 시스템 구현. 한국CDE학회 논문집, 21(3), 252–266. https://doi.org/10.7315/CDE.2016.252',
'이용주. (2020). 인공지능 기술의 전문가 시스템을 활용한 BIM 기반 친환경 건축 설계지원에 관한 연구 [박사학위논문, 한양대학교].',
'Bragança, L., Vieira, S. M., & Andrade, J. B. (2014). Early stage design decisions: The way to achieve sustainable buildings at lower costs. The Scientific World Journal, 2014, Article 365364. https://doi.org/10.1155/2014/365364',
'Cai, S., & Gou, Z. (2026). Towards energy-efficient data centers: A comprehensive review of passive and active cooling strategies. Energy and Built Environment, 7, 206–226. https://doi.org/10.1016/j.enbenv.2024.08.009',
'Chen, N., Lin, X., Jiang, H., & An, Y. (2024). Automated building information modeling compliance check through a large language model combined with deep learning and ontology. Buildings, 14(7), Article 1983. https://doi.org/10.3390/buildings14071983',
'de Jong, T., & Ferguson-Hessler, M. G. M. (1996). Types and qualities of knowledge. Educational Psychologist, 31(2), 105–113.',
'Dong, Y., Zhan, Z., Hu, Y., Doe, D. M., & Han, Z. (2025). AI BIM coordinator for non-expert interaction in building design using LLM-driven multi-agent systems. Automation in Construction, 180, Article 106563. https://doi.org/10.1016/j.autcon.2025.106563',
'International Energy Agency. (2025). Energy and AI. https://www.iea.org/reports/energy-and-ai',
'Nonaka, I., & Takeuchi, H. (1995). The knowledge-creating company: How Japanese companies create the dynamics of innovation. Oxford University Press.',
'Peffers, K., Tuunanen, T., Rothenberger, M. A., & Chatterjee, S. (2007). A design science research methodology for information systems research. Journal of Management Information Systems, 24(3), 45–77. https://doi.org/10.2753/MIS0742-1222240302'];
  s.addText(R.map((t, i) => ({ text: t, options: { breakLine: i < R.length - 1, paraSpaceAfter: 3 } })), { x: 0.6, y: 1.45, w: 12.1, h: 5.5, fontSize: 9.5, color: '444444', valign: 'top', margin: 0 }); }

(async () => { await pres.writeFile({ fileName: '../디자인컴퓨팅_김미정/디자인컴퓨팅_발표_2026160492_임상철.pptx' }); await applyTheme('../디자인컴퓨팅_김미정/디자인컴퓨팅_발표_2026160492_임상철.pptx', THEME); console.log('written'); })();
