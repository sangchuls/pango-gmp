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
  { text: { text: '• • •', options: { x: 12.0, y: 0.3, w: 0.7, h: 0.3, fontSize: 12, color: 'C8C8C8', align: 'right', margin: 0 } } },
  { text: { text: '한양대학교 공학대학원 | 디자인 컴퓨팅', options: { x: 0.6, y: 7.05, w: 6, h: 0.3, fontSize: 10, color: '8C8C8C', margin: 0 } } }],
  slideNumber: { x: 12.2, y: 7.05, w: 0.5, h: 0.3, fontSize: 10, color: '8C8C8C', align: 'right' } });
const T = (s, text, o) => s.addText(text, Object.assign({ isTextBox: true, margin: 0 }, o));
const SUB = {"연구 동기": "관련 이슈에 관심을 가진 동기", "분석틀과 예비 점검": "Nonaka & Takeuchi(1995) SECI 4단계", "예비 시제품: 온톨로지에 적힌 지식": "평가 범위 제외", "연구 프레임워크: DSRM 6단계": "Peffers et al.(2007)", "데이터센터 공간구성과 앱의 위치": "스페이스 프로그램", "출발점: 개발한 검토 앱 3종": "연구 동기 · 선행 개발", "연구 문제": "What's the research problem to be addressed?", "연구의 필요성": "Why does it need addressing (significance)?", "연구 동향": "How are the current existing research?", "연구 방법": "How was the problem be addressed?", "프레임워크 개념": "How was the problem be addressed?", "비교 평가 설계와 가설": "How was the problem be addressed?", "예비 시제품: DC 통합검토 온톨로지": "예비 단계 · 평가 범위 제외", "기대 결과": "What are the expected outcomes of the research?", "연구의 기여": "What are the contributions to the area?"};
const tw = (t, fs) => [...t].reduce((a, ch) => a + (/[\u3131-\uD79D]/.test(ch) ? 1.0 : (ch === ' ' ? 0.33 : 0.55)), 0) * fs / 72 * 1.02;
const bubble = (s, x, y, w = 0.7, h = 0.5) => {
  s.addShape(pres.ShapeType.roundRect, { x, y, w, h, fill: { color: '8E8A84' }, rectRadius: 0.08 });
  s.addShape(pres.ShapeType.rtTriangle, { x: x + 0.12, y: y + h - 0.02, w: 0.16, h: 0.14, fill: { color: '8E8A84' }, flipV: true });
  T(s, '•••', { x, y, w, h, fontSize: 13, bold: true, color: 'FFFFFF', align: 'center', valign: 'middle' }); };
const NOTES = (() => { try { return JSON.parse(require('fs').readFileSync(__dirname + '/kim_notes.json', 'utf8')); } catch (e) { return {}; } })();
const content = (title, notes) => { notes = NOTES[title] || notes; const s = pres.addSlide({ masterName: 'CONTENT' }); s.addText(title, { placeholder: 'title' });
  bubble(s, 0.6, 0.53);
  const sub = SUB[title]; if (sub) T(s, sub, { x: 1.5 + Math.min(tw(title, 30), 9.5) + 0.2, y: 0.62, w: 12.7 - (1.7 + Math.min(tw(title, 30), 9.5)), h: 0.4, fontSize: 12, color: '8C8C8C', valign: 'bottom' });
  if (notes) s.addNotes(notes); return s; };
const card = (s, x, y, w, h, head, body, o = {}) => {
  s.addShape(pres.ShapeType.roundRect, { x, y, w, h, fill: { color: o.fill || C.background2 }, rectRadius: 0.1 });
  T(s, head, { x: x + 0.2, y: y + 0.12, w: w - 0.4, h: o.hh || 0.5, fontSize: o.hs || 18, bold: true, color: o.hc || C.text1, valign: 'middle', align: o.al || 'center' });
  if (body) T(s, body, { x: x + 0.2, y: y + (o.hh || 0.5) + 0.15, w: w - 0.4, h: h - (o.hh || 0.5) - 0.25, fontSize: o.bs || 15, color: o.bc || '555555', valign: 'top', align: o.al || 'center' });
};
const img = (s, f, x, y, w, h) => s.addImage({ path: FIG + f, x, y, w, h, sizing: { type: 'contain', w, h } });
const src = (s, t, y = 6.7) => T(s, t, { x: 0.6, y, w: 12.1, h: 0.28, fontSize: 11, color: C.accent4 });
const bullets = (s, items, x, y, w, h, fs = 16) => s.addText(items.map((t, i) => ({ text: t, options: { bullet: { indent: 18 }, breakLine: i < items.length - 1, paraSpaceAfter: 8 } })), { x, y, w, h, fontSize: fs, color: C.text1, valign: 'top', margin: 0 });

// 1 표지
const tag = (s, t, x, y, w = 0.9) => { s.addShape(pres.ShapeType.roundRect, { x, y, w, h: 0.34, fill: { color: C.accent3 }, rectRadius: 0.06 });
  T(s, t, { x, y, w, h: 0.34, fontSize: 12, bold: true, color: C.background1, align: 'center', valign: 'middle' }); };

// 1 표지
{ const s = pres.addSlide({ masterName: 'COVER' });
  bubble(s, 6.27, 0.9, 0.8, 0.58);
  T(s, '온톨로지 기반 AI 에이전트를 활용한', { x: 0.6, y: 1.75, w: 12.1, h: 0.9, fontSize: 40, bold: true, color: '9A968F', align: 'center', valign: 'middle' });
  T(s, '데이터센터 초기 설계 검토 프레임워크 연구', { x: 0.6, y: 2.6, w: 12.1, h: 0.9, fontSize: 40, bold: true, color: '222222', align: 'center', valign: 'middle' });
  T(s, '실무자가 개발한 검토 Micro-App의 통합과 종합 검토의견서 도출을 중심으로', { x: 0.6, y: 3.8, w: 12.1, h: 0.45, fontSize: 19, color: '333333', align: 'center' });
  T(s, 'A Framework for Early-Stage Data Center Design Review Using an Ontology-Based AI Agent:\nIntegrating Practitioner-Developed Review Micro-Apps to Derive Comprehensive Review Reports', { x: 0.6, y: 4.35, w: 12.1, h: 0.7, fontSize: 13, color: '666666', align: 'center' });
  T(s, '디자인 컴퓨팅 연구계획서 발표', { x: 0.6, y: 5.2, w: 12.1, h: 0.35, fontSize: 13, color: '9A9A9A', align: 'center' });
  s.addShape(pres.ShapeType.line, { x: 0.6, y: 5.75, w: 12.1, h: 0, line: { color: 'C8C8C8', width: 1 } });
  T(s, [{ text: '공학대학원 건축학전공  임상철 (2026160492)', options: { bold: true } }, { text: '     |     ', options: { color: 'BBBBBB' } }, { text: '담당교수 김미정' }, { text: '     |     ', options: { color: 'BBBBBB' } }, { text: '2026년 12월' }], { x: 0.6, y: 6.0, w: 12.1, h: 0.4, fontSize: 13, color: '333333', align: 'center' });
  s.addNotes(NOTES['표지'] || '안녕하십니까.'); }

// 2 연구 동기
{ const s = content('연구 동기', '데이터센터 실무에서 기획·계획설계 단계에는 협력업체와 계약 전이라 전기·설비 검토가 늦고, 건축 규모를 가정으로 정해야 했습니다. 이후 정식 검토 결과가 다르면 전기실, 발전기실, 데이터홀의 규모와 층고가 바뀌었습니다. 그래서 협의하며 메모한 검토 방법을 앱 3종으로 만들어 시범 적용했습니다. 계산은 빨라졌지만, 조건이 바뀔 때 앱 사이의 영향 관계를 해석하는 일은 여전히 설계자의 경험에 남았습니다. 이것이 이번 연구의 출발점입니다.');
  const st = [['협력업체 계약 전\n건축 규모를 가정으로 결정', C.accent5], ['정식 검토 후\n전기실·발전기실·데이터홀\n규모와 층고 변경', C.accent5], ['검토 방법을\n앱 3종으로 개발해\n시범 적용', C.accent4], ['새 문제:\n앱 사이 영향 관계의 해석은\n여전히 설계자의 경험', C.accent3]];
  st.forEach((b, i) => { const x = 0.6 + i * 3.1;
    s.addShape(pres.ShapeType.roundRect, { x, y: 1.75, w: 2.75, h: 2.4, fill: { color: b[1] }, rectRadius: 0.1 });
    T(s, b[0], { x: x + 0.15, y: 1.75, w: 2.45, h: 2.4, fontSize: 16, bold: true, color: C.background1, align: 'center', valign: 'middle' });
    if (i < 3) s.addShape(pres.ShapeType.rightArrow, { x: x + 2.77, y: 2.75, w: 0.3, h: 0.4, fill: { color: C.accent4 } }); });
  T(s, '→  개별 앱의 지식을 연결하고, 종합 검토의견까지 도출하는 방법이 필요', { x: 0.6, y: 4.6, w: 12.1, h: 0.55, fontSize: 22, bold: true, color: C.accent1, align: 'center' });
  const nar = [['문제', '설비 검토 지연 → 설계 변경'], ['해결', '도메인 지식 + AI 바이브 코딩 앱'], ['보완', '지식 이론으로 학술적 보완'], ['목표', '앱의 진화와 통합 지능']];
  nar.forEach((c, i) => { const x = 0.6 + i * 3.1; const last = i === 3;
    s.addShape(pres.ShapeType.roundRect, { x, y: 6.0, w: 2.85, h: 0.6, fill: { color: last ? C.accent3 : C.background2 }, rectRadius: 0.08 });
    T(s, [{ text: c[0] + '  ', options: { bold: true, color: last ? C.accent6 : C.accent1 } }, { text: c[1], options: { bold: true, color: last ? C.background1 : C.text1 } }], { x: x + 0.05, y: 6.0, w: 2.75, h: 0.6, fontSize: 11.5, align: 'center', valign: 'middle' });
    if (i < 3) s.addShape(pres.ShapeType.rightArrow, { x: x + 2.87, y: 6.18, w: 0.2, h: 0.24, fill: { color: C.accent4 } }); });
  T(s, '계산은 빨라졌지만, 수전용량이나 냉각 방식이 바뀔 때 어떤 순서로 무엇을 다시 검토할지는 앱이 알려 주지 않는다', { x: 0.6, y: 5.35, w: 12.1, h: 0.45, fontSize: 15, color: C.accent4, align: 'center' }); }


// 2-1 앱 3종
{ const s = content('출발점: 개발한 검토 앱 3종', '이 연구의 출발점은 제가 직접 개발해 시범 적용 중인 검토 앱 3종입니다. 전력 이중화 앱은 전기실 평면, 데이터홀 단면 앱은 층고와 건물 규모, 발전기실 급·배기 앱은 입면과 층고를 검토합니다. 각 앱은 입력값과 산식을 명시화했지만 서로 연결되어 있지 않아, 한 조건이 바뀔 때 다른 앱의 결과가 어떻게 바뀌는지는 설계자가 직접 판단해야 합니다.');
  const A = [['fig_app1_b_diagram_crop.png', 'A 전력 이중화 검토', '이중화·변압기 → 전기실(평면)', 'power-redundancy-calculator.vercel.app'], ['fig_caseB_crop.png', 'B 데이터홀 단면 검토', '랙·냉각 장비 → 층고·건물 규모', 'datahall-section-check.vercel.app'], ['fig_caseC_crop.png', 'C 발전기실 급·배기 계산', '급·배기 풍량 → 입면·층고', 'generator-calc.vercel.app']];
  A.forEach((c, i) => { const x = 0.6 + i * 4.1;
    s.addShape(pres.ShapeType.rect, { x, y: 1.5, w: 3.9, h: 2.75, fill: { color: 'F4F4F4' }, line: { color: 'D4D4D4', width: 0.75 } });
    img(s, c[0], x + 0.05, 1.55, 3.8, 2.65);
    T(s, c[1], { x, y: 4.35, w: 3.9, h: 0.4, fontSize: 16, bold: true, color: C.text1, align: 'center' });
    T(s, c[2], { x, y: 4.72, w: 3.9, h: 0.32, fontSize: 13, color: C.accent4, align: 'center' });
    T(s, [{ text: c[3], options: { hyperlink: { url: 'https://' + c[3] }, color: '3A3836', underline: true } }], { x, y: 5.04, w: 3.9, h: 0.28, fontSize: 11, align: 'center' }); });
  const H = (t) => ({ text: t, options: { bold: true, fill: { color: 'D9D9D9' }, color: '222222', align: 'center' } });
  s.addTable([[H('명시화된 지식'), H('연결되지 않은 지식')], [{ text: '선언적(입력값·기준), 절차적(산식·계산 순서): 앱마다 구현', options: { align: 'center' } }, { text: '상황적(앱 사이 영향 관계), 전략적(검토 순서·종합 판단): 설계자가 해석', options: { align: 'center', bold: true, color: '5E5A55' } }]],
    { x: 0.6, y: 5.45, w: 12.1, colW: [6.05, 6.05], fontSize: 13, color: '333333', valign: 'middle', border: { type: 'solid', pt: 0.75, color: 'BFBFBF' }, rowH: 0.45 });
  src(s, '자료: 저자 개발 앱 실행 화면, 2026.11 (시범 적용 단계)'); }
// 2-2 공간구성과 앱의 검토 위치
{ const s = content('데이터센터 공간구성과 앱의 위치', '');
  img(s, 'fig_2_1_space.png', 0.6, 1.5, 12.1, 3.6);
  const r = [['A 전력 이중화', '서포팅 인프라 · 전기실 평면'], ['B 데이터홀 단면', '볼륨(층고) · 건물 규모'], ['C 발전기실 급·배기', '서포팅 인프라 · 입면과 층고']];
  r.forEach((c, i) => { const x = 0.6 + i * 4.1;
    s.addShape(pres.ShapeType.roundRect, { x, y: 5.3, w: 3.9, h: 0.75, fill: { color: C.background2 }, rectRadius: 0.08 });
    T(s, [{ text: c[0], options: { bold: true, color: C.text1, breakLine: true, align: 'center' } }, { text: c[1], options: { color: '555555', align: 'center' } }], { x: x + 0.1, y: 5.3, w: 3.7, h: 0.75, fontSize: 13, align: 'center', valign: 'middle' }); });
  src(s, '자료: 이명진(2021)의 그림 1을 참고하여 재구성, 면적 비율은 김재성·이원재(2018)', 6.4); }
// 3-1 분석틀과 예비 점검 (SECI)
{ const s = content('분석틀과 예비 점검', '');
  const H = (t) => ({ text: t, options: { bold: true, fill: { color: 'D9D9D9' }, color: '222222', align: 'center' } });
  const hdr = [H('SECI 단계'), H('지식 변환'), H('세부 요소'), H('예비 점검 결과')];
  const rows = [
    ['공동화', '암묵지 → 암묵지', '협력업체 협의, 실무 경험(기술 항목)', '앱 3종 모두 협의와 실무 경험에서 출발(판정 제외)'],
    ['표출화', '암묵지 → 형식지', '전문 검토 영역, 변수·단위 입력, 산식·규칙 근거, 근거·가정 표시, 출력·공간 표현', '근거·가정 표시는 A 부분 충족, B 미흡, C 충족, 나머지는 모두 충족'],
    ['연결화', '형식지 → 형식지', '문서-코드 일치, 기준 사례 시험, 자체 점검, 지식 원본 관리', '문서-코드 일치 B·C, 기준 사례 시험 모두, 지식 원본 관리 A·B 부분 충족 · 앱 사이의 결합은 없음'],
    ['내면화', '형식지 → 암묵지', '배포·접근, 의견 수집·처리', '배포·접근은 모두 충족, 의견 수집·처리는 A·B 부분 충족, C 미흡']].map((r) => r.map((c, k) => ({ text: c, options: { align: k < 2 ? 'center' : 'left', bold: k === 0 } })));
  rows.unshift(hdr);
  s.addTable(rows, { x: 0.6, y: 1.5, w: 12.1, colW: [1.4, 2.0, 4.3, 4.4], fontSize: 12, color: '333333', valign: 'middle', border: { type: 'solid', pt: 0.75, color: 'BFBFBF' }, rowH: [0.4, 0.55, 0.72, 0.72, 0.55] });
  const j = [['판정', '충족 · 부분 충족 · 미흡, 판정마다 근거 기록'], ['검증', '연구자 예비 점검 → 본 연구에서 실무 전문가 검증']];
  j.forEach((c, i) => { const x = 0.6 + i * 6.15;
    s.addShape(pres.ShapeType.roundRect, { x, y: 4.65, w: 5.95, h: 0.55, fill: { color: C.background2 }, rectRadius: 0.08 });
    T(s, [{ text: c[0] + '  ', options: { bold: true, color: C.accent1 } }, { text: c[1] }], { x: x + 0.15, y: 4.65, w: 5.65, h: 0.55, fontSize: 13.5, color: C.text1, valign: 'middle', align: 'center' }); });
  card(s, 0.6, 5.35, 12.1, 0.95, '발견: 연결화가 각 앱 안에서만 이루어지고, 앱 사이의 지식은 결합되지 않음 → 연구 문제', '', { fill: 'F7F7F7', hs: 16, hh: 0.7, hc: C.accent1 });
  src(s, '자료: Nonaka & Takeuchi(1995)의 SECI 모형을 참고하여 재구성 · 2026.11 버전, 연구자 예비 점검(점수로 합산하지 않고 단계별 발견 사항으로 정리)', 6.45); }

// 3 연구 문제
{ const s = content('연구 문제', '설계 지식은 선언적, 절차적, 상황적, 전략적 지식으로 구분됩니다. 제가 만든 앱은 입력값과 기준, 산식과 계산 순서는 명시화했지만, 조건과 연결 관계, 검토 순서와 판단은 앱 사이에서 연결되지 않습니다. 이를 세 가지 연구 질문으로 다룹니다.');
  const k = [['선언적', '입력값·기준', true], ['절차적', '산식·계산 순서', true], ['상황적', '조건과 연결 관계', false], ['전략적', '검토 순서와 판단', false]];
  k.forEach((c, i) => { const x = 0.6 + i * 3.1;
    card(s, x, 1.55, 2.85, 1.45, c[0], c[1], { fill: c[2] ? C.background2 : 'F7F7F7', hs: 19, bs: 15, hc: c[2] ? C.text1 : C.accent1 }); });
  T(s, '앱으로 명시화됨', { x: 0.6, y: 3.05, w: 5.95, h: 0.35, fontSize: 13, color: C.accent4, align: 'center' });
  T(s, '앱 사이에서 연결되지 않음 → 설계자가 직접 해석', { x: 6.8, y: 3.05, w: 5.9, h: 0.35, fontSize: 13, bold: true, color: C.accent1, align: 'center' });
  const q = [['RQ1', '개별 검토 앱의 지식을 온톨로지로 통합하면 설비·공간 사이의 상황적 지식(영향 관계)을 어떻게 표현할 수 있는가?'],
    ['RQ2', 'LLM 기반 AI 에이전트가 앱과 온톨로지를 호출하여 근거와 산식이 담긴 종합 검토의견을 도출할 수 있는가?'],
    ['RQ3', '이 방식은 수작업 검토나 앱만 쓰는 방식에 비해 요건 입력, 과정·결과 정합성, 근거·산식 적합성, 소요 시간, 변경 대응속도에서 어떤 차이를 보이는가?']];
  q.forEach((c, i) => { const y = 3.65 + i * 0.95; tag(s, c[0], 0.6, y + 0.17);
    T(s, c[1], { x: 1.7, y, w: 11.0, h: 0.75, fontSize: 16, color: C.text1, valign: 'middle' }); });
  src(s, '지식 유형: de Jong & Ferguson-Hessler(1996), 이병수(2016)'); }

// 4 필요성
{ const s = content('연구의 필요성', '초기 계획설계의 결정은 건물 성능과 생애주기 비용에 가장 큰 영향을 줍니다. 데이터센터는 서버 공간과 기계·전기실 면적이 약 1대1이어서 초기 가정이 달라지면 건축 규모가 함께 바뀝니다. 전력 수요도 2030년까지 두 배 이상 늘 전망입니다. 그런데 지금은 경험, 유사 사례, 협력업체의 비공식 협조에 기대고 있어 일관성과 근거를 확인하기 어렵습니다.');
  const w = [['초기 결정의 영향이 가장 큼', '건물 성능과 생애주기 비용', 'Bragança et al.(2014)'], ['서버 공간 : 기계·전기실\n≈ 1 : 1', '초기 가정이 바뀌면\n건축 규모와 계획도 바뀜', '김재성·이원재(2018)'], ['데이터센터 전력 수요\n2030년까지 2배 이상', '초기 검토의 정확성과\n신속성 요구 증가', 'IEA(2025)']];
  w.forEach((c, i) => { const x = 0.6 + i * 4.1;
    s.addShape(pres.ShapeType.roundRect, { x, y: 1.6, w: 3.9, h: 2.9, fill: { color: C.accent5 }, rectRadius: 0.1 });
    T(s, c[0], { x: x + 0.2, y: 1.75, w: 3.5, h: 1.1, fontSize: 19, bold: true, color: C.background1, valign: 'middle', align: 'center' });
    T(s, c[1], { x: x + 0.2, y: 2.9, w: 3.5, h: 0.9, fontSize: 15, color: C.background1, valign: 'middle', align: 'center' });
    T(s, c[2], { x: x + 0.2, y: 3.95, w: 3.5, h: 0.35, fontSize: 12, color: C.accent6, align: 'center' }); });
  card(s, 0.6, 4.85, 12.1, 1.5, '기획설계가 부정확하면', '사업 진행 여부를 잘못 판단 · 초기 기획과의 간극으로 예상치 못한 설계 변경과 사업비 증가\n지금은 경험·유사 사례·비공식 협조에 의존 → 검토의 일관성과 근거를 확인하기 어려움', { fill: 'F7F7F7', hs: 18, bs: 16, hc: C.accent1 }); }

// 5 연구 동향
{ const s = content('연구 동향', '선행연구는 설계 지식의 구조화, AI 대안 생성, LLM과 온톨로지·에이전트, 데이터센터 공간구성과 냉각의 네 방향으로 이루어져 왔습니다. 다만 설비 용량의 산정을 공간 영향 검토로 잇고, 실무자가 만든 계산 도구를 온톨로지와 에이전트로 통합하는 연구는 확인되지 않았습니다.');
  const H = (t) => ({ text: t, options: { bold: true, fill: { color: 'D9D9D9' }, color: '222222', align: 'center' } });
  const rows = [[H('방향'), H('선행연구'), H('주요 내용'), H('본 연구와의 차이')],
    ['설계 지식 구조화', '이병수 외(2016), 이용주(2020)', '규모 검토 지식의 BIM 시스템화, 전문가 시스템 기반 친환경 설계지원', '건축 내부 지식 중심, 설비 연계는 다루지 않음'],
    ['AI 대안 생성', '김혜정 외(2019)', 'AI 기반 디자인 대안 생성', '형태 대안 중심, 설비·공간 영향 검토는 대상 아님'],
    ['LLM·온톨로지·에이전트', 'Chen et al.(2024), Dong et al.(2025)', '온톨로지 결합 법규 검토 자동화, BIM 코디네이터를 대신하는 다중 에이전트', '규정 해석·BIM 조작 중심, 계산 도구 연동과 설비 용량 산정은 다루지 않음'],
    ['데이터센터 공간·냉각', '김재성·이원재(2018), 이명진(2021), Cai & Gou(2026)', '실 프로그램·공간구성, 냉각 전략 종합', '용량 산정과 조건 변경 검토 방법은 제시하지 않음']];
  s.addTable(rows, { x: 0.6, y: 1.55, w: 12.1, colW: [2.2, 2.9, 3.6, 3.4], fontSize: 13, color: '333333', valign: 'middle', border: { type: 'solid', pt: 0.75, color: 'BFBFBF' }, rowH: 0.75 });
  T(s, [{ text: '연구 공백  ', options: { bold: true, color: C.accent1 } }, { text: '설비 용량 산정 → 공간 영향 검토를 잇고, 실무자가 만든 계산 도구를 온톨로지·에이전트로 통합하는 연구는 확인되지 않음' }], { x: 0.6, y: 5.6, w: 12.1, h: 0.7, fontSize: 17, color: C.text1 }); }

// 5-1 DSRM 6단계 연구 프레임워크 (연구 과정도)
{ const s = content('연구 프레임워크: DSRM 6단계', '');
  img(s, 'fig_dsrm_process.png', 0.6, 1.45, 12.1, 4.5);
  const roles = [['절차', 'DSRM (Peffers et al., 2007)'], ['분석틀', 'SECI 4단계 (Nonaka & Takeuchi, 1995)'], ['진단·제언', '지식 4유형 (de Jong & Ferguson-Hessler, 1996)']];
  roles.forEach((c, i) => { const x = 0.6 + i * 4.1;
    s.addShape(pres.ShapeType.roundRect, { x, y: 6.0, w: 3.9, h: 0.45, fill: { color: C.accent5 }, rectRadius: 0.06 });
    T(s, [{ text: c[0] + '  ', options: { bold: true, color: C.accent6 } }, { text: c[1], options: { color: C.background1 } }], { x: x + 0.05, y: 6.0, w: 3.8, h: 0.45, fontSize: 10, align: 'center', valign: 'middle' }); });
  src(s, '<그림 3> 연구 과정 · 자료: Peffers et al.(2007)의 DSRM 6단계를 참고하여 재구성', 6.55); }

// 6 연구 방법
{ const s = content('연구 방법', '설계과학연구 절차에 따라 네 단계로 진행합니다. 1단계는 앱 3종의 지식 원본을 정리하고 계산을 API로 만드는 것, 2단계는 경량 온톨로지 구축, 3단계는 AI 에이전트 구성, 4단계는 비교 평가입니다. RQ1은 1·2단계, RQ2는 3단계, RQ3은 4단계에서 다룹니다.');
  T(s, '도메인 지식(분야별 전문가 협의) → 바이브 코딩 앱의 정량 결과 → 지식 이론으로 검증·통합  ·  DSRM의 설계·개발과 평가를 구체화', { x: 0.6, y: 1.45, w: 12.1, h: 0.4, fontSize: 14, color: C.accent4 });
  const st = [['1단계\n앱 통합과 지식 원본 정리', '입력값·산식·기준값·출처를 지식 문서로 단일화, 계산 함수 API화, 근거 수준(확인·가정) 기록', 'RQ1'],
    ['2단계\n경량 온톨로지 구축', '가정·시스템·계산 결과·공간·제약·근거·결정 개념 정의, LLM 후보 생성 → 연구자·전문가 승인, SPARQL·SHACL로 검증', 'RQ1'],
    ['3단계\nAI 에이전트 구성', '입력 누락 확인, 앱을 도구로 호출, 계산은 앱·관계는 온톨로지·설명은 LLM, 검토의견서 산출', 'RQ2'],
    ['4단계\n비교 평가', '수작업(A) · LLM+앱(B) · LLM+앱+온톨로지(C) 비교, 요건 입력·정합성·근거·산식 적합성·소요 시간·변경 대응속도', 'RQ3']];
  st.forEach((c, i) => { const x = 0.6 + i * 3.1;
    s.addShape(pres.ShapeType.roundRect, { x, y: 2.0, w: 2.85, h: 3.6, fill: { color: i === 3 ? 'F7F7F7' : C.background2 }, rectRadius: 0.1 });
    T(s, c[0], { x: x + 0.15, y: 2.1, w: 2.55, h: 0.85, fontSize: 17, bold: true, color: C.text1, align: 'center', valign: 'middle' });
    T(s, c[1], { x: x + 0.2, y: 2.95, w: 2.45, h: 2.1, fontSize: 13, color: '555555', valign: 'top' });
    tag(s, c[2], x + 0.97, 5.12);
    if (i < 3) s.addShape(pres.ShapeType.rightArrow, { x: x + 2.87, y: 3.6, w: 0.22, h: 0.36, fill: { color: C.accent4 } }); });
  s.addShape(pres.ShapeType.roundRect, { x: 0.6, y: 5.75, w: 12.1, h: 0.75, fill: { color: C.accent5 }, rectRadius: 0.08 });
  T(s, [{ text: '지식 이론 검증  ', options: { bold: true, color: C.accent6 } }, { text: 'SECI 점검표 → 실무 전문가 2~3인 각자 판정·근거 → 엇갈리면 협의 → 단계별 발견 사항(점수 없음) → 다음 개선 → 실제 프로젝트 시범 적용', options: { color: C.background1 } }], { x: 0.75, y: 5.75, w: 11.8, h: 0.75, fontSize: 12.5, valign: 'middle', align: 'center' }); }

// 7 프레임워크
{ const s = content('프레임워크 개념', '프레임워크는 설계 조건 입력, AI 에이전트, 전문 계산 도구, 검토의견서로 이어집니다. 숫자는 앱이 계산하고, 관계는 온톨로지가 조회하며, LLM은 결과를 확인된 사실, 가정에 의존한 추정, 미확정 사항으로 나누어 설명합니다. 온톨로지 관계만으로 수치 결론을 내지 않게 하고, 근거 없이 단정한 답은 오답으로 분류합니다.');
  img(s, 'fig_5_1_agent_rq.png', 0.6, 1.5, 12.1, 3.84);
  const r = [['계산', '전문 계산 도구(앱)'], ['관계', '경량 온톨로지'], ['설명', 'LLM: 확인된 사실 / 가정에 의존한 추정 / 미확정 사항']];
  r.forEach((c, i) => { const x = 0.6 + [0, 3.1, 6.2][i]; const w = i === 2 ? 5.9 : 2.85;
    s.addShape(pres.ShapeType.roundRect, { x, y: 5.5, w, h: 0.6, fill: { color: C.background2 }, rectRadius: 0.08 });
    T(s, [{ text: c[0] + '  ', options: { bold: true, color: C.accent1 } }, { text: c[1] }], { x: x + 0.15, y: 5.5, w: w - 0.3, h: 0.6, fontSize: 15, color: C.text1, valign: 'middle', align: 'center' }); });
  src(s, '온톨로지 기반 AI 에이전트 프레임워크의 개념 (자료: 저자 작성)  ·  근거 없이 단정한 답변은 오답으로 분류', 6.35); }


// 8-1 예비 시제품
{ const s = content('예비 시제품: DC 통합검토 온톨로지', '예비 단계로 임시 시제품을 만들어 도구 호출이 동작하는 수준까지 확인했습니다. 왼쪽은 구조입니다. 계산은 계산 앱에서, 확정된 기준은 온톨로지에서, 참고 문장은 서재에서 가져오고, 지식은 후보, 자동 검사, 사람의 승인을 거쳐야 반영됩니다. 오른쪽은 실행 예시입니다. 수전용량 80MW, IT 45MW, 데이터홀 15MW 3개소 조건으로 발전기와 공냉식 냉동기 구성을 물었더니, 에이전트가 전력 이중화 앱과 설비 용량계산 앱을 호출해 홀당 필요 발전용량 23.93MW 같은 수치를 앱 계산값으로 제시하고, 각 근거 앱으로 가는 링크를 붙였습니다. 이 질의는 가상 조건이며, 이 화면은 동작 확인용 예시일 뿐 평가 결과가 아닙니다. 검토의견서의 품질은 아직 검증하지 않았습니다.');
  img(s, 'fig_proto_overview.png', 0.6, 1.5, 4.3, 3.6);
  img(s, 'fig_proto_run.png', 5.1, 1.5, 7.6, 3.6);
  T(s, '구조: 계산은 앱, 확정 지식은 온톨로지, 참고 원문은 서재', { x: 0.6, y: 5.15, w: 4.3, h: 0.5, fontSize: 12, color: C.accent4, align: 'center' });
  T(s, '실행 예시: 가상 조건 질의 → 앱 호출 → 계산값·근거 링크가 붙은 검토 답변', { x: 5.1, y: 5.15, w: 7.6, h: 0.5, fontSize: 12, color: C.accent4, align: 'center' });
  card(s, 0.6, 5.8, 12.1, 0.8, '임시 시제품(JSON 기반) · 도구 호출 동작까지 확인 · 평가 범위 제외 · OWL/RDF·SHACL 구현은 본 연구에서 수행', '', { fill: 'F7F7F7', hs: 14, hh: 0.5, hc: C.accent1 });
  src(s, '자료: 저자 개발 시제품의 운영 안내서와 실행 화면(가상 조건 질의), 2026.12', 6.68);
  T(s, [{ text: '시제품 주소: ', options: { color: C.accent4 } }, { text: 'dc-infra-ontolog.vercel.app', options: { hyperlink: { url: 'https://dc-infra-ontolog.vercel.app' }, color: '3A3836', underline: true } }], { x: 7.7, y: 6.68, w: 5.0, h: 0.28, fontSize: 11, align: 'right' }); }
// 8-2 온톨로지 기록 예
{ const s = content('예비 시제품: 온톨로지에 적힌 지식', '');
  s.addShape(pres.ShapeType.rect, { x: 0.6, y: 1.5, w: 6.6, h: 4.15, fill: { color: 'FFFFFF' }, line: { color: 'D4D4D4', width: 0.75 } });
  img(s, 'fig_onto_example_crop.png', 0.65, 1.55, 6.5, 4.05);
  const r = [['종류(클래스)', '프로젝트, 시나리오, 발전기, 냉동기, 리스크, 공식, 기준값'], ['연결(관계)', '시나리오를 가진다, 설비를 가진다, ~에 영향을 준다'], ['한계 규칙(제약)', '단위용량 상한 같은 설계 원칙을 AI가 스스로 검사'], ['근거(출처)', '모든 항목에 출처 문서와 쪽수를 붙임']];
  r.forEach((c, i) => { const y = 1.5 + i * 1.07;
    s.addShape(pres.ShapeType.roundRect, { x: 7.45, y, w: 5.25, h: 0.95, fill: { color: C.background2 }, rectRadius: 0.06 });
    T(s, [{ text: c[0], options: { bold: true, color: C.accent1, breakLine: true } }, { text: c[1], options: { color: C.text1 } }], { x: 7.6, y, w: 4.95, h: 0.95, fontSize: 13, valign: 'middle' }); });
  card(s, 0.6, 5.85, 12.1, 0.6, '지식 반영: 후보 → 자동 검사 → 사람의 승인 → 반영  ·  숫자는 앱 계산 결과만 사용  ·  JSON 기반 임시 시제품(평가 범위 제외)', '', { fill: 'F7F7F7', hs: 13, hh: 0.36, hc: C.accent1 });
  src(s, '자료: 저자 개발 시제품 운영 안내서의 온톨로지 기록 예(수치는 예시, 프로젝트명은 별칭), 2026.12', 6.55); }

// 8 비교 평가
{ const s = content('비교 평가 설계와 가설', '평가는 실제 데이터센터 시나리오인 수전용량 증설과 냉각 방식 변경에서 세 조건을 비교합니다. B와 C는 계산 엔진과 참고 자료 접근을 같게 해서 온톨로지의 효과만 분리합니다. 평가자는 건축 실무자와 분야별 전문가이고, 같은 평가자가 세 조건의 검토 프로세스를 보고 의견을 제시합니다. 다섯 가지 지표로 평가하고, 가설은 세 가지입니다.');
  const c3 = [['A', '수작업 + 자료 검색'], ['B', 'LLM + 앱 연동\n(온톨로지 없음)'], ['C', 'LLM + 앱 + 온톨로지']];
  T(s, '시나리오: 수전용량 증설, 냉각 방식 변경  ·  B·C의 계산 엔진과 참고 자료 접근 조건은 동일', { x: 0.6, y: 1.45, w: 12.1, h: 0.4, fontSize: 15, color: C.accent4 });
  c3.forEach((c, i) => card(s, 0.6 + i * 2.55, 2.0, 2.35, 1.9, '조건 ' + c[0], c[1], { fill: i === 2 ? C.accent2 : C.background2, hs: 18, bs: 15 }));
  card(s, 8.4, 2.0, 4.3, 1.9, '측정 지표', '요건 입력 · 과정·결과 정합성\n근거·산식 적합성 · 소요 시간\n변경 대응속도', { fill: 'F7F7F7', hs: 18, bs: 15, hc: C.accent1 });
  const h = [['H1', 'B와 C가 A보다 요건 입력이 명확하고 소요 시간·변경 대응속도가 우수하다'], ['H2', 'C가 B보다 종합결론 소요 시간이 짧고 과정·결과 정합성이 높다'], ['H3', 'C가 A보다 근거·산식 적합성이 높고 정량 검토로 신속히 공간을 산정한다']];
  h.forEach((c, i) => { const y = 4.2 + i * 0.6; tag(s, c[0], 0.6, y + 0.08, 0.8);
    T(s, c[1], { x: 1.6, y, w: 11.1, h: 0.5, fontSize: 16, color: C.text1, valign: 'middle' }); });
  T(s, '평가자: 건축 실무자·분야별 전문가가 세 조건의 검토 프로세스를 보고 의견 제시  ·  분석: 반복 사용과 의견 취합, 수정 반영, 하나의 비교 그래프', { x: 0.6, y: 6.1, w: 12.1, h: 0.4, fontSize: 13, color: C.accent4 }); }

// 9 기대 결과
{ const s = content('기대 결과', '산출물은 네 가지입니다. 앱 3종의 통합 지식 문서, 설비와 공간의 관계를 담은 경량 온톨로지 스키마, 앱을 호출하는 AI 에이전트 프로토타입, 그리고 근거와 산식, 가정, 미확정 사항이 구분된 추적형 검토의견서 양식입니다. 유의한 차이가 나오지 않더라도 한계와 개선 방향의 근거로 분석하겠습니다.');
  const o = [['통합 지식 문서', '앱 3종의 지식 사전'], ['경량 온톨로지 스키마', '설비·공간 관계'], ['AI 에이전트 프로토타입', '앱과 온톨로지를 호출'], ['추적형 검토의견서 양식', '근거·산식·가정·\n미확정 사항 구분']];
  o.forEach((c, i) => { const x = 0.6 + i * 3.1;
    s.addShape(pres.ShapeType.ellipse, { x: x + 1.0, y: 1.65, w: 0.85, h: 0.85, fill: { color: C.accent1 } });
    T(s, String(i + 1), { x: x + 1.0, y: 1.65, w: 0.85, h: 0.85, fontSize: 26, bold: true, color: C.background1, align: 'center', valign: 'middle' });
    card(s, x, 2.75, 2.85, 2.0, c[0], c[1], { hs: 17, bs: 15, hh: 0.8 }); });
  card(s, 0.6, 5.1, 12.1, 1.3, '기대하는 흐름', '전문가 검증으로 보완한 앱 재배포 → 온톨로지·에이전트로 통합해 설계 검토에 반영 → 종합 검토의견서 자동 작성, 설계 시스템 개선\n비교 평가: 온톨로지 결합 시 정합성·근거 적합성·소요 시간·변경 대응속도 개선 기대 (차이가 없어도 개선 근거로 분석)', { fill: 'F7F7F7', hs: 17, bs: 15, hc: C.accent1 }); }

// 10 기여
{ const s = content('연구의 기여', '학문적으로는 실무자가 생성형 AI로 만든 도구의 지식을 선언적·절차적 단계에서 상황적·전략적 단계로 확장하는 통합 모델과, 계산·관계·설명을 나누어 맡기는 하이브리드 구조의 검증 방법을 제안합니다. 실무적으로는 협력업체 검토 전에도 근거 있는 종합 검토가 가능해져 설계 변경 위험을 줄이고, 개인의 경험을 조직의 자산으로 남길 수 있습니다. 다만 데이터센터 한 분야와 제가 만든 앱을 대상으로 하므로 일반화에는 한계가 있습니다.');
  card(s, 0.6, 1.55, 5.9, 3.2, '학문적 기여', '첫째, 실무자가 생성형 AI로 개발한 도구의 지식을\n선언적·절차적 → 상황적·전략적으로 확장하는 통합 모델\n\n둘째, 계산(결정론적 도구)·관계(온톨로지)·설명(LLM)을\n나눈 하이브리드 구조의 검증 방법', { hs: 20, bs: 15, al: 'left' });
  card(s, 6.8, 1.55, 5.9, 3.2, '실무적 기여', '전력·설비 규모 검토의 자동화\n→ 막대한 자본이 드는 사업의 초기 판단\n   (사업성의 바탕)을 더 정확하고 신속하게\n\n협력업체 검토 전에도 근거 있는 종합 검토\n→ 설계 변경 위험 감소, 검토 지식의 조직 자산화', { hs: 20, bs: 15, al: 'left' });
  card(s, 0.6, 5.0, 12.1, 1.35, '확장과 한계', '다른 용도의 건물에도 이 방식을 응용해 설계 시스템 개선 가능 · 다만 데이터센터 한 분야와 연구자가 개발한 앱이 대상이므로 일반화는 후속 연구', { fill: 'F7F7F7', hs: 17, bs: 15, hc: C.accent1 }); }

// 11 참고문헌
{ const s = content('참고문헌', '참고문헌은 14편입니다. 감사합니다.');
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
