const pptxgen = require('pptxgenjs');
const fs = require('fs');
const path = require('path');

// ---------- palette ----------
const C = {
  orange: 'F2994A',
  orangeDark: 'D9782E',
  navy: '1F2A44',
  navySoft: '2E3B59',
  teal: '3DB9A4',
  tealSoft: 'BFE9E0',
  orangeSoft: 'FBE3CC',
  white: 'FFFFFF',
  gray: 'F5F5F5',
  textMuted: '6B7280',
};

const FONT_HEAD = 'Century Schoolbook';
const FONT_BODY = 'Calibri';

function icon(name, color) {
  const p = path.join(__dirname, 'icons', `${name}_${color}.png`);
  return 'image/png;base64,' + fs.readFileSync(p).toString('base64');
}

// simple deterministic "organic" circle cluster for hand-made feel
function circleCluster(slide, opts) {
  const { cx, cy, colors, seed = 1 } = opts;
  const rnd = (n) => {
    const x = Math.sin(seed * 999 + n * 37.13) * 10000;
    return x - Math.floor(x);
  };
  const specs = [
    { dx: 0, dy: 0, r: 1.1 },
    { dx: 0.85, dy: -0.6, r: 0.55 },
    { dx: -0.75, dy: 0.65, r: 0.4 },
    { dx: 0.55, dy: 0.95, r: 0.3 },
  ];
  specs.forEach((s, i) => {
    slide.addShape('ellipse', {
      x: cx + s.dx - s.r,
      y: cy + s.dy - s.r,
      w: s.r * 2,
      h: s.r * 2,
      fill: { color: colors[i % colors.length], transparency: i === 0 ? 0 : 15 },
      line: { type: 'none' },
    });
  });
}

async function main() {
  const pres = new pptxgen();
  pres.layout = 'LAYOUT_WIDE'; // 13.3 x 7.5
  pres.author = 'Education Template';
  pres.company = '';
  pres.title = '교육용 프레젠테이션 템플릿';

  const W = 13.333, H = 7.5;

  // ================= 1. TITLE SLIDE =================
  {
    const s = pres.addSlide();
    s.background = { color: C.navy };

    circleCluster(s, { cx: 11.6, cy: 1.3, colors: [C.orange, C.teal, C.orange, C.teal], seed: 1 });
    circleCluster(s, { cx: 1.1, cy: 6.5, colors: [C.orangeDark, C.navySoft], seed: 2 });

    s.addShape('roundRect', {
      x: 0.7, y: 0.7, w: 2.55, h: 0.5, rectRadius: 0.25,
      fill: { color: C.orange }, line: { type: 'none' },
    });
    s.addText('교육자료 · EDUCATION', {
      x: 0.7, y: 0.7, w: 2.55, h: 0.5, fontFace: FONT_BODY, fontSize: 11.5, bold: true,
      color: C.white, align: 'center', valign: 'middle', charSpacing: 1, margin: 0,
    });

    s.addText('배움이 즐거워지는 순간', {
      x: 0.7, y: 2.55, w: 9.8, h: 1.5, fontFace: FONT_HEAD, fontSize: 44, bold: true,
      color: C.white, align: 'left', valign: 'top', margin: 0, lineSpacingMultiple: 1.05,
    });
    s.addText('초등 교사를 위한 밝은 톤 수업자료 템플릿', {
      x: 0.7, y: 3.75, w: 9, h: 0.6, fontFace: FONT_BODY, fontSize: 18,
      color: C.tealSoft, align: 'left', margin: 0,
    });

    s.addShape('line', {
      x: 0.7, y: 6.55, w: 3.4, h: 0, line: { color: C.navySoft, width: 1 },
    });
    s.addText('2026년 2학기 · 창의융합 수업 설계', {
      x: 0.7, y: 6.65, w: 6, h: 0.4, fontFace: FONT_BODY, fontSize: 12,
      color: C.textMuted, align: 'left', margin: 0,
    });
  }

  // ================= 2. LEARNING OBJECTIVES =================
  {
    const s = pres.addSlide();
    s.background = { color: C.white };

    s.addText('이 시간에 배울 내용', {
      x: 0.7, y: 0.55, w: 5.5, h: 0.7, fontFace: FONT_HEAD, fontSize: 30, bold: true,
      color: C.navy, margin: 0,
    });
    s.addText('학습목표 3가지를 함께 확인해볼까요?', {
      x: 0.7, y: 1.2, w: 6, h: 0.45, fontFace: FONT_BODY, fontSize: 14,
      color: C.textMuted, margin: 0,
    });

    const items = [
      { ic: 'book', c: 'orange', t: '개념 이해하기', d: '오늘 배울 핵심 개념과 용어를 예시와 함께 정리합니다.' },
      { ic: 'chat', c: 'teal', t: '함께 이야기 나누기', d: '모둠 토의를 통해 서로 다른 생각을 비교해봅니다.' },
      { ic: 'target', c: 'orange', t: '스스로 적용해보기', d: '배운 내용을 활동지에 직접 적용하며 확인합니다.' },
    ];
    let y = 2.15;
    items.forEach((it, i) => {
      s.addImage({ data: icon(it.ic, 'white'), x: 0.8, y: y + 0.12, w: 0.5, h: 0.5 });
      s.addShape('ellipse', {
        x: 0.7, y: y, w: 0.75, h: 0.75,
        fill: { color: it.c === 'orange' ? C.orange : C.teal }, line: { type: 'none' },
      });
      s.addImage({ data: icon(it.ic, 'white'), x: 0.885, y: y + 0.185, w: 0.38, h: 0.38 });
      s.addText(it.t, {
        x: 1.75, y: y - 0.03, w: 8.5, h: 0.4, fontFace: FONT_HEAD, fontSize: 18, bold: true,
        color: C.navy, margin: 0,
      });
      s.addText(it.d, {
        x: 1.75, y: y + 0.36, w: 8.2, h: 0.5, fontFace: FONT_BODY, fontSize: 13,
        color: C.textMuted, margin: 0,
      });
      y += 1.35;
    });

    // right side decorative image block instead of stripe
    s.addShape('roundRect', {
      x: 10.35, y: 2.1, w: 2.3, h: 4.6, rectRadius: 0.18,
      fill: { color: C.orangeSoft }, line: { type: 'none' },
    });
    s.addImage({ data: icon('award', 'orange'), x: 11.1, y: 3.9, w: 0.8, h: 0.8 });
    s.addText('오늘의 목표', {
      x: 10.35, y: 5.0, w: 2.3, h: 0.4, fontFace: FONT_BODY, fontSize: 12, bold: true,
      color: C.orangeDark, align: 'center', margin: 0,
    });
    s.addText('"설명할 수 있으면\n진짜 아는 것"', {
      x: 10.5, y: 5.4, w: 2.0, h: 1.0, fontFace: FONT_HEAD, fontSize: 13, italic: true,
      color: C.navy, align: 'center', margin: 0, lineSpacingMultiple: 1.15,
    });
  }

  // ================= 3. SECTION DIVIDER =================
  {
    const s = pres.addSlide();
    s.background = { color: C.navy };
    circleCluster(s, { cx: 12.2, cy: 6.3, colors: [C.teal, C.orange], seed: 3 });

    s.addText('01', {
      x: 0.6, y: 1.6, w: 4.5, h: 2.2, fontFace: FONT_HEAD, fontSize: 130, bold: true,
      color: C.navySoft, margin: 0,
    });
    s.addShape('roundRect', {
      x: 0.75, y: 3.85, w: 1.5, h: 0.42, rectRadius: 0.21,
      fill: { color: C.teal }, line: { type: 'none' },
    });
    s.addText('개념 이해', {
      x: 0.75, y: 3.85, w: 1.5, h: 0.42, fontFace: FONT_BODY, fontSize: 12, bold: true,
      color: C.navy, align: 'center', valign: 'middle', margin: 0,
    });
    s.addText('광합성이란 무엇일까요?', {
      x: 0.75, y: 4.4, w: 9.5, h: 1.0, fontFace: FONT_HEAD, fontSize: 34, bold: true,
      color: C.white, margin: 0,
    });
    s.addText('식물이 빛 에너지를 이용해 스스로 양분을 만드는 과정', {
      x: 0.75, y: 5.2, w: 8.5, h: 0.5, fontFace: FONT_BODY, fontSize: 15,
      color: C.tealSoft, margin: 0,
    });
  }

  // ================= 4. CONTENT: TEXT + VISUAL BLOCK =================
  {
    const s = pres.addSlide();
    s.background = { color: C.white };

    s.addText('광합성의 3가지 재료', {
      x: 0.7, y: 0.55, w: 7, h: 0.7, fontFace: FONT_HEAD, fontSize: 28, bold: true,
      color: C.navy, margin: 0,
    });

    const bullets = [
      { t: '햇빛', d: '엽록체가 흡수하는 빛 에너지, 광합성의 시작점입니다.' },
      { t: '이산화탄소', d: '잎의 기공을 통해 공기 중에서 흡수합니다.' },
      { t: '물', d: '뿌리가 흡수해 줄기를 통해 잎까지 이동합니다.' },
    ];
    let y = 1.75;
    bullets.forEach((b) => {
      s.addShape('ellipse', {
        x: 0.7, y: y + 0.05, w: 0.14, h: 0.14, fill: { color: C.orange }, line: { type: 'none' },
      });
      s.addText([
        { text: b.t + '  ', options: { bold: true, color: C.navy, fontSize: 16 } },
        { text: b.d, options: { color: C.textMuted, fontSize: 13.5 } },
      ], {
        x: 1.0, y: y - 0.12, w: 5.7, h: 0.75, fontFace: FONT_BODY, margin: 0, valign: 'top',
        lineSpacingMultiple: 1.2,
      });
      y += 0.95;
    });

    s.addText('식물이 만든 산소는 우리가 숨 쉬는 공기가 되고,\n만들어진 포도당은 식물의 에너지원이 됩니다.', {
      x: 0.7, y: 5.3, w: 6.0, h: 1.3, fontFace: FONT_BODY, fontSize: 13, italic: true,
      color: C.orangeDark, margin: 0, lineSpacingMultiple: 1.3,
    });

    // visual block on right (no stripe, solid rounded panel)
    s.addShape('roundRect', {
      x: 7.35, y: 0.55, w: 5.3, h: 6.4, rectRadius: 0.22,
      fill: { color: C.teal }, line: { type: 'none' },
      shadow: { type: 'outer', color: '000000', opacity: 0.18, blur: 12, offset: 4, angle: 90 },
    });
    s.addImage({ data: icon('layers', 'white'), x: 9.55, y: 1.35, w: 0.9, h: 0.9 });
    s.addText('빛 + 이산화탄소 + 물\n↓\n포도당 + 산소', {
      x: 7.75, y: 2.55, w: 4.5, h: 1.6, fontFace: FONT_HEAD, fontSize: 20, bold: true,
      color: C.white, align: 'center', margin: 0, lineSpacingMultiple: 1.4,
    });
    s.addShape('roundRect', {
      x: 7.85, y: 4.6, w: 4.3, h: 1.9, rectRadius: 0.15,
      fill: { color: C.navy, transparency: 15 }, line: { type: 'none' },
    });
    s.addText('선생님 TIP', {
      x: 8.1, y: 4.78, w: 3.8, h: 0.35, fontFace: FONT_BODY, fontSize: 12, bold: true,
      color: C.orange, margin: 0,
    });
    s.addText('화살표 반응식을 칠판에 함께 쓰며\n각 재료를 손으로 짚어 설명하면\n암기가 아닌 이해로 이어집니다.', {
      x: 8.1, y: 5.15, w: 3.8, h: 1.3, fontFace: FONT_BODY, fontSize: 12,
      color: C.white, margin: 0, lineSpacingMultiple: 1.25,
    });
  }

  // ================= 5. PROCESS / STEPS =================
  {
    const s = pres.addSlide();
    s.background = { color: C.white };

    s.addText('수업 진행 순서', {
      x: 0.7, y: 0.55, w: 7, h: 0.7, fontFace: FONT_HEAD, fontSize: 28, bold: true,
      color: C.navy, margin: 0,
    });
    s.addText('총 4단계로 45분 수업을 진행합니다', {
      x: 0.7, y: 1.2, w: 7, h: 0.4, fontFace: FONT_BODY, fontSize: 13, color: C.textMuted, margin: 0,
    });

    const steps = [
      { ic: 'zap', t: '① 동기유발', m: '5분', d: '실생활 사진으로\n호기심 자극하기' },
      { ic: 'book', t: '② 개념설명', m: '15분', d: '핵심 개념을\n예시로 설명하기' },
      { ic: 'users', t: '③ 모둠활동', m: '15분', d: '활동지로\n직접 탐구하기' },
      { ic: 'check', t: '④ 정리평가', m: '10분', d: '배운 내용\n확인 퀴즈' },
    ];
    const colW = 2.75, gap = 0.35, startX = 0.7, cy = 2.6;
    steps.forEach((st, i) => {
      const x = startX + i * (colW + gap);
      if (i < steps.length - 1) {
        s.addShape('line', {
          x: x + colW, y: cy + 0.55, w: gap, h: 0,
          line: { color: C.orangeSoft, width: 2, dashType: 'dash' },
        });
      }
      const col = i % 2 === 0 ? C.orange : C.teal;
      const circX = x + (colW - 1.1) / 2;
      s.addShape('ellipse', { x: circX, y: cy, w: 1.1, h: 1.1, fill: { color: col }, line: { type: 'none' } });
      s.addImage({ data: icon(st.ic, 'white'), x: circX + 0.25, y: cy + 0.25, w: 0.6, h: 0.6 });
      s.addText(st.t, {
        x: x, y: cy + 1.25, w: colW, h: 0.4, fontFace: FONT_HEAD, fontSize: 16, bold: true,
        color: C.navy, align: 'center', margin: 0,
      });
      s.addText(st.m, {
        x: x, y: cy + 1.62, w: colW, h: 0.3, fontFace: FONT_BODY, fontSize: 11, bold: true,
        color: col === C.orange ? C.orangeDark : C.teal, align: 'center', margin: 0,
      });
      s.addText(st.d, {
        x: x, y: cy + 2.0, w: colW, h: 0.7, fontFace: FONT_BODY, fontSize: 11.5,
        color: C.textMuted, align: 'center', margin: 0, lineSpacingMultiple: 1.25,
      });
    });

    s.addShape('roundRect', {
      x: 0.7, y: 6.35, w: 11.9, h: 0.65, rectRadius: 0.12,
      fill: { color: C.gray }, line: { type: 'none' },
    });
    s.addText('준비물: 활동지, 색연필, 모둠별 태블릿', {
      x: 1.0, y: 6.35, w: 11.3, h: 0.65, fontFace: FONT_BODY, fontSize: 12,
      color: C.navy, valign: 'middle', margin: 0,
    });
  }

  // ================= 6. COMPARISON =================
  {
    const s = pres.addSlide();
    s.background = { color: C.white };

    s.addText('광합성 vs 호흡', {
      x: 0.7, y: 0.55, w: 7, h: 0.7, fontFace: FONT_HEAD, fontSize: 28, bold: true,
      color: C.navy, margin: 0,
    });
    s.addText('헷갈리기 쉬운 두 과정을 비교해봅시다', {
      x: 0.7, y: 1.2, w: 7, h: 0.4, fontFace: FONT_BODY, fontSize: 13, color: C.textMuted, margin: 0,
    });

    const cards = [
      { title: '광합성', bg: C.orangeSoft, tcol: C.orangeDark, ic: 'target',
        rows: ['장소: 엽록체', '시간: 낮 (빛 있을 때)', '산소 방출', '포도당 생성'] },
      { title: '호흡', bg: C.tealSoft, tcol: '1E7A6C', ic: 'flag',
        rows: ['장소: 미토콘드리아', '시간: 하루 종일', '산소 흡수', '에너지 생성'] },
    ];
    const cw = 5.75, ch = 4.7, gap = 0.4, startX = 0.7, cy = 1.95;
    cards.forEach((c, i) => {
      const x = startX + i * (cw + gap);
      s.addShape('roundRect', {
        x, y: cy, w: cw, h: ch, rectRadius: 0.18,
        fill: { color: c.bg }, line: { type: 'none' },
      });
      s.addShape('ellipse', { x: x + 0.4, y: cy + 0.4, w: 0.7, h: 0.7, fill: { color: c.tcol }, line: { type: 'none' } });
      s.addImage({ data: icon(c.ic, 'white'), x: x + 0.58, y: cy + 0.58, w: 0.34, h: 0.34 });
      s.addText(c.title, {
        x: x + 1.3, y: cy + 0.45, w: cw - 1.5, h: 0.6, fontFace: FONT_HEAD, fontSize: 22, bold: true,
        color: C.navy, valign: 'middle', margin: 0,
      });
      let ry = cy + 1.45;
      c.rows.forEach((r) => {
        s.addShape('ellipse', { x: x + 0.45, y: ry + 0.08, w: 0.1, h: 0.1, fill: { color: c.tcol }, line: { type: 'none' } });
        s.addText(r, {
          x: x + 0.7, y: ry - 0.1, w: cw - 1.1, h: 0.45, fontFace: FONT_BODY, fontSize: 14,
          color: C.navy, margin: 0, valign: 'middle',
        });
        ry += 0.65;
      });
    });
  }

  // ================= 7. STAT CALLOUTS =================
  {
    const s = pres.addSlide();
    s.background = { color: C.navy };
    circleCluster(s, { cx: 0.9, cy: 0.9, colors: [C.orange, C.teal], seed: 5 });

    s.addText('핵심 수치로 보는 오늘의 학습', {
      x: 0.7, y: 0.6, w: 9, h: 0.7, fontFace: FONT_HEAD, fontSize: 28, bold: true,
      color: C.white, margin: 0,
    });

    const stats = [
      { n: '3', u: '가지', l: '광합성의 필수 재료', c: C.orange },
      { n: '90', u: '%', l: '식물 산소 생산 기여도', c: C.teal },
      { n: '24', u: '시간', l: '쉬지 않는 식물의 호흡', c: C.orange },
    ];
    const cw = 3.6, gap = 0.45, startX = 0.7, cy = 2.2;
    stats.forEach((st, i) => {
      const x = startX + i * (cw + gap);
      s.addShape('roundRect', {
        x, y: cy, w: cw, h: 3.6, rectRadius: 0.16,
        fill: { color: C.navySoft }, line: { type: 'none' },
      });
      s.addText([
        { text: st.n, options: { fontSize: 60, bold: true, color: st.c } },
        { text: st.u, options: { fontSize: 22, bold: true, color: st.c } },
      ], {
        x: x, y: cy + 0.5, w: cw, h: 1.3, fontFace: FONT_HEAD, align: 'center', margin: 0,
      });
      s.addText(st.l, {
        x: x + 0.3, y: cy + 2.15, w: cw - 0.6, h: 0.8, fontFace: FONT_BODY, fontSize: 14,
        color: C.tealSoft, align: 'center', margin: 0, lineSpacingMultiple: 1.2,
      });
    });
  }

  // ================= 8. DISCUSSION PROMPT =================
  {
    const s = pres.addSlide();
    s.background = { color: C.navy };
    circleCluster(s, { cx: 12.0, cy: 6.6, colors: [C.orange, C.teal], seed: 7 });

    s.addImage({ data: icon('chat', 'orange'), x: 0.7, y: 0.9, w: 0.75, h: 0.75 });
    s.addText('생각해보기', {
      x: 1.65, y: 0.95, w: 4, h: 0.65, fontFace: FONT_BODY, fontSize: 14, bold: true,
      color: C.orange, valign: 'middle', margin: 0, charSpacing: 1,
    });

    s.addText('“사막에서 자라는 선인장은\n어떻게 물 없이도 광합성을 계속할 수 있을까?”', {
      x: 0.7, y: 2.1, w: 10.5, h: 2.2, fontFace: FONT_HEAD, fontSize: 30, italic: true, bold: true,
      color: C.white, margin: 0, lineSpacingMultiple: 1.3,
    });

    s.addText('짝과 함께 30초 동안 이야기 나눈 뒤, 두 팀을 무작위로 골라 발표해봅시다.', {
      x: 0.7, y: 4.7, w: 8.5, h: 0.5, fontFace: FONT_BODY, fontSize: 14,
      color: C.tealSoft, margin: 0,
    });

    s.addShape('roundRect', { x: 0.7, y: 5.55, w: 2.1, h: 0.55, rectRadius: 0.27, fill: { color: C.orange }, line: { type: 'none' } });
    s.addText('짝 토의 · 30초', {
      x: 0.7, y: 5.55, w: 2.1, h: 0.55, fontFace: FONT_BODY, fontSize: 12, bold: true,
      color: C.navy, align: 'center', valign: 'middle', margin: 0,
    });
  }

  // ================= 9. GROUP ACTIVITY CARDS =================
  {
    const s = pres.addSlide();
    s.background = { color: C.white };

    s.addText('모둠 활동: 우리 반 식물 관찰 일지', {
      x: 0.7, y: 0.55, w: 10, h: 0.7, fontFace: FONT_HEAD, fontSize: 26, bold: true,
      color: C.navy, margin: 0,
    });
    s.addText('4인 1모둠, 활동 시간 15분', {
      x: 0.7, y: 1.2, w: 7, h: 0.4, fontFace: FONT_BODY, fontSize: 13, color: C.textMuted, margin: 0,
    });

    const cards = [
      { ic: 'edit', t: '① 관찰하기', d: '화분의 잎 색깔과 크기 변화를 기록지에 적습니다.' },
      { ic: 'chart', t: '② 측정하기', d: '자를 이용해 줄기 길이를 매일 같은 시간에 측정합니다.' },
      { ic: 'clock', t: '③ 예측하기', d: '일주일 뒤 잎의 상태를 그림으로 예상해봅니다.' },
      { ic: 'users', t: '④ 발표하기', d: '모둠별 관찰 결과를 1분 안에 요약해 발표합니다.' },
    ];
    const cw = 5.75, ch = 2.1, gapX = 0.4, gapY = 0.35, startX = 0.7, startY = 2.05;
    cards.forEach((c, i) => {
      const col = i % 2, row = Math.floor(i / 2);
      const x = startX + col * (cw + gapX);
      const y = startY + row * (ch + gapY);
      s.addShape('roundRect', {
        x, y, w: cw, h: ch, rectRadius: 0.15,
        fill: { color: C.gray }, line: { type: 'none' },
      });
      const iconColor = i % 2 === 0 ? 'orange' : 'teal';
      const circColor = i % 2 === 0 ? C.orange : C.teal;
      s.addShape('ellipse', { x: x + 0.35, y: y + 0.35, w: 0.65, h: 0.65, fill: { color: circColor }, line: { type: 'none' } });
      s.addImage({ data: icon(c.ic, 'white'), x: x + 0.5, y: y + 0.5, w: 0.35, h: 0.35 });
      s.addText(c.t, {
        x: x + 1.2, y: y + 0.3, w: cw - 1.5, h: 0.45, fontFace: FONT_HEAD, fontSize: 16, bold: true,
        color: C.navy, margin: 0,
      });
      s.addText(c.d, {
        x: x + 0.35, y: y + 1.1, w: cw - 0.7, h: 0.9, fontFace: FONT_BODY, fontSize: 12.5,
        color: C.textMuted, margin: 0, lineSpacingMultiple: 1.25,
      });
    });
  }

  // ================= 10. QUICK CHECK / QUIZ =================
  {
    const s = pres.addSlide();
    s.background = { color: C.white };

    s.addShape('roundRect', { x: 0.7, y: 0.7, w: 1.7, h: 0.5, rectRadius: 0.25, fill: { color: C.teal }, line: { type: 'none' } });
    s.addText('확인 문제', {
      x: 0.7, y: 0.7, w: 1.7, h: 0.5, fontFace: FONT_BODY, fontSize: 12, bold: true,
      color: C.white, align: 'center', valign: 'middle', margin: 0,
    });

    s.addText('광합성 결과 만들어지는 두 가지 물질은?', {
      x: 0.7, y: 1.45, w: 11, h: 1.0, fontFace: FONT_HEAD, fontSize: 26, bold: true,
      color: C.navy, margin: 0,
    });

    const options = [
      { k: 'A', t: '이산화탄소, 물', correct: false },
      { k: 'B', t: '포도당, 산소', correct: true },
      { k: 'C', t: '질소, 수소', correct: false },
      { k: 'D', t: '물, 산소', correct: false },
    ];
    const cw = 5.75, ch = 1.0, gapX = 0.4, gapY = 0.35, startX = 0.7, startY = 2.85;
    options.forEach((o, i) => {
      const col = i % 2, row = Math.floor(i / 2);
      const x = startX + col * (cw + gapX);
      const y = startY + row * (ch + gapY);
      const bg = o.correct ? C.tealSoft : C.gray;
      s.addShape('roundRect', { x, y, w: cw, h: ch, rectRadius: 0.5, fill: { color: bg }, line: { type: 'none' } });
      s.addShape('ellipse', { x: x + 0.25, y: y + 0.22, w: 0.55, h: 0.55, fill: { color: o.correct ? C.teal : C.navySoft }, line: { type: 'none' } });
      s.addText(o.k, {
        x: x + 0.25, y: y + 0.22, w: 0.55, h: 0.55, fontFace: FONT_HEAD, fontSize: 16, bold: true,
        color: C.white, align: 'center', valign: 'middle', margin: 0,
      });
      s.addText(o.t, {
        x: x + 1.0, y: y, w: cw - 1.3, h: ch, fontFace: FONT_BODY, fontSize: 15, bold: o.correct,
        color: C.navy, valign: 'middle', margin: 0,
      });
      if (o.correct) {
        s.addImage({ data: icon('check', 'teal'), x: x + cw - 0.65, y: y + 0.27, w: 0.45, h: 0.45 });
      }
    });

    s.addText('정답: B  |  빛 에너지로 물과 이산화탄소를 결합해 포도당과 산소를 만듭니다.', {
      x: 0.7, y: 5.85, w: 11.5, h: 0.5, fontFace: FONT_BODY, fontSize: 12.5, italic: true,
      color: C.orangeDark, margin: 0,
    });
  }

  // ================= 11. CLOSING =================
  {
    const s = pres.addSlide();
    s.background = { color: C.navy };
    circleCluster(s, { cx: 2.0, cy: 1.2, colors: [C.orange, C.teal, C.orange], seed: 9 });
    circleCluster(s, { cx: 11.5, cy: 6.2, colors: [C.teal, C.orange], seed: 11 });

    s.addText('감사합니다', {
      x: 0, y: 2.5, w: W, h: 1.3, fontFace: FONT_HEAD, fontSize: 48, bold: true,
      color: C.white, align: 'center', margin: 0,
    });
    s.addText('다음 시간에는 "식물의 호흡과 증산작용"을 배워봅니다', {
      x: 0, y: 3.7, w: W, h: 0.5, fontFace: FONT_BODY, fontSize: 15,
      color: C.tealSoft, align: 'center', margin: 0,
    });

    s.addImage({ data: icon('mail', 'orange'), x: 5.55, y: 4.7, w: 0.4, h: 0.4 });
    s.addText('teacher@school.kr    ·    3학년 2반 과학 수업', {
      x: 6.05, y: 4.7, w: 5, h: 0.4, fontFace: FONT_BODY, fontSize: 12,
      color: C.textMuted, valign: 'middle', margin: 0,
    });
  }

  const outPath = path.join(__dirname, 'education-template.pptx');
  await pres.writeFile({ fileName: outPath });
  console.log('wrote', outPath);
}

main().catch((e) => { console.error(e); process.exit(1); });
