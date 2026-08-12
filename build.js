/* ════════════════════════════════════════════════════════════
   CREST · Gameday — State Referee Committee update
   build.js   ·   2026.08.12-f

   Rebuilt from the deployed deck after the original generator was lost.
   Nine slides, ten minutes, Deanna presenting in her own voice.

   Run:  node build.js
   ════════════════════════════════════════════════════════════ */

const pptxgen = require('pptxgenjs');
const p = new pptxgen();
p.layout = 'LAYOUT_WIDE';                 // 13.333 x 7.5
p.author = 'Colorado Soccer Referee Program';
p.title  = 'Referee Program Update — August 2026';

// ── Palette, read out of the deployed deck's XML ──────────
const NAVY  = '15294B';
const NAVY2 = '1E3A63';
const GOLD  = 'F0A830';
const RED   = 'B03A2E';
const GREEN = '2E7D53';
const ICE   = 'C5DCF0';
const STEEL = '8FA3B8';
const MID   = '46586E';
const PAPER = 'F4F7FA';
const SNOW  = 'FFFFFF';

const H = 'Cambria';                       // headings
const B = 'Calibri';                       // body

// Geometry
const L = 0.70;                            // left margin
const CW = 11.93;                          // content width
const TOP = 2.10;                          // first content row

// pptxgenjs mutates option objects in place, so every shadow is fresh.
const shade = () => ({ type:'outer', color:STEEL, blur:9, offset:2, angle:90, opacity:0.28 });

function light(s){ s.background = { color: PAPER }; }
function dark(s){  s.background = { color: NAVY  }; }

function kicker(s, text, color){
  s.addText(text, { x:L, y:0.52, w:CW, h:0.32, margin:0, fontFace:B, fontSize:12,
    bold:true, charSpacing:3, color: color || STEEL });
}
function title(s, text, onDark){
  s.addText(text, { x:L, y:0.92, w:CW, h:0.92, margin:0, fontFace:H, fontSize:34,
    bold:true, color: onDark ? SNOW : NAVY });
}
function foot(s, text, onDark){
  s.addText(text, { x:L, y:6.86, w:10.55, h:0.34, margin:0, fontFace:B, fontSize:11,
    italic:true, color: onDark ? STEEL : STEEL });
}

// Both marks, small, bottom right. Slide 1 carries them large at the top;
// every other slide gets this so a screenshot of any single slide is still
// branded. Sized off the same trimmed PNGs, so the two shields share a
// baseline instead of floating on their own whitespace.
function mark(s){
  const h = 0.52, gap = 0.16;
  const wCSA = h * 0.895, wCRP = h * 0.909;
  const right = L + CW, y = 6.78;
  s.addImage({ path:'logo-csa.png', x: right - wCSA,                                 y:y, w:wCSA, h:h });
  s.addImage({ path:'logo-crp.png', x: right - wCSA - gap - wCRP,   y:y, w:wCRP, h:h });
}
function card(s, o){
  s.addShape(p.ShapeType.roundRect, { x:o.x, y:o.y, w:o.w, h:o.h, rectRadius:0.10,
    fill:{ color:o.fill || SNOW }, line:{ color:o.fill || SNOW }, shadow: shade() });
}

/* ── 1 · Title ─────────────────────────────────────────── */
(function(){
  const s = p.addSlide(); dark(s);

  // Both marks are transparent PNGs trimmed to their content box, so the
  // two shields sit on one baseline rather than on their own whitespace.
  const LH = 1.46;                                   // shared logo height
  const wCSA = LH * 0.895, wCRP = LH * 0.909;
  const right = L + CW;                              // 12.63
  s.addImage({ path:'logo-csa.png', x: right - wCSA,                 y:0.62, w:wCSA, h:LH });
  s.addImage({ path:'logo-crp.png', x: right - wCSA - 0.30 - wCRP,   y:0.62, w:wCRP, h:LH });

  s.addText('Referee Program Update', { x:L, y:2.30, w:CW, h:0.95, margin:0,
    fontFace:H, fontSize:46, bold:true, color:SNOW });
  s.addText('CREST  ·  Gameday Command Center  ·  August 2026', { x:L, y:3.28, w:CW, h:0.42,
    margin:0, fontFace:B, fontSize:19, color:GOLD });
  s.addText('Colorado Referees', { x:L, y:3.82, w:CW, h:0.36, margin:0,
    fontFace:B, fontSize:14, color:ICE });

  const nums = [
    ['3,148','certified in 2026'],
    ['292','certified so far for 2027'],
    ['110','referees sent written feedback'],
    ['1,384','games this month']
  ];
  nums.forEach((n,i)=>{
    const x = L + i*3.02;
    s.addText(n[0], { x:x, y:5.16, w:2.85, h:0.62, margin:0, fontFace:H, fontSize:32, bold:true, color:GOLD });
    s.addText(n[1], { x:x, y:5.88, w:2.85, h:0.34, margin:0, fontFace:B, fontSize:12, color:ICE });
  });
  s.addNotes('Ten minutes. Registration, where we are losing people, the Academy that brings them in, what the Gameday tools now do, the coaching feedback pipeline, and what is next.');
})();

/* ── 2 · Registration ──────────────────────────────────── */
(function(){
  const s = p.addSlide(); light(s);
  kicker(s,'REGISTRATION');
  title(s,'Where we finished 2026, and where 2027 stands');

  card(s,{ x:L, y:TOP, w:5.86, h:3.24 });
  card(s,{ x:6.77, y:TOP, w:5.86, h:3.24, fill:NAVY });

  s.addText('YEAR END 2026  ·  30 JUNE', { x:L+0.42, y:TOP+0.30, w:5.0, h:0.30, margin:0,
    fontFace:B, fontSize:12, bold:true, charSpacing:2, color:STEEL });
  s.addText('2027 SO FAR  ·  FROM 1 JULY', { x:7.19, y:TOP+0.30, w:5.0, h:0.30, margin:0,
    fontFace:B, fontSize:12, bold:true, charSpacing:2, color:GOLD });

  [['3,148','certified referees, all levels'],
   ['1,241','new referees this year'],
   ['268','certified elsewhere, working here']].forEach((r,i)=>{
    const y = TOP + 0.82 + i*0.80;
    s.addText(r[0], { x:L+0.42, y:y, w:1.9, h:0.48, margin:0, fontFace:H, fontSize:26, bold:true, color:NAVY });
    s.addText(r[1], { x:L+2.42, y:y+0.08, w:3.3, h:0.40, margin:0, fontFace:B, fontSize:13, color:MID });
  });

  [['292','certified for 2027'],['193','first time referees'],
   ['56','recertified'],['8','Game Facilitator to referee']].forEach((r,i)=>{
    const y = TOP + 0.78 + i*0.62;
    s.addText(r[0], { x:7.19, y:y, w:1.5, h:0.42, margin:0, fontFace:H, fontSize:21, bold:true, color:GOLD });
    s.addText(r[1], { x:8.69, y:y+0.05, w:3.7, h:0.36, margin:0, fontFace:B, fontSize:13, color:SNOW });
  });

  s.addText('7 new referee classes run since 1 July.  10 more scheduled through 23 September.',
    { x:L, y:5.62, w:CW, h:0.34, margin:0, align:'right', fontFace:B, fontSize:12, italic:true, color:MID });
  mark(s);
  s.addNotes('Registration is healthy at the top of the funnel. 1,241 new referees is a strong recruiting year. The problem is not recruitment.');
})();

/* ── 3 · Retention ─────────────────────────────────────── */
(function(){
  const s = p.addSlide(); light(s);
  kicker(s,'RETENTION', RED);
  title(s,'1,405 referees did not come back. 1,002 were teenagers.');

  s.addText('Attrition 2025 to 2026, by age band', { x:L, y:TOP-0.10, w:5.6, h:0.30, margin:0,
    fontFace:B, fontSize:11, bold:true, charSpacing:1, color:STEEL });

  const bars = [['Age 13 – 20',1002,RED],['Over 40',228,STEEL],['Age 30 – 40',74,STEEL],['Age 20 – 30',30,STEEL]];
  const maxw = 3.55, base = 1002;
  bars.forEach((b,i)=>{
    const y = TOP + 0.42 + i*0.72;
    const w = Math.max(0.55, (b[1]/base)*maxw);
    s.addText(b[0], { x:L, y:y+0.06, w:1.75, h:0.34, margin:0, fontFace:B, fontSize:13, bold:true, color:NAVY });
    s.addShape(p.ShapeType.roundRect, { x:2.42, y:y, w:w, h:0.46, rectRadius:0.06,
      fill:{ color:b[2] }, line:{ color:b[2] } });
    if (i===0) s.addText(String(b[1]), { x:2.42, y:y+0.04, w:w-0.18, h:0.38, margin:0,
      align:'right', fontFace:H, fontSize:15, bold:true, color:SNOW });
    else s.addText(String(b[1]), { x:2.42+w+0.12, y:y+0.05, w:1.0, h:0.36, margin:0,
      fontFace:H, fontSize:15, bold:true, color:STEEL });
  });

  s.addText('Net attrition 1,192 once out of state moves are removed.',
    { x:L, y:5.52, w:5.6, h:0.32, margin:0, fontFace:B, fontSize:12, color:MID });

  card(s,{ x:6.77, y:TOP, w:5.86, h:3.86, fill:NAVY });
  s.addText('71%', { x:7.19, y:TOP+0.42, w:4.4, h:0.90, margin:0, fontFace:H, fontSize:48, bold:true, color:GOLD });
  s.addText('of everyone we lost was 13 to 20.', { x:7.19, y:TOP+1.48, w:5.0, h:0.38, margin:0,
    fontFace:B, fontSize:15, bold:true, color:SNOW });
  s.addText('High school aged referees are the hardest to recruit and the quickest to leave. They are also the group least likely to have had anyone watch them work, tell them how it went, or notice when a game went badly.',
    { x:7.19, y:TOP+2.10, w:5.0, h:1.40, margin:0, fontFace:B, fontSize:13, color:ICE, lineSpacingMultiple:1.25 });

  foot(s,'Source: Colorado referee registration data, year end 30 June 2026');
  mark(s);
  s.addNotes('This is the number the rest of this update is aimed at. Everything that follows is either about how a referee arrives, or about someone being there when it goes wrong.');
})();

/* ── 4 · CREST Academy + CREST Team ────────────────────── */
(function(){
  const s = p.addSlide(); light(s);
  kicker(s,'THE CREST PROGRAM', GREEN);
  title(s,'Two ways in, one pathway');

  const CY = 1.94, CH = 3.34;
  card(s,{ x:L,    y:CY, w:5.86, h:CH });
  card(s,{ x:6.77, y:CY, w:5.86, h:CH, fill:NAVY });

  // ── left: Academy ──
  s.addText('IN SCHOOL', { x:L+0.34, y:CY+0.22, w:5.0, h:0.28, margin:0,
    fontFace:B, fontSize:10.5, bold:true, charSpacing:2, color:STEEL });
  s.addText('CREST Academy', { x:L+0.34, y:CY+0.54, w:5.2, h:0.40, margin:0,
    fontFace:H, fontSize:20, bold:true, color:NAVY });
  s.addText('A nine-week course taught inside the school day, ending on a certification target at day 20 and First Game Weekend at day 45.',
    { x:L+0.34, y:CY+1.00, w:5.18, h:0.62, margin:0, fontFace:B, fontSize:12, color:MID, lineSpacingMultiple:1.15 });
  [ '45 lessons · 9 weeks · 50 minutes daily',
    'Mapped to the 2020 Colorado Academic Standards',
    'Graduates leave with a badge, a crew and a first game',
    'Running now in its first full year at our pilot school'
  ].forEach((t,i)=>{
    s.addText(t, { x:L+0.34, y:CY+1.72 + i*0.38, w:5.18, h:0.34, margin:0, bullet:true,
      fontFace:B, fontSize:11.5, color:MID });
  });

  // ── right: Team ──
  s.addText('IN THE CLUB', { x:7.11, y:CY+0.22, w:5.0, h:0.28, margin:0,
    fontFace:B, fontSize:10.5, bold:true, charSpacing:2, color:GOLD });
  s.addText('CREST Team', { x:7.11, y:CY+0.54, w:5.2, h:0.40, margin:0,
    fontFace:H, fontSize:20, bold:true, color:SNOW });
  s.addText('A branded app CSA gives every Colorado club at the start of the season. One app, three audiences, free and offline.',
    { x:7.11, y:CY+1.00, w:5.18, h:0.62, margin:0, fontFace:B, fontSize:12, color:ICE, lineSpacingMultiple:1.15 });
  [ 'Coach — session notes and planning',
    'Player — officiating as a way to earn and stay in the game',
    'Parent — sideline respect, and how their player starts',
    'Referee Abuse Prevention reporting, straight from the field'
  ].forEach((t,i)=>{
    s.addText(t, { x:7.11, y:CY+1.72 + i*0.38, w:5.18, h:0.34, margin:0, bullet:true,
      fontFace:B, fontSize:11.5, color:SNOW });
  });

  // ── the pathway that joins them ──
  card(s,{ x:L, y:5.46, w:CW, h:1.14, fill:NAVY2 });
  const steps = ['Club gets its CREST Team app','Players discover officiating',
                 'Parents build sideline respect','New referees badged and supported'];
  steps.forEach((t,i)=>{
    const x = L + 0.30 + i*2.92;
    s.addShape(p.ShapeType.roundRect, { x:x, y:5.66, w:0.30, h:0.30, rectRadius:0.15,
      fill:{ color:GOLD }, line:{ color:GOLD } });
    s.addText(String(i+1), { x:x, y:5.68, w:0.30, h:0.26, margin:0, align:'center',
      fontFace:H, fontSize:11, bold:true, color:NAVY });
    s.addText(t, { x:x, y:6.04, w:2.62, h:0.46, margin:0, fontFace:B, fontSize:11,
      color:SNOW, lineSpacingMultiple:1.1 });
    if (i < 3) s.addText('\u2192', { x:x+2.58, y:5.64, w:0.32, h:0.34, margin:0,
      align:'center', fontFace:B, fontSize:15, color:GOLD });
  });

  foot(s,'One of five CREST tools. Reference Library, Team, Game Day, Academy and Ref Coach — all free, all offline, all at coloradoreferee.github.io');
  mark(s);
  s.addNotes('These are the two front doors. CREST Team reaches a player where they already are, inside their own club, with their coach and their parents. CREST Academy is the nine weeks that turns interest into a badge. The bottom row is the pathway that joins them, and it ends in the same place the rest of this presentation is about: a new referee who has someone paying attention on their first weekend.');
})();

/* ── 5 · What Gameday runs ─────────────────────────────── */
(function(){
  const s = p.addSlide(); light(s);
  kicker(s,'CREST GAME DAY');
  title(s,'What we now run on a tournament weekend');

  const rows = [
    ['1','Referee check in','Every referee checks in on arrival. The site coordinator sees the whole crew before kickoff, and who is missing.'],
    ['2','Scores from the field','Referees post the score from the pitch. It reaches a public board in seconds and feeds the tournament director.'],
    ['3','Incidents and suspensions','Cautions and send-offs filed on the phone. Suspensions carry to the next game automatically, and lengths are set by the discipline committee.'],
    ['4','Emergency alerts','A red Help button that reaches the coordinators at that field. Their phone sounds, vibrates and emails, at once.'],
    ['5','Coordinator hours','End of day report with hours and notes. Straight into Assignr for payment, and into a record of how the day actually went.']
  ];
  rows.forEach((r,i)=>{
    const y = TOP + i*0.93;
    card(s,{ x:L, y:y, w:CW, h:0.82 });
    s.addShape(p.ShapeType.roundRect, { x:L+0.34, y:y+0.22, w:0.40, h:0.40, rectRadius:0.20,
      fill:{ color:NAVY }, line:{ color:NAVY } });
    s.addText(r[0], { x:L+0.34, y:y+0.24, w:0.40, h:0.36, margin:0, align:'center',
      fontFace:H, fontSize:13, bold:true, color:GOLD });
    s.addText(r[1], { x:L+0.94, y:y+0.24, w:3.30, h:0.36, margin:0, fontFace:H, fontSize:15, bold:true, color:NAVY });
    s.addText(r[2], { x:L+4.30, y:y+0.14, w:7.25, h:0.58, margin:0, fontFace:B, fontSize:12,
      color:MID, lineSpacingMultiple:1.15 });
  });

  foot(s,'One address for every tournament: jareferee.com/ref');
  mark(s);
  s.addNotes('All of this ran at the Denver International Cup earlier this month, and runs at three tournaments this weekend.');
})();

/* ── 6 · In use ────────────────────────────────────────── */
(function(){
  const s = p.addSlide(); dark(s);
  kicker(s,'IN USE', GOLD);
  title(s,'What a coordinator sees, mid morning', true);

  card(s,{ x:L, y:TOP, w:5.86, h:4.05, fill:NAVY2 });
  s.addText('BROOMFIELD  ·  SATURDAY  ·  9:42 AM', { x:L+0.36, y:TOP+0.22, w:5.2, h:0.30, margin:0,
    fontFace:B, fontSize:11, bold:true, charSpacing:2, color:GOLD });
  [['57','games'],['41/57','checked in'],['3','to confirm'],['1','no crew']].forEach((n,i)=>{
    const x = L+0.36 + i*1.36;
    s.addText(n[0], { x:x, y:TOP+0.62, w:1.30, h:0.46, margin:0, fontFace:H, fontSize:22, bold:true, color:SNOW });
    s.addText(n[1], { x:x, y:TOP+1.10, w:1.30, h:0.28, margin:0, fontFace:B, fontSize:10, color:STEEL });
  });
  [['9:00','Yellow Pod 01','Final  2–1','crew in',GREEN],
   ['10:30','Yellow Pod 02','Needs confirm','crew in',GREEN],
   ['10:30','Blue Pod 03','—','2 of 3',GOLD],
   ['12:00','Championship Turf','—','not in',RED]].forEach((r,i)=>{
    const y = TOP+1.52 + i*0.63;
    s.addShape(p.ShapeType.roundRect, { x:L+0.30, y:y, w:5.26, h:0.52, rectRadius:0.08,
      fill:{ color: i%2 ? NAVY : '24406B' }, line:{ color: i%2 ? NAVY : '24406B' } });
    s.addText(r[0], { x:L+0.46, y:y+0.10, w:0.80, h:0.32, margin:0, fontFace:H, fontSize:13, bold:true, color:SNOW });
    s.addText(r[1], { x:L+1.30, y:y+0.12, w:1.85, h:0.30, margin:0, fontFace:B, fontSize:11, color:ICE });
    s.addText(r[2], { x:L+3.15, y:y+0.12, w:1.45, h:0.30, margin:0, fontFace:B, fontSize:11, color:ICE });
    s.addShape(p.ShapeType.roundRect, { x:L+4.62, y:y+0.11, w:0.82, h:0.31, rectRadius:0.15,
      fill:{ color:r[4] }, line:{ color:r[4] } });
    s.addText(r[3], { x:L+4.62, y:y+0.13, w:0.82, h:0.27, margin:0, align:'center',
      fontFace:B, fontSize:9, bold:true, color:SNOW });
  });

  card(s,{ x:6.77, y:TOP, w:5.86, h:4.05, fill:NAVY2 });
  s.addText('WHAT THE REFEREE SEES', { x:7.13, y:TOP+0.22, w:5.2, h:0.30, margin:0,
    fontFace:B, fontSize:11, bold:true, charSpacing:2, color:GOLD });
  s.addShape(p.ShapeType.roundRect, { x:7.07, y:TOP+0.62, w:5.26, h:1.42, rectRadius:0.08,
    fill:{ color:NAVY2 }, line:{ color:GOLD, width:1 } });
  s.addText('10:30 AM   #BS142', { x:7.27, y:TOP+0.74, w:4.9, h:0.36, margin:0, fontFace:H, fontSize:16, bold:true, color:SNOW });
  s.addText('Yellow Pod 02  ·  U14 Boys Gold  ·  Semi-final', { x:7.27, y:TOP+1.10, w:4.9, h:0.30, margin:0,
    fontFace:B, fontSize:11, color:ICE });
  s.addText('This match cannot end level. Tied at full time it goes to kicks.', { x:7.27, y:TOP+1.48, w:4.9, h:0.32,
    margin:0, fontFace:B, fontSize:11, color:GOLD });

  s.addShape(p.ShapeType.roundRect, { x:7.07, y:TOP+2.20, w:5.26, h:1.05, rectRadius:0.08,
    fill:{ color:'7E2E24' }, line:{ color:'7E2E24' } });
  s.addText('SUSPENSION  ·  CHECK BEFORE KICKOFF', { x:7.27, y:TOP+2.32, w:4.9, h:0.28, margin:0,
    fontFace:B, fontSize:10, bold:true, charSpacing:1, color:'F0A897' });
  s.addText('#14  ·  sent off 15 Aug in #BS088  ·  must not play', { x:7.27, y:TOP+2.66, w:4.9, h:0.30, margin:0,
    fontFace:B, fontSize:12, color:SNOW });
  s.addText('Check in  ·  Post score  ·  Game card  ·  Incident report', { x:7.07, y:TOP+3.42, w:5.26, h:0.32,
    margin:0, align:'center', fontFace:B, fontSize:12, bold:true, color:SNOW });

  foot(s,'Illustrative screens using the live layout and real workflow states.', true);
  mark(s);
  s.addNotes('Left is the coordinator view. Right is what the referee has in their hand, including a suspension warning for a player on one of the teams in front of them.');
})();

/* ── 7 · Coaching pipeline + before and after ──────────── */
(function(){
  const s = p.addSlide(); light(s);
  kicker(s,'CREST REF COACH');
  title(s,'From a touchline note to an email the referee reads');

  const steps = [
    ['1','Coach observes','Written on a phone at the field. Rough, fast, unscored.',NAVY],
    ['2','CREST cleans it','Shorthand and dictation errors become a readable note.',NAVY],
    ['3','Coach approves','Reviewed and approved by a person before it goes anywhere.',NAVY],
    ['4','Referee receives','A written report by email. We can see whether they opened it.',GREEN]
  ];
  steps.forEach((r,i)=>{
    const x = L + i*3.02;
    card(s,{ x:x, y:1.98, w:2.85, h:1.42 });
    s.addShape(p.ShapeType.roundRect, { x:x+0.26, y:2.16, w:0.38, h:0.38, rectRadius:0.19,
      fill:{ color:r[3] }, line:{ color:r[3] } });
    s.addText(r[0], { x:x+0.26, y:2.18, w:0.38, h:0.34, margin:0, align:'center',
      fontFace:H, fontSize:12, bold:true, color:GOLD });
    s.addText(r[1], { x:x+0.26, y:2.62, w:2.35, h:0.30, margin:0, fontFace:H, fontSize:14, bold:true, color:NAVY });
    s.addText(r[2], { x:x+0.26, y:2.94, w:2.35, h:0.42, margin:0, fontFace:B, fontSize:10.5,
      color:MID, lineSpacingMultiple:1.1 });
  });

  card(s,{ x:L, y:3.58, w:5.86, h:1.66 });
  card(s,{ x:6.77, y:3.58, w:5.86, h:1.66, fill:NAVY });
  s.addText('AS THE COACH TYPED IT, AT THE FIELD', { x:L+0.32, y:3.76, w:5.2, h:0.28, margin:0,
    fontFace:B, fontSize:10, bold:true, charSpacing:2, color:STEEL });
  s.addText('"Good job as AR1..you managed subs and technical areas well. Your throwing signals were confident."',
    { x:L+0.32, y:4.10, w:5.22, h:1.02, margin:0, fontFace:B, fontSize:12, italic:true, color:MID, lineSpacingMultiple:1.2 });
  s.addText('WHAT THE REFEREE RECEIVES', { x:7.09, y:3.76, w:5.2, h:0.28, margin:0,
    fontFace:B, fontSize:10, bold:true, charSpacing:2, color:GOLD });
  s.addText('"Good job as AR1 today. You managed subs and technical areas well, and your throw-in signals were confident. That kind of clear communication helps the centre referee trust your decisions."',
    { x:7.09, y:4.10, w:5.22, h:1.02, margin:0, fontFace:B, fontSize:12, color:SNOW, lineSpacingMultiple:1.2 });

  card(s,{ x:L, y:5.56, w:CW, h:1.12, fill:NAVY });
  [['1,127','observations'],['233','referees'],['11','coaches'],['110','reports sent'],['28','acknowledged']].forEach((n,i)=>{
    const x = L + 0.34 + i*2.32;
    s.addText(n[0], { x:x, y:5.70, w:2.2, h:0.46, margin:0, fontFace:H, fontSize:24, bold:true, color:GOLD });
    s.addText(n[1], { x:x, y:6.16, w:2.2, h:0.28, margin:0, fontFace:B, fontSize:11, color:ICE });
  });
  s.addText('Colorado tournaments 620  ·  USYS Presidents Cup 507, three days, referees from seven states',
    { x:L+0.34, y:6.42, w:11.2, h:0.28, margin:0, fontFace:B, fontSize:10.5, color:STEEL });

  foot(s,'Shorthand and dictation errors become a note the referee can act on. A coach approves every one before it sends.');
  mark(s);
  s.addNotes('This is the part with the most direct link to retention. A referee who gets written feedback has had someone watch them work and take the trouble to say so. The Presidents Cup half of those numbers is a regional championship — eleven coaches, three days, no Colorado referees. Same system.');
})();

/* ── 8 · August ────────────────────────────────────────── */
(function(){
  const s = p.addSlide(); light(s);
  kicker(s,'AUGUST');
  title(s,'Five tournaments in ten days, on one system');

  const rows = [
    ['Denver International Cup','7 – 9 Aug','2 venues','204',STEEL],
    ['Broomfield Shootout','13 – 16 Aug','10 venues','626',GOLD],
    ['Players Cup','13 – 16 Aug','3 venues','255',GOLD],
    ['Skyline Cup','15 – 16 Aug','Kennedy','131',GOLD],
    ['Arsenal Cup','20 – 23 Aug','Fort Collins','168',GOLD]
  ];
  rows.forEach((r,i)=>{
    const y = TOP + i*0.81;
    card(s,{ x:L, y:y, w:8.62, h:0.70 });
    s.addText(r[0], { x:L+0.34, y:y+0.18, w:3.55, h:0.34, margin:0, fontFace:H, fontSize:15, bold:true, color:NAVY });
    s.addText(r[1], { x:L+3.95, y:y+0.20, w:1.65, h:0.30, margin:0, fontFace:B, fontSize:12, color:MID });
    s.addText(r[2], { x:L+5.70, y:y+0.20, w:1.75, h:0.30, margin:0, fontFace:B, fontSize:12, color:STEEL });
    s.addText(r[3], { x:L+7.35, y:y+0.17, w:0.90, h:0.34, margin:0, align:'right',
      fontFace:H, fontSize:16, bold:true, color:r[4] });
  });

  card(s,{ x:9.62, y:TOP, w:3.01, h:3.51, fill:NAVY });
  s.addText('1,384', { x:9.62, y:TOP+0.42, w:3.01, h:0.62, margin:0, align:'center',
    fontFace:H, fontSize:31, bold:true, color:GOLD });
  s.addText('games this month', { x:9.62, y:TOP+1.02, w:3.01, h:0.30, margin:0, align:'center',
    fontFace:B, fontSize:11, bold:true, charSpacing:1, color:ICE });
  s.addText('17', { x:9.62, y:TOP+1.62, w:3.01, h:0.56, margin:0, align:'center',
    fontFace:H, fontSize:28, bold:true, color:SNOW });
  s.addText('venues', { x:9.62, y:TOP+2.16, w:3.01, h:0.30, margin:0, align:'center',
    fontFace:B, fontSize:11, bold:true, charSpacing:1, color:ICE });
  s.addText('Three tournaments run on the same Saturday, at fourteen sites.',
    { x:9.86, y:TOP+2.68, w:2.55, h:0.62, margin:0, align:'center', fontFace:B, fontSize:11, color:ICE, lineSpacingMultiple:1.2 });

  mark(s);
  s.addNotes('Saturday 15 August is three tournaments at fourteen venues at once. That is the scale we are now operating at with one system and one address.');
})();

/* ── 9 · What comes next ───────────────────────────────── */
(function(){
  const s = p.addSlide(); light(s);
  kicker(s,'WHAT COMES NEXT');
  title(s,'Where this goes, and what we need');

  card(s,{ x:L, y:TOP, w:5.86, h:3.62 });
  card(s,{ x:6.77, y:TOP, w:5.86, h:3.62, fill:NAVY });
  s.addText('IN FLIGHT', { x:L+0.36, y:TOP+0.26, w:5.0, h:0.30, margin:0,
    fontFace:B, fontSize:11, bold:true, charSpacing:2, color:STEEL });
  s.addText('THE ASK', { x:7.13, y:TOP+0.26, w:5.0, h:0.30, margin:0,
    fontFace:B, fontSize:11, bold:true, charSpacing:2, color:GOLD });

  [ 'Text alerts as well as email, so a referee needing help is reached off the app',
    'Game Facilitator materials converted into CREST',
    'CREST Academy into more schools this year',
    'Advanced League moving onto the same tools'
  ].forEach((t,i)=>{
    s.addText(t, { x:L+0.36, y:TOP+0.70 + i*0.72, w:5.20, h:0.62, margin:0, bullet:true,
      fontFace:B, fontSize:12.5, color:MID, lineSpacingMultiple:1.2 });
  });

  [ ["Support to continue product testing and build out so we have a complete "
     + "\u2018one-stop ref resource\u2019 eventually replacing multiple sites (Assignr.com/OMS etc)", 1.20],
    ['Clubs / CSA commitment to facilitating Site coordinators and Mentors for every club, every event', 0.92],
    ['Agreement on how referee records are held long term', 0.60]
  ].reduce((y,r)=>{
    s.addText(r[0], { x:7.13, y:y, w:5.20, h:r[1], margin:0, bullet:true,
      fontFace:B, fontSize:12.5, color:SNOW, lineSpacingMultiple:1.2 });
    return y + r[1] + 0.14;
  }, TOP+0.58);

  s.addText('The referees we keep are the ones who felt somebody was paying attention.',
    { x:L, y:6.06, w:CW, h:0.50, margin:0, align:'center', fontFace:H, fontSize:18, italic:true, color:NAVY });
  mark(s);
  s.addNotes('The ask is people, not software. The tools now scale further than the number of coaches and coordinators we have to run them.');
})();

p.writeFile({ fileName: 'CREST-Gameday-Update-Aug2026.pptx' }).then(f => console.log('wrote', f));
