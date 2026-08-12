const d = require('docx');
const fs = require('fs');
const {
  Document, Packer, Paragraph, TextRun, HeadingLevel, AlignmentType,
  BorderStyle, Table, TableRow, TableCell, WidthType, ShadingType,
  LevelFormat, PageBreak
} = d;

const NAVY = '15294B', GOLD = 'A9750F', MID = '46586E', STEEL = '7C8FA5';

const kids = [];

// ── Title block ───────────────────────────────────────────
kids.push(new Paragraph({
  spacing: { after: 60 },
  children: [new TextRun({ text: 'REFEREE PROGRAM UPDATE  ·  SPEAKING SCRIPT',
    bold: true, size: 20, color: STEEL, characterSpacing: 40, font: 'Calibri' })]
}));
kids.push(new Paragraph({
  spacing: { after: 80 },
  children: [new TextRun({ text: 'State Referee Committee', bold: true, size: 40,
    color: NAVY, font: 'Cambria' })]
}));
kids.push(new Paragraph({
  spacing: { after: 260 },
  border: { bottom: { style: BorderStyle.SINGLE, size: 6, color: 'D6DEE7', space: 8 } },
  children: [new TextRun({ text: 'Nine slides  ·  nine minutes twenty-five seconds of script  ·  roughly thirty-five seconds of slack',
    italics: true, size: 20, color: MID, font: 'Calibri' })]
}));

kids.push(new Paragraph({
  spacing: { after: 300 },
  children: [new TextRun({
    text: 'Read it once out loud before the meeting, then present off the cue lines rather than the paragraphs. '
        + 'The times are cumulative — if you are past the mark at slide 5, cut the second half of slide 6.',
    size: 20, color: MID, font: 'Calibri' })]
}));

// ── Helpers ───────────────────────────────────────────────
function slideHead(n, title, dur, at) {
  kids.push(new Paragraph({
    spacing: { before: 260, after: 40 },
    children: [
      new TextRun({ text: `SLIDE ${n}`, bold: true, size: 18, color: GOLD, characterSpacing: 30, font: 'Calibri' }),
      new TextRun({ text: `        ${dur}   ·   at ${at}`, size: 18, color: STEEL, font: 'Calibri' })
    ]
  }));
  kids.push(new Paragraph({
    spacing: { after: 120 },
    border: { bottom: { style: BorderStyle.SINGLE, size: 4, color: 'E2E8EF', space: 6 } },
    children: [new TextRun({ text: title, bold: true, size: 26, color: NAVY, font: 'Cambria' })]
  }));
}
function say(text) {
  kids.push(new Paragraph({
    spacing: { after: 130 }, indent: { left: 200 },
    children: [new TextRun({ text: text, size: 21, color: '1F2933', font: 'Calibri' })]
  }));
}
function cue(text) {
  kids.push(new Paragraph({
    spacing: { before: 60, after: 200 }, indent: { left: 200 },
    children: [
      new TextRun({ text: 'CUE   ', bold: true, size: 17, color: GOLD, characterSpacing: 20, font: 'Calibri' }),
      new TextRun({ text: text, italics: true, size: 20, color: MID, font: 'Calibri' })
    ]
  }));
}

// ── 1 ─────────────────────────────────────────────────────
slideHead(1, 'Referee Program Update', '0:40', '0:00');
say('Thank you. Ten minutes on where the referee program is, and we want to spend most of it on one number rather than all of them.');
say('We certified three thousand one hundred and forty-eight referees in 2026. Two hundred and ninety-two are already certified for 2027. A hundred and ten referees have been sent written feedback on their own games this year, and this month alone we are covering one thousand three hundred and eighty-four games.');
say('The recruiting side of this is working. The keeping side is where we need your help.');
cue('Do not read all four numbers slowly. Land 3,148 and 1,384, then move.');

// ── 2 ─────────────────────────────────────────────────────
slideHead(2, 'Where we finished 2026, and where 2027 stands', '0:55', '0:40');
say('Year end was thirty June. Three thousand one hundred and forty-eight certified referees at all levels. Twelve hundred and forty-one of those were brand new this year, and two hundred and sixty-eight were certified in another state and are working here.');
say('Since the first of July we have two hundred and ninety-two certified for 2027 — a hundred and ninety-three of them first-time referees, fifty-six recertified, and eight who came up through Game Facilitator into full referee.');
say('Seven new referee classes have run since July, with ten more scheduled through the twenty-third of September.');
cue('This slide is here so nobody thinks the problem is recruitment. Say that out loud, then turn the page.');

// ── 3 ─────────────────────────────────────────────────────
slideHead(3, '1,405 referees did not come back', '1:10', '1:35');
say('Fourteen hundred and five referees did not come back this year. Once you take out the people who moved out of state, net attrition is eleven ninety-two.');
say('A thousand and two of them were between thirteen and twenty years old. That is seventy-one percent of everyone we lost.');
say('Look at the other three bands — over forty, two hundred and twenty-eight. Thirty to forty, seventy-four. Twenty to thirty, thirty. The problem is almost entirely one age group.');
say('High school aged referees are the hardest to recruit and the quickest to leave. They are also the group least likely to have had anyone watch them work, tell them how it went, or notice when a game went badly.');
cue('Pause after "seventy-one percent." Let it sit. Everything after this slide is an answer to it.');

// ── 4 ─────────────────────────────────────────────────────
slideHead(4, 'Two ways in, one pathway', '1:25', '2:45');
say('So, two answers to that. Both of them are CREST, and they work as a pair.');
say('On the left, CREST Academy. A nine-week course taught inside the school day. Forty-five lessons, fifty minutes each, four phases. It ends on a certification target at day twenty and First Game Weekend at day forty-five, and nobody graduates without a badge, a crew, and a game already on the calendar. It is mapped to the 2020 Colorado Academic Standards for Physical Education, which means a district can adopt it as a course rather than us funding and staffing it alone. It is running now, first full year, at the school where we piloted it.');
say('On the right, CREST Team. At the start of each season CSA gives every Colorado club its own app, branded with their name, their colours and their logo. One app, three audiences. Coaches get session tools. Players get officiating put in front of them as a way to earn money and stay in the game they already love. Parents get education on the sideline, and on how their own player could start. And Referee Abuse Prevention reporting is built straight in, so an incident can be filed from the field.');
say('The row along the bottom is why they belong on the same slide. A club gets the app. A player sees officiating as something for them. A parent understands it and supports it. And that player becomes a referee who then gets badged and supported. That is the pathway, end to end.');
say('These are two of five CREST tools. All of them free, all of them work offline, all of them on any phone.');
cue('The Academy is how they are trained. CREST Team is how they are reached in the first place. Say that sentence if the room looks unclear.');

// ── 5 ─────────────────────────────────────────────────────
slideHead(5, 'What we now run on a tournament weekend', '1:05', '4:10');
say('The second answer is game day itself, because game day is where a referee decides whether to come back. This is CREST Game Day.');
say('Five things now run on every tournament weekend. Referees check in on arrival, so a site coordinator sees the whole crew before kickoff and knows who is missing. Referees post the score from the pitch, and it reaches a public board in seconds. Cautions and send-offs are filed on the phone, and a suspension carries to the next game automatically.');
say('There is a red Help button that reaches the coordinators at that specific field — their phone sounds, vibrates and emails at once. And at the end of the day a coordinator files hours and notes, which goes straight into Assignr for payment.');
say('One address for all of it, whichever tournament you are working.');
cue('Five items, one breath each. Do not narrate each one — the slide reads itself.');

// ── 6 ─────────────────────────────────────────────────────
slideHead(6, 'What a coordinator sees, mid morning', '0:55', '5:15');
say('This is what that looks like at twenty to ten on a Saturday. Fifty-seven games at that venue, forty-one crews checked in, three scores waiting to be confirmed, and one game with no crew at all — which somebody now knows about two hours before kickoff instead of at kickoff.');
say('On the right is what the referee has in their hand. Their game, their field, their division. A note that this match cannot end level. And a warning that a player on one of those two teams is suspended and must not play — before they walk out there.');
cue('The "no crew: 1" and the suspension warning are the two things worth pointing at. Nothing else.');

// ── 7 ─────────────────────────────────────────────────────
slideHead(7, 'From a touchline note to an email the referee reads', '1:35', '6:10');
say('This is CREST Ref Coach, and it is the piece with the most direct line to that retention number, so we want to spend a minute on it.');
say('A referee coach watches a game and writes a note on their phone at the field. It is rough — shorthand, dictated, half-punctuated, because they are watching a game while they write it. Historically that note went into a folder and the referee never saw it.');
say('Now it gets cleaned up into something readable, a coach reviews and approves it, and it goes to the referee as a written report. And we can see whether they opened it.');
say('You can see a real example. On the left is exactly what the coach typed. On the right is what the referee received. Nothing is invented — but the shorthand is expanded, and the dictation errors are fixed, so the referee gets something they can actually act on. A coach signs off on every single one before it sends.');
say('Across this season: eleven hundred and twenty-seven observations, two hundred and thirty-three referees, and at peak eleven coaches working at once. Six hundred and twenty of those came from our own tournaments. Five hundred and seven came from the USYS Presidents Cup, where the same system ran three days of a regional championship for referees from seven states.');
say('A hundred and ten referees have had a report sent. Twenty-eight have opened and acknowledged it. That last number is small, and it is the one we most want to grow.');
cue('If asked what "cleaned up" means: expands shorthand, fixes dictation errors, and a human coach approves every note before it sends. Nothing goes out unreviewed.');

// ── 8 ─────────────────────────────────────────────────────
slideHead(8, 'Five tournaments in ten days', '0:40', '7:45');
say('Briefly, for scale. Five tournaments this month on one system. Denver International Cup, done. Broomfield Shootout, Players Cup, Skyline Cup and Arsenal Cup still to come. One thousand three hundred and eighty-four games across seventeen venues.');
say('This Saturday, three of those tournaments run at the same time, at fourteen sites.');
cue('Do not read the table. Say 1,384 and "three tournaments, same Saturday, fourteen sites."');

// ── 9 ─────────────────────────────────────────────────────
slideHead(9, 'Where this goes, and what we need', '1:00', '8:25');
say('What is already moving: text alerts as well as email, so a referee who needs help is reached even when they are not in the app. Game Facilitator materials folded into CREST. CREST Academy into more schools this year. And Advanced League moving onto the same tools.');
say('Three asks.');
say('First, support to keep testing and building this out, so we end up with one complete referee resource instead of a referee needing four different sites — Assignr, OMS and the rest.');
say('Second, a commitment from the clubs and from CSA to a site coordinator or mentor for every club, at every event. Twelve of those slots are unfilled this weekend. When a venue has nobody, a referee in trouble reaches everybody or nobody, and neither is what we want.');
say('Third, agreement on how referee records are held long term — the observations, the feedback, the incident history. That is a decision for this committee, not for us.');
say('The referees we keep are the ones who felt somebody was paying attention. All of this is just infrastructure for paying attention.');
cue('End on the last sentence and stop. Do not add anything after it.');

// ── If asked ──────────────────────────────────────────────
kids.push(new Paragraph({ children: [new PageBreak()] }));
kids.push(new Paragraph({
  spacing: { after: 160 },
  border: { bottom: { style: BorderStyle.SINGLE, size: 6, color: 'D6DEE7', space: 8 } },
  children: [new TextRun({ text: 'If asked', bold: true, size: 30, color: NAVY, font: 'Cambria' })]
}));

const qa = [
  ['Does the AI write the feedback?',
   'No. A coach writes the note and a coach approves the final version. The system expands shorthand and fixes dictation errors so it reads properly. Nothing sends without a human approving it.'],
  ['Were the Presidents Cup referees ours?',
   'None of them were Colorado referees. It was a USYS regional championship in Boise with referees from seven states. It is in the total because it was the same system and the same coaching process, and the breakdown is on the slide.'],
  ['Why 1,384 games but only 17 venues?',
   'Saturday the fifteenth is three tournaments at once, so the same weekend counts venues across three separate events. Fourteen of those seventeen are live on that one day.'],
  ['Only 28 of 110 acknowledged. Is that good?',
   'No, and we are not going to dress it up. It tells us the report reaches them and most do not click the confirmation. Growing that number is the point of the next round of work.'],
  ['Who is doing the coaching?',
   'Referee coaches in the field, volunteering. Until recently they shared one login, so we cannot give you a clean historical headcount. Coaches now have individual logins, so from this weekend forward attribution is per coach.'],
  ['What does the twelve unfilled coordinator slots actually mean?',
   'It means at those venues this weekend, a referee who presses the Help button reaches the whole alert list rather than someone standing two fields away. It works, but it is the wrong shape.'],
  ['Is CREST Team actually live, or is it a plan?',
   'Live. Club apps are built and previewing now \u2014 Albion, Broomfield, Skyline, Pride and Colorado United among them. The plan is one for every Colorado club at the start of the season. It is free to the club and works offline.'],
  ['What happens to the data if this stops?',
   'That is the third ask. Right now the records live in the program\u2019s own system. Where they should live permanently, and who holds them, needs a decision from this committee.']
];

qa.forEach(function (r) {
  kids.push(new Paragraph({
    spacing: { before: 180, after: 50 },
    children: [new TextRun({ text: r[0], bold: true, size: 21, color: NAVY, font: 'Calibri' })]
  }));
  kids.push(new Paragraph({
    indent: { left: 200 },
    children: [new TextRun({ text: r[1], size: 20, color: '1F2933', font: 'Calibri' })]
  }));
});

kids.push(new Paragraph({
  spacing: { before: 400 },
  border: { top: { style: BorderStyle.SINGLE, size: 4, color: 'E2E8EF', space: 8 } },
  children: [new TextRun({
    text: 'Two figures to confirm before presenting: the seven-states count for Presidents Cup, and whether Advanced League is far enough along to say "moving onto."',
    italics: true, size: 19, color: STEEL, font: 'Calibri' })]
}));

const doc = new Document({
  creator: 'Colorado Soccer Referee Program',
  title: 'Referee Program Update — speaking script',
  sections: [{
    properties: {
      page: { size: { width: 12240, height: 15840 }, margin: { top: 1080, bottom: 1080, left: 1180, right: 1180 } }
    },
    children: kids
  }]
});

Packer.toBuffer(doc).then(function (b) {
  fs.writeFileSync('CREST-Gameday-Speaking-Script.docx', b);
  console.log('wrote CREST-Gameday-Speaking-Script.docx');
});
