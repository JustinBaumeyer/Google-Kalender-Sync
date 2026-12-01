const assert=require('node:assert/strict');
const {test}=require('node:test');
const {setup,day,roster}=require('./helpers/team-roster.cjs');
const {clock}=require('./helpers/legend-times.cjs');
const events=(c,feed)=>Array.from(new c.ICAL.Component(c.ICAL.parse(feed)).getAllSubcomponents('vevent'),component=>new c.ICAL.Event(component));
const legend=[
  {shortName:'IT',longName:'ITW (Tagdienst)',shiftTypeName:'Tagdienst',from:clock(8),to:clock(20),followingDaysTo:0},
  {shortName:'IN',longName:'ITW - Nachtdienst',shiftTypeName:'Nachtdienst',from:clock(20),to:clock(8),followingDaysTo:1}
];
function team(people){const body=roster(people);body.data.legendDuties.entries=legend;return body;}
// Night crew hands over to the own day shift, which hands over to the next night crew.
const groups={29:team([
  {id:123,name:'User, Own',days:[day('2026-11-20T00:00:00+01:00','IT')]},
  {id:456,name:'Meyer, Alex',days:[day('2026-11-20T00:00:00+01:00','IT')]},
  {id:789,name:'Night, Before',days:[day('2026-11-19T00:00:00+01:00','IN')]},
  {id:790,name:'Night, After',days:[day('2026-11-20T00:00:00+01:00','IN')]}
]),335:roster([])};
const ownShift={data:{key:{day:'2026-11-20T00:00:00+01:00'},rosterDetails:{tagesbemerkung:'Fortbildung ab 14 Uhr',entries:[
  {shortName:'IT',nameWorkplace:'ITW',nameRole:'NotSan',nameShiftType:'Tagdienst',bemerkungDienstelement:'Einweisung',from:'2026-11-20T07:00:00.000Z',to:'2026-11-20T19:00:00.000Z'}
]}}};
function context(settings={}){
  const env=setup({settings:{addRosterToCal:true,...settings},groups});
  env.c.loadUserPreferences_();
  const request=env.c.teamRosterRequest_(JSON.parse(env.c.generateRosterPayload_(undefined,true)),true);
  env.index=env.c.getTeamDutyIndex_(request.monthParams,request.from,request.to);
  env.own=()=>events(env.c,'BEGIN:VCALENDAR\n'+env.c.parseShiftToCal_(ownShift,{IT:legend[0]},env.index).blocks.map(env.c.shiftBlockToICal_).join('')+'END:VCALENDAR')[0];
  return env;
}

test('placeholders, optional parts and empty lines follow the documented rules',()=>{
  const {c}=setup();
  const render=(template,values)=>c.renderTemplate_(template,values);
  assert.equal(render('[Team: {team}]\n{typ}[ · {dauer}]',{typ:'Tagdienst'}),'Tagdienst');
  assert.equal(render('[Team: {team}]\nX',{team:'Bea'}),'Team: Bea\nX');
  assert.equal(render('Kopf\n\n{bemerkung}\n[ohne Platzhalter]',{}),'Kopf\n\n[ohne Platzhalter]');
  assert.equal(render('{bemerkung}',{bemerkung:'eins\nzwei'}),'eins\nzwei');
  assert.equal(c.renderTitleTemplate_('{code}\n{name}',{code:'IT',name:'a\nb'}),'IT a b');
  assert.deepEqual(Array.from(c.templateProblems_('{code} {fahrzeug} {fahrzeug} {}',true)),['Unbekannter Platzhalter {fahrzeug}.','Unbekannter Platzhalter {}.']);
});

test('separators next to an empty value go with it; text with words and separators between values stay',()=>{
  const {c}=setup();
  const render=(template,values)=>c.renderTemplate_(template,values);
  assert.equal(render('{team} · {ablösung}',{ablösung:'Bea'}),'Bea');
  assert.equal(render('{team} · {ablösung}',{team:'Al'}),'Al');
  assert.equal(render('Kopf\n{team} | {ablösung}',{}),'Kopf','a line of separators only disappears');
  assert.equal(render('{code} · {team} · {typ}',{code:'IT',typ:'Tag'}),'IT · Tag');
  assert.equal(render('Kopf · {team}',{}),'Kopf');
  assert.equal(render('[Team: {team}] | [Ablösung: {ablösung}]',{ablösung:'Bea'}),'Ablösung: Bea');
  assert.equal(render('[{team} / {ablösung}]',{team:'Al'}),'Al');
  assert.equal(render('{code}[ · {team} / {ablösung}]',{code:'IT',ablösung:'Bea'}),'IT · Bea','a kept part keeps the separator to the rest of the line');
  assert.equal(render('{code}[ · {team} / {ablösung}]',{code:'IT',team:'Al',ablösung:'Bea'}),'IT · Al / Bea');
  assert.equal(render('{code}[ · {team} / {ablösung}]',{code:'IT'}),'IT');
  assert.equal(render('{beginn}–{ende} · {name}',{name:'ITW'}),'ITW');
  assert.equal(render('{beginn}–{ende} · {name}',{beginn:'08:00',ende:'20:00',name:'ITW'}),'08:00–20:00 · ITW');
  assert.equal(render('08:00 - 20:00\nA, B · {team}',{}),'08:00 - 20:00\nA, B');
  assert.equal(c.renderTitleTemplate_('{code} · {person} · {typ}',{code:'IT',typ:'Tag'}),'IT · Tag');
});

test('divider lines go with the empty parts next to them and stay between parts that remain',()=>{
  const {c}=setup();
  const render=(template,values)=>c.renderTemplate_(template,values);
  const template='{name}\n-----\n{bemerkung}\n-----\n[Team: {team}]';
  assert.equal(render(template,{name:'ITW',bemerkung:'Notiz',team:'Bea'}),'ITW\n-----\nNotiz\n-----\nTeam: Bea');
  assert.equal(render(template,{name:'ITW',team:'Bea'}),'ITW\n-----\nTeam: Bea','two dividers around an empty part become one');
  assert.equal(render(template,{name:'ITW',bemerkung:'Notiz'}),'ITW\n-----\nNotiz','a divider before an empty end goes');
  assert.equal(render(template,{name:'ITW'}),'ITW');
  assert.equal(render('{bemerkung}\n=====\n{name}',{name:'ITW'}),'ITW','a divider before an empty start goes');
  assert.equal(render('{name}\n\n{bemerkung}\n\n{typ}',{name:'ITW',typ:'Tag'}),'ITW\n\nTag','empty lines count as dividers');
  assert.equal(render('Kopf\n\n-----\n\nFuß',{}),'Kopf\n\n-----\n\nFuß','written layout without empty parts stays');
  assert.equal(render('{name}\n\n-----\n\n{bemerkung}\n\n-----\n\n{typ}',{name:'ITW',typ:'Tag'}),'ITW\n\n-----\n\nTag');
});

test('settings saved with the former crew switches keep exactly the text they showed',()=>{
  const event=context({addTeamPartner:true,addRelief:true}).own();
  assert.equal(event.summary,'IT | ITW (NotSan)');
  assert.equal(event.description,'ITW (Tagdienst)\nTagdienst · 12h00\nEinweisung\nTeam: Alex Meyer\nAblösung: After Night');
});

test('crew lines are worked out only when a template uses them, for own and colleague duties',()=>{
  const plain=context();
  assert.equal(plain.c.teamCrewWanted_(),false);
  assert.equal(plain.own().description,'ITW (Tagdienst)\nTagdienst · 12h00\nEinweisung','the day note is not part of the events');
  assert.equal(context({addRelief:true}).own().description.includes('Übernahme'),false);
  const chosen=context({addTeamPartner:true,addRelief:true,descriptionTemplate:'{name}'});
  assert.equal(chosen.own().description,'ITW (Tagdienst)','a saved template wins over the former switches');
  assert.equal(chosen.c.teamCrewWanted_(),false);
  const {c,own}=context({descriptionTemplate:'{name}\n{typ}[ · {dauer}]\n[Übernahme von: {übernahme}]\n{hinweis}'});
  assert.match(own().description,/Übernahme von: Before Night/);
  assert.doesNotMatch(own().description,/Ablösung/);
  const colleague=events(c,c.getColleagueRosterICal_('456',true))[0];
  assert.match(colleague.description,/Übernahme von: Before Night/);
});

test('own templates shape titles and descriptions; provisional duties keep their prefix',()=>{
  const settings={rosterTitleTemplate:'{beginn}–{ende} {code}',colleagueTitleTemplate:'{person}: {name}',
    descriptionTemplate:'Crew: {team}\n[Ich löse ab: {übernahme}]\n{rolle}\n{hinweis}'};
  const {c,own}=context(settings);
  const event=own();
  assert.equal(event.summary,'08:00–20:00 IT');
  assert.equal(event.description,'Crew: Alex Meyer\nIch löse ab: Before Night\nNotSan');
  const colleague=events(c,c.getColleagueRosterICal_('456',true))[0];
  assert.equal(colleague.summary,'Alex Meyer: ITW (Tagdienst)');
  assert.match(colleague.description,/^Crew: Own User\nIch löse ab: Before Night\nPlanzeiten aus der Legende/);
  const request=c.teamRosterRequest_(JSON.parse(c.generateRosterPayload_(undefined,true)),false);
  const rosters=c.loadTeamRosters_(request.monthParams,request.from,request.to,true);
  const tentative=c.tentativeRosterDuties_(rosters,request,['2026-11'],c.getTeamDutyIndex_(request.monthParams,request.from,request.to));
  assert.equal(c.shiftBlockTitle_(tentative.blocks[0]),'Vorläufig: 08:00–20:00 IT');
  c.rosterTitleTemplate='[{rolle}]';
  assert.equal(c.shiftBlockTitle_(tentative.blocks[0]),'Vorläufig: IT','an empty title falls back to the code');
});

test('consolidated blocks name a follow-up once, even with times in the title, and merge the crews',()=>{
  const {c}=context({rosterTitleTemplate:'{code} {beginn}',consolidateEvents:true});
  const block=(start,end,team)=>c.shiftBlock_({code:'RB',arbeitsplatz:'Wache',typ:'Rufbereitschaft',crew:{team},start:new Date(start),end:new Date(end)});
  const merged=c.consolidateShiftBlocks_([block('2026-11-20T05:00:00Z','2026-11-21T05:00:00Z',['Bea']),block('2026-11-21T05:00:00Z','2026-11-22T05:00:00Z',['Chris'])]);
  assert.equal(merged.length,1);
  assert.deepEqual(Array.from(merged[0].fields.team),['Bea','Chris']);
  assert.equal(c.shiftBlockTitle_(merged[0]),'RB 06:00');
});

test('saving refuses unknown placeholders and oversized templates',()=>{
  const {c}=setup();
  assert.throws(()=>c.validatePreferences_({descriptionTemplate:'{typ}\n{fahrzeug}'}),/Beschreibungsvorlage: Unbekannter Platzhalter \{fahrzeug\}/);
  assert.throws(()=>c.validatePreferences_({rosterTitleTemplate:'x'.repeat(301)}),/höchstens 300 Zeichen/);
  c.validatePreferences_({rosterTitleTemplate:'{code}',colleagueTitleTemplate:'{person}',descriptionTemplate:''});
});

test('whom the first day relieves is found: the team data starts the evening before, imports do not',()=>{
  const {c,requests}=context({descriptionTemplate:'[Übernahme von: {übernahme}]'});
  const months=JSON.parse(c.generateRosterPayload_(undefined,true));
  const plain=c.teamRosterRequest_(months,false,false),wide=c.teamRosterRequest_(months,false,true);
  assert.equal(plain.from,'2026-09-30T22:00:00.000Z');
  assert.equal(wide.from,'2026-09-29T22:00:00.000Z','midnight of 30 September in Berlin');
  assert.equal(wide.monthParams[0],wide.from,'planning groups of September are asked for too');
  assert.equal(wide.firstDay,'2026-10-01');
  requests.length=0;
  c.getColleagueRosterICal_('456',true);
  const rosterCalls=requests.filter(row=>row.url.includes('team-duty/roster/'));
  assert.ok(rosterCalls.length>0);
  assert.ok(rosterCalls.every(row=>row.payload.teamDuty.from==wide.from));
});

test('templates saved with the retired day note load without it and stay valid',()=>{
  const {c,app}=setup();
  const saved=['{name}','{bemerkung}','{tagesbemerkung}','[Tag: {tagesbemerkung}][ · {typ}]','Notiz {tagesbemerkung} Ende','[Team: {team}]'].join('\n');
  app.users.get('alice@example.com').set('preferences',JSON.stringify({descriptionTemplate:saved,rosterTitleTemplate:'{code} {tagesbemerkung}'}));
  const settings=c.readUserPreferences_();
  assert.equal(settings.descriptionTemplate,['{name}','{bemerkung}','[ · {typ}]','Notiz Ende','[Team: {team}]'].join('\n'));
  assert.equal(settings.rosterTitleTemplate,'{code}','separators beside the retired placeholder go with it');
  assert.equal(c.withoutRetiredPlaceholders_('{code} · {tagesbemerkung} · {typ}\n{tagesbemerkung} | {name}'),'{code} · {typ}\n{name}');
  assert.equal(c.withoutRetiredPlaceholders_('{name}\n[Anschluss: {anschluss}]\n{typ} · {Anschluss:einzeln}\n- {anschluss|keine}\n{hinweis}'),'{name}\n{typ}\n{hinweis}','however the retired placeholder was written');
  assert.equal(c.readUserPreferences_().descriptionTemplate.includes('anschluss'),false);
  assert.throws(()=>c.validatePreferences_({descriptionTemplate:'{tagesbemerkung}'}),/Unbekannter Platzhalter \{tagesbemerkung\}/);
});

test('placeholders take fallbacks, forms, any spelling of umlauts, nesting and escapes',()=>{
  const {c}=setup();
  const render=(template,values)=>c.renderTemplate_(template,values);
  assert.equal(render('{rolle|ohne Rolle} · {code}',{code:'IT'}),'ohne Rolle · IT');
  assert.equal(render('[Rolle: {rolle|–}]',{}),'Rolle: –','a fallback keeps its optional part');
  assert.equal(render('{Abloesung} / {TEAM} / {uebernahme}',{ablösung:['Bea'],team:['Al','Cy'],übernahme:'Di'}),'Bea / Al, Cy / Di');
  assert.equal(render('Team ({team:anzahl}): {team}',{team:['Al','Cy']}),'Team (2): Al, Cy');
  assert.equal(render('Kopf\n[Team ({team:anzahl})]',{team:[]}),'Kopf','no entries count as empty');
  assert.equal(render('mit {team:einzeln}',{team:['Al','Cy']}),'mit Al\nmit Cy','one line per entry');
  assert.equal(render('Kopf\n[mit {team:einzeln}]',{team:[]}),'Kopf');
  assert.equal(render('[mit {team:einzeln}]',{team:['Al','Cy']}),'mit Al\nmit Cy');
  assert.equal(render('{bemerkung:einzeln}!',{bemerkung:['eins','zwei']}),'eins!\nzwei!');
  assert.equal(render('[Team: {team}[ · Ablösung: {ablösung}]]',{team:['Al']}),'Team: Al');
  assert.equal(render('[Team: {team}[ · Ablösung: {ablösung}]]',{team:['Al'],ablösung:['Bea']}),'Team: Al · Ablösung: Bea');
  assert.equal(render('[Team: {team}[ · Ablösung: {ablösung}]]',{ablösung:['Bea']}),'Team: Ablösung: Bea','the inner value keeps the outer part');
  assert.equal(render('\\[fest\\] \\{code\\} {code}',{code:'IT'}),'[fest] {code} IT');
  assert.equal(render('{datum:kurz} {wochentag:kurz}',{datum:'20.11.2026','datum:kurz':'20.11.',wochentag:'Freitag','wochentag:kurz':'Fr'}),'20.11. Fr');
  assert.equal(render('**fett** und *so* im Titel',{}),'**fett** und *so* im Titel','titles know no formatting');
});

test('problems name the placeholder, suggest the nearest one and list the possible forms',()=>{
  const {c}=setup();
  assert.deepEqual(Array.from(c.templateProblems_('{teem} {ab} {zzzzz} {team:liste} {code:kurz} {datum:kurz} {team:einzeln}',true)),[
    'Unbekannter Platzhalter {teem}. Meintest du {team}?',
    'Unbekannter Platzhalter {ab}. Meintest du {ablösung}?',
    'Unbekannter Platzhalter {zzzzz}.',
    '{team} kennt die Form „liste“ nicht. Möglich: {team:einzeln}, {team:anzahl}.',
    '{code} kennt die Form „kurz“ nicht. Dieser Platzhalter hat keine weiteren Formen.'
  ]);
  assert.deepEqual(Array.from(c.templateProblems_('[x](https://example.com/{nix})',true)),['Unbekannter Platzhalter {nix}.']);
  assert.throws(()=>c.validatePreferences_({rosterTitleTemplate:'{code:kurz}'}),/Titelvorlage für eigene Dienste: \{code\} kennt die Form/);
});

test('a description without formatting stays plain text, whatever its values contain',()=>{
  const {c}=setup();
  const values={name:'A & B <1>',bemerkung:['**kein** Markdown','- auch nicht'],team:['Al']};
  assert.equal(c.renderDescriptionTemplate_('{name}\n{bemerkung}\n[Team: {team}]',values),'A & B <1>\n**kein** Markdown\n- auch nicht\nTeam: Al');
  assert.equal(c.renderDescriptionTemplate_('-----\n* * *\nNotiz_mit_unterstrich 5*3',{}),'-----\n* * *\nNotiz_mit_unterstrich 5*3');
});

test('Markdown in a description becomes the HTML Google Calendar renders; values are escaped',()=>{
  const {c}=setup();
  const html=(template,values)=>c.renderDescriptionTemplate_(template,values);
  assert.equal(html('**{name}**\n*{typ}*[ · {dauer}]',{name:'A & B <1>',typ:'Tag'}),'<b>A &amp; B &lt;1&gt;</b><br><i>Tag</i>');
  assert.equal(html('**Notiz:** {bemerkung}',{bemerkung:['**roh**','zwei']}),'<b>Notiz:</b> **roh**<br>zwei','values never turn into formatting');
  assert.equal(html('# Team\n- {team:einzeln}\n\nEnde',{team:['Bea','Emre']}),'<b>Team</b><ul><li>Bea</li><li>Emre</li></ul><br>Ende');
  assert.equal(html('# Team\n- {team:einzeln}\n\nEnde',{}),'<b>Team</b><br><br>Ende');
  assert.equal(html('1. erst\n2. dann\n- Punkt',{}),'<ol><li>erst</li><li>dann</li></ol><ul><li>Punkt</li></ul>');
  assert.equal(html('[**Ablösung:** {ablösung}]\n**{team}**\nx *y*',{}),'x <i>y</i>','formatting around nothing leaves nothing');
  assert.equal(html('[Karte](https://maps.example/?q={arbeitsplatz})',{arbeitsplatz:'Wache 2 & "3"'}),'<a href="https://maps.example/?q=Wache%202%20%26%20%223%22">Karte</a>');
  assert.equal(html('[{person}](https://example.com) *x*',{}),'<i>x</i>','a link without text is left out');
  assert.equal(html('[Klick](javascript:alert(1)) *x*',{}),'[Klick](javascript:alert(1)) <i>x</i>','only web, mail and phone addresses become links');
  assert.equal(html('_kursiv_ und snake_case_name und \\*kein\\* **fett**',{}),'<i>kursiv</i> und snake_case_name und *kein* <b>fett</b>');
});

test('formatted templates reach the calendar event, and crew placeholders count in any spelling',()=>{
  const {c,own}=context({descriptionTemplate:'**{name}** ({wochentag:kurz}, {datum})\n- {Team:einzeln}\n[*Ablösung:* {abloesung|niemand}]'});
  assert.equal(c.teamCrewWanted_('team'),true);assert.equal(c.teamCrewWanted_('ablösung'),true);assert.equal(c.teamCrewWanted_('übernahme'),false);
  assert.equal(own().description,'<b>ITW (Tagdienst)</b> (Fr, 20.11.2026)<ul><li>Alex Meyer</li></ul><i>Ablösung:</i> After Night');
  c.rosterTitleTemplate='{wochentag} {datum:kurz} {code}';
  assert.equal(own().summary,'Freitag 20.11. IT');
});

test('a chain of merged duties is relieved at its end and relieves at its start',()=>{
  const {c}=context({consolidateEvents:true,rosterTitleTemplate:'{code} {team}'});
  const block=(day,crew)=>c.shiftBlock_({code:'RB',arbeitsplatz:'Wache',typ:'Rufbereitschaft',crew,start:new Date('2026-11-'+day+'T05:00:00Z'),end:new Date('2026-11-'+(day+1)+'T05:00:00Z')});
  const merged=c.consolidateShiftBlocks_([
    block(20,{team:['B'],ablösung:['C'],übernahme:['A']}),
    block(21,{team:['C'],ablösung:['D'],übernahme:['B']}),
    block(22,{team:['D'],ablösung:['E'],übernahme:['C']})
  ]);
  assert.equal(merged.length,1);
  assert.deepEqual(Array.from(merged[0].fields.team),['B','C','D']);
  assert.deepEqual(Array.from(merged[0].fields['ablösung']),['E'],'handovers inside the chain are not its relief');
  assert.deepEqual(Array.from(merged[0].fields['übernahme']),['A']);
});

test('duties with the same title but different codes stay separate events',()=>{
  for(const consolidate of [true,false]){
    const {c}=context({consolidateEvents:consolidate,rosterTitleTemplate:'{arbeitsplatz}',oncallAsFree:true});
    const block=(code,typ,start,end)=>c.shiftBlock_({code,arbeitsplatz:'ITW',typ,start:new Date(start),end:new Date(end),transparent:typ=='Rufbereitschaft'});
    const feed='BEGIN:VCALENDAR\n'+c.consolidateShiftBlocks_([block('IT','Tagdienst','2026-11-20T07:00:00Z','2026-11-20T19:00:00Z'),block('RB','Rufbereitschaft','2026-11-20T19:00:00Z','2026-11-21T05:00:00Z')]).map(c.shiftBlockToICal_).join('')+'END:VCALENDAR';
    const vevents=c.consolidateVevents_(new c.ICAL.Component(c.ICAL.parse(feed)).getAllSubcomponents('vevent'));
    assert.equal(vevents.length,2);
    assert.equal(String(vevents[1].getFirstPropertyValue('transp')),'TRANSPARENT');
    assert.ok(vevents.every(event=>!event.hasProperty('x-dpsync-keep-separate')),'the marker never becomes part of what an event is compared by');
  }
});
