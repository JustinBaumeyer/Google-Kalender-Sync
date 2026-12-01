const assert=require('node:assert/strict');
const {test}=require('node:test');
const {setup,day,roster}=require('./helpers/team-roster.cjs');
const {clock}=require('./helpers/legend-times.cjs');
const events=(c,feed)=>Array.from(new c.ICAL.Component(c.ICAL.parse(feed)).getAllSubcomponents('vevent'),component=>new c.ICAL.Event(component));
const legend=[
  {shortName:'IT',longName:'ITW (Tagdienst)',shiftTypeName:'Tagdienst',from:clock(8),to:clock(20),followingDaysTo:0},
  {shortName:'IN',longName:'ITW - Nachtdienst',shiftTypeName:'Nachtdienst',from:clock(20),to:clock(8),followingDaysTo:1},
  {shortName:'RB',longName:'Rufbereitschaft 24',shiftTypeName:'Rufbereitschaft',from:clock(6),to:clock(6),followingDaysTo:1},
  {shortName:'FX',longName:'Fortbildung',shiftTypeName:'Ausbildung',isFlexiTime:true},
  {shortName:'UL',longName:'Urlaub',shiftTypeName:'Abwesenheit'}
];
function team(people){const body=roster(people);body.data.legendDuties.entries=legend;return body;}
// The own roster shows November only; December and January are still being planned.
function ownMonths(c,published){
  return month=>({
    rosterDetails:published.filter(shift=>shift.from>=month.begin&&shift.from<=month.end).map(shift=>({data:{key:{day:shift.from},rosterDetails:{entries:[{nameWorkplace:'ITW',nameShiftType:'Tagdienst',...shift}]}}})),
    rosterUrlaubEinsatzwunsch:{data:{data:[{item2:{data:[]}}],legendDuties:{entries:legend}}}
  });
}
function run(options={}){
  const own=options.own||[{shortName:'IT',from:'2026-11-20T07:00:00.000Z',to:'2026-11-20T19:00:00.000Z'}];
  const groups=options.groups||{29:team([
    {id:123,name:'User, Own',days:[day('2026-11-20T00:00:00+01:00','IT'),day('2026-12-05T00:00:00+01:00','IT'),day('2026-12-06T00:00:00+01:00','UL'),day('2026-12-07T00:00:00+01:00','FX'),day('2027-01-04T00:00:00+01:00','IN')]},
    {id:456,name:'Meyer, Alex',days:[day('2026-12-05T00:00:00+01:00','IT')]},
    {id:789,name:'Müller, Bea',days:[day('2026-12-05T00:00:00+01:00','IN')]}
  ]),335:roster([])};
  const env=setup({settings:{addRosterToCal:true,addAbsences:false,addTentativeRoster:true,...options.settings},groups,response:options.response,now:options.now});
  const {c}=env;env.app.logs=[];c.loadUserPreferences_();
  const teamFetch=c.UrlFetchApp.fetch;
  c.UrlFetchApp.fetch=(url,request)=>url.endsWith('rosters/preload')
    ?{getResponseCode:()=>200,getContentText:()=>JSON.stringify(JSON.parse(request.payload).map(ownMonths(c,own)))}
    :teamFetch(url,request);
  env.feed=()=>events(c,c.getRosterICal_(true));
  return env;
}

test('months the own roster does not show yet come from the team view, marked as provisional',()=>{
  const {feed,app}=run({settings:{addTeamPartner:true,addRelief:true}});
  const result=feed();
  assert.deepEqual(result.map(event=>event.summary).sort(),['IT | ITW','Vorläufig: FX | Fortbildung','Vorläufig: IN | ITW - Nachtdienst','Vorläufig: IT | ITW (Tagdienst)']);
  const december=result.find(event=>event.summary=='Vorläufig: IT | ITW (Tagdienst)');
  assert.equal(december.startDate.toJSDate().toISOString(),'2026-12-05T07:00:00.000Z');
  assert.equal(december.endDate.toJSDate().toISOString(),'2026-12-05T19:00:00.000Z');
  assert.match(december.description,/noch nicht veröffentlicht/);
  assert.match(december.description,/Team: Alex Meyer/);
  assert.match(december.description,/Ablösung: Bea Müller/);
  const flexible=result.find(event=>event.summary.startsWith('Vorläufig: FX'));
  assert.equal(flexible.startDate.isDate,true);
  assert.ok(app.logs.includes('[alice] Provisional duties from the team view: 3 (2026-12, 2027-01)'),app.logs.join('\n'));
});

test('without the setting the own roster stays as published and asks the team view nothing',()=>{
  const {feed,requests}=run({settings:{addTentativeRoster:false}});
  assert.deepEqual(feed().map(event=>event.summary),['IT | ITW']);
  assert.equal(requests.filter(row=>row.url.includes('team-duty')).length,0);
});

test('once a month is published, a matching duty keeps its event and the provisional title goes',()=>{
  const before=run().feed().find(event=>event.summary.startsWith('Vorläufig: IT'));
  const own=[{shortName:'IT',from:'2026-11-20T07:00:00.000Z',to:'2026-11-20T19:00:00.000Z'},{shortName:'IT',from:'2026-12-05T07:00:00.000Z',to:'2026-12-05T19:00:00.000Z'}];
  const after=run({own}).feed();
  assert.equal(after.some(event=>event.summary.startsWith('Vorläufig: IT')),false);
  assert.equal(after.find(event=>event.startDate.toJSDate().toISOString()=='2026-12-05T07:00:00.000Z').uid,before.uid);
  assert.ok(after.some(event=>event.summary=='Vorläufig: IN | ITW - Nachtdienst'),'January is still provisional');
});

test('a month counts as published by its own duties, ignored codes and past months never do',()=>{
  const {c}=run();
  const months=JSON.parse(c.generateRosterPayload_(undefined,true));
  const shift=(shortName,from)=>({data:{rosterDetails:{entries:[{shortName,from}]}}});
  assert.deepEqual(c.unpublishedRosterMonths_([{rosterDetails:[]}],months),['2026-11','2026-12','2027-01']);
  assert.deepEqual(c.unpublishedRosterMonths_([{rosterDetails:[shift('IT','2026-11-30T23:30:00.000Z'),shift('UL','2026-12-02T07:00:00.000Z')]}],months),['2026-11','2027-01']);
});

test('provisional and published on-call days never merge into one event',()=>{
  const own=[{shortName:'RB',nameShiftType:'Rufbereitschaft',from:'2026-11-30T05:00:00.000Z',to:'2026-12-01T05:00:00.000Z'}];
  const groups={29:team([{id:123,name:'User, Own',days:[day('2026-12-01T00:00:00+01:00','RB'),day('2026-12-02T00:00:00+01:00','RB')]}]),335:roster([])};
  const result=run({own,groups}).feed();
  assert.deepEqual(result.map(event=>[event.summary,event.startDate.toJSDate().toISOString(),event.endDate.toJSDate().toISOString()]),[
    ['RB | ITW','2026-11-30T05:00:00.000Z','2026-12-01T05:00:00.000Z'],
    ['Vorläufig: RB | Rufbereitschaft 24','2026-12-01T05:00:00.000Z','2026-12-03T05:00:00.000Z']
  ]);
});

test('an incomplete team view stops the own roster instead of deleting provisional duties',()=>{
  const response=url=>url.endsWith('team-duty/roster/123')?{status:500,body:{}}:null;
  assert.throws(()=>run({response}).feed(),/Teamübersicht konnte nicht vollständig geladen werden/);
  // When every month is published, the team view only adds notes and may be incomplete.
  const own=['2026-11','2026-12','2027-01'].map(month=>({shortName:'IT',from:month+'-10T07:00:00.000Z',to:month+'-10T19:00:00.000Z'}));
  assert.equal(run({own,response,settings:{addTeamPartner:true}}).feed().length,3);
});

test('a duty counts once when the own row is in several planning groups',()=>{
  const row=()=>({id:123,name:'User, Own',days:[day('2026-12-05T00:00:00+01:00','IT'),day('2026-12-07T00:00:00+01:00','FX')]});
  for(const consolidateEvents of [true,false]){
    const result=run({groups:{29:team([row()]),335:team([row()])},settings:{consolidateEvents}}).feed();
    assert.deepEqual(result.map(event=>event.summary).sort(),['IT | ITW','Vorläufig: FX | Fortbildung','Vorläufig: IT | ITW (Tagdienst)']);
    assert.equal(new Set(result.map(event=>event.uid)).size,3);
  }
});

test('provisional events leave the calendar once the month is published, also those already past',()=>{
  const own=[{shortName:'IT',from:'2026-11-20T07:00:00.000Z',to:'2026-11-20T19:00:00.000Z'}];
  const groups={29:team([{id:123,name:'User, Own',days:[day('2026-12-03T00:00:00+01:00','IT'),day('2026-12-04T00:00:00+01:00','FX'),day('2026-12-20T00:00:00+01:00','IT')]}]),335:roster([])};
  const env=run({own,groups,now:'2026-12-01T09:00:00Z'});
  const {c,app,target}=env,stored=[];
  c.saveAppSettings({settings:{...c.readUserPreferences_(),sourceCalendars:[['ROSTER','Dienstplan',5,target]]},rosterUserId:'123',rosterUserToken:'saved-token'});
  c.loadUserPreferences_();
  c.Calendar.Events={
    list:()=>({items:stored.slice()}),
    insert:event=>{const saved={...JSON.parse(JSON.stringify(event)),id:'event-'+(stored.length+1)+'-'+Math.round(app.clock.now/1000)};stored.push(saved);return saved;},
    update:(event,calendar,id)=>{const index=stored.findIndex(item=>item.id==id);stored[index]={...JSON.parse(JSON.stringify(event)),id};return stored[index];},
    remove:(calendar,id)=>{stored.splice(stored.findIndex(item=>item.id==id),1);}
  };
  c.runSync_();
  const titles=()=>stored.map(event=>event.summary).sort();
  assert.deepEqual(titles(),['IT | ITW','Vorläufig: FX | Fortbildung','Vorläufig: IT | ITW (Tagdienst)','Vorläufig: IT | ITW (Tagdienst)']);
  assert.ok(stored.every(event=>(event.extendedProperties.private.tentative=='true')==event.summary.startsWith('Vorläufig')));
  // Published on 7 December: the real duties differ from the plan times, and two are already over.
  app.clock.now=Date.parse('2026-12-07T09:00:00Z');
  own.push({shortName:'IT',from:'2026-12-03T06:30:00.000Z',to:'2026-12-03T18:30:00.000Z'},{shortName:'FX',from:'2026-12-04T08:00:00.000Z',to:'2026-12-04T15:00:00.000Z'},{shortName:'IT',from:'2026-12-20T07:00:00.000Z',to:'2026-12-20T19:00:00.000Z'});
  c.runSync_();
  assert.equal(stored.some(event=>event.summary.startsWith('Vorläufig')),false,titles().join(' / '));
  assert.ok(stored.some(event=>event.summary=='IT | ITW'&&event.start.dateTime.startsWith('2026-12-20')&&!event.extendedProperties.private.tentative),'the duty with unchanged times keeps its event without the mark');
});

test('a run remembers the next own duty for the editor preview, in the account cache only',()=>{
  const env=run({settings:{descriptionTemplate:'{name}\n[Team: {team}]'},now:'2026-11-11T09:00:00Z'}),{c}=env,store=new Map(),ttl=[];
  c.CacheService={getUserCache:()=>({get:key=>store.get(key)??null,put:(key,value,seconds)=>{store.set(key,value);ttl.push(seconds);},remove:key=>store.delete(key),removeAll:()=>{}})};
  env.feed();
  const duty=c.readPreviewDuty_();
  assert.equal(duty.values.code,'IT');assert.equal(duty.values.datum,'20.11.2026');assert.equal(duty.values.beginn,'08:00');
  assert.equal(duty.tentative,false);
  assert.deepEqual(JSON.parse(JSON.stringify(duty.crew)),{team:true,'ablösung':false,'übernahme':false});
  assert.deepEqual(ttl,[21600]);
  // A team view that could not be read leaves the crew unknown, not empty.
  const failing=run({settings:{descriptionTemplate:'{name}\n[Team: {team}]',addTentativeRoster:false},now:'2026-11-11T09:00:00Z',response:url=>url.endsWith('team-duty/roster/123')?{status:500,body:{}}:null});
  failing.c.CacheService=c.CacheService;failing.feed();
  assert.deepEqual(JSON.parse(JSON.stringify(c.readPreviewDuty_().crew)),{team:false,'ablösung':false,'übernahme':false});
  env.feed();
  // A preview or connection test must not replace it with a duty that lacks its crew.
  store.set('previewDuty','"kept"');c.teamCrewSuspended=true;env.feed();
  assert.equal(store.get('previewDuty'),'"kept"');
  assert.equal(c.readPreviewDuty_(),null,'anything that is not a duty is ignored');
});
