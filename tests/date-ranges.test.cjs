const assert = require('node:assert/strict');
const {test} = require('node:test');
const {load,shared,alice,bob} = require('./helpers/apps-script.cjs');

const day = {from:'2099-01-02',to:'2099-01-02'};
const sourceCalendars = [['https://example.com/feed.ics','Dienstplan',null,'calendar-'+alice]];
const event = (id, lines) => ['BEGIN:VEVENT','UID:'+id,...lines,'END:VEVENT'].join('\r\n');
const feed = (...events) => ['BEGIN:VCALENDAR','VERSION:2.0',...events,'END:VCALENDAR'].join('\r\n');
const series = event('series',['DTSTART:20990101T080000Z','DURATION:PT1H','RRULE:FREQ=DAILY;COUNT=4']);

function setup(...events) {
  const c = load(shared(),alice);
  c.saveAppSettings({settings:{sourceCalendars,ignoreEvents:[day]}});
  c.loadUserPreferences_();
  c.targetCalendarTimeZone='Europe/Berlin';
  c.UrlFetchApp={fetch:()=>({getResponseCode:()=>200,getContentText:()=>feed(...events)})};
  return c;
}

test('date ranges validate real dates and stay private to each account',()=>{
  const app=shared(),c=load(app,alice);
  assert.equal(c.getAppState().settings.ignoreEvents.length,0);
  const ranges=[day,{from:'2028-02-29',to:'2028-03-01'}];
  c.saveAppSettings({settings:{ignoreEvents:ranges}});
  for(const bad of [{to:'2099-01-01'},{from:'2099-01-01'}, {...day,from:'2099-01-03'},
    {...day,to:'2099-02-29'},{...day,to:'2099-04-31'},{...day,to:'2099-1-3'},
    {...day,to:'2099-01-03T00:00:00Z'},{...day,to:42}]) {
    assert.throws(()=>c.saveAppSettings({settings:{ignoreEvents:[bad]}}),/Zeitraum/);
  }
  assert.deepEqual(JSON.parse(JSON.stringify(c.getAppState().settings.ignoreEvents)),ranges);
  assert.equal(load(app,bob).getAppState().settings.ignoreEvents.length,0);
});

test('both days count, but an event ending at the first midnight is outside',()=>{
  const c=setup();
  c.ignoreEvents=[day,{from:'2099-03-01',to:'2099-03-03'}];
  const text=feed(
    event('until midnight',['DTSTART:20990101T210000Z','DTEND:20990101T230000Z']),
    event('overnight',['DTSTART:20990101T210000Z','DTEND:20990101T230001Z']),
    event('point',['DTSTART:20990101T230000Z']),
    event('before',['DTSTART;VALUE=DATE:20990228','DTEND;VALUE=DATE:20990301']),
    event('spanning',['DTSTART;VALUE=DATE:20990228','DTEND;VALUE=DATE:20990305']),
    event('first',['DTSTART;VALUE=DATE:20990301']),
    event('last',['DTSTART:20990303T235959']),
    event('after',['DTSTART:20990304T000000']),
    event('foreign',['DTSTART;TZID=America/New_York:20990228T190000','DURATION:PT1H'])
  );
  const items=c.parseResponses_([[text]]);
  assert.deepEqual(Array.from(items,item=>item.getFirstPropertyValue('uid')),['until midnight','before','after']);
  assert.deepEqual(Array.from(c.icsEventsIds),['until midnight','before','after']);
});

test('the target calendar determines the day across a summer time transition',()=>{
  const c=setup();
  c.ignoreEvents=[{from:'2026-03-29',to:'2026-03-29'}];
  const text=feed(event('first',['DTSTART:20260328T230000Z']),event('next',['DTSTART:20260329T220000Z']));
  const ids=()=>Array.from(c.parseResponses_([[text]]),e=>e.getFirstPropertyValue('uid'));
  assert.deepEqual(ids(),['next']);
  c.targetCalendarTimeZone='UTC';
  assert.deepEqual(ids(),['first']);
});

test('date ranges apply to preview drafts without saving and cannot be bridged by merging',()=>{
  const c=setup(...[1,2,3].map(n=>event('day'+n,['SUMMARY:Dienst','DTSTART;VALUE=DATE:2099010'+n])));
  const preview=ignoreEvents=>c.previewSynchronization({settings:{ignoreEvents,consolidateMaxGapMinutes:2000}});
  assert.deepEqual(Array.from(preview([day]).events,e=>e.start),['2099-01-01','2099-01-03']);
  assert.equal(preview([]).events.length,1);
  assert.equal(c.getAppState().settings.ignoreEvents.length,1);
});

test('series use actual dates of moved instances and preserve source exclusions',()=>{
  const move=(from,to)=>event('series',['RECURRENCE-ID:2099010'+from+'T080000Z',
    'DTSTART:2099010'+to+'T100000Z','DURATION:PT1H','SUMMARY:Moved']);
  const c=setup();
  const text=feed(move(2,3),series.replace('END:VEVENT','EXDATE:20990104T080000Z\r\nEND:VEVENT'),move(3,2));
  const parsed=c.parseResponses_([[text]]);
  assert.equal(parsed.length,2);
  assert.deepEqual(Array.from(c.previewEvents_(parsed,'Dienstplan','Europe/Berlin'),e=>e.start),
    ['2099-01-01T08:00:00.000Z','2099-01-03T10:00:00.000Z']);
});

test('an all-day series keeps its original start and excludes only affected instances',()=>{
  const c=setup();
  c.ignoreEvents=[{from:'2099-01-01',to:'2099-01-02'},day];
  const text=feed(event('all',['DTSTART;VALUE=DATE:20990101','RRULE:FREQ=DAILY;COUNT=4']));
  const parsed=c.parseResponses_([[text]]);
  assert.deepEqual(Array.from(c.createEvent_(parsed[0],'Europe/Berlin').recurrence),
    ['RRULE:FREQ=DAILY;COUNT=4','EXDATE;VALUE=DATE:20990101','EXDATE;VALUE=DATE:20990102']);
  assert.deepEqual(Array.from(c.previewEvents_(parsed,'Dienstplan','Europe/Berlin'),e=>e.start),
    ['2099-01-03','2099-01-04']);
});

test('sync skips singles and excluded occurrences, then restores them after removing the range',()=>{
  const c=setup(series,event('single',['DTSTART:20990102T120000Z','DURATION:PT1H']));
  const items=[],removed=[];
  c.Calendar.Events={
    list:()=>({items:items.slice()}),
    insert:e=>{const item={...e,id:e.extendedProperties.private.id};items.push(item);return item;},
    update:(e,calendar,id)=>{const item=items.find(i=>i.id===id);Object.assign(item,e);return item;},
    patch:()=>assert.fail('an excluded instance must not be restored'),
    remove:(_,id)=>removed.push(id)
  };
  c.startSync();
  assert.deepEqual(items.map(i=>i.id),['series']);
  assert.deepEqual(Array.from(items[0].recurrence),['RRULE:FREQ=DAILY;COUNT=4','EXDATE:20990102T080000Z']);
  items.push({id:'hidden',status:'cancelled',recurringEventId:'series',originalStartTime:{dateTime:'2099-01-02T08:00:00Z'}});
  assert.equal(c.startSync().lastStats.added,0);
  items.pop();
  c.saveAppSettings({settings:{sourceCalendars,ignoreEvents:[]}});
  c.startSync();
  assert.deepEqual(items.map(i=>i.id),['series','single']);
  assert.deepEqual(Array.from(items[0].recurrence),['RRULE:FREQ=DAILY;COUNT=4']);
  for(const removeEventsFromCalendar of [false,true]) {
    c.saveAppSettings({settings:{sourceCalendars,ignoreEvents:[day],removeEventsFromCalendar}});
    c.startSync();
    assert.deepEqual(removed,removeEventsFromCalendar?['single']:[]);
  }
});

test('future-only sync does not extend a finite series when its next slot is excluded',()=>{
  const c=setup();
  c.onlyFutureEvents=true;
  c.startUpdateTime=c.ICAL.Time.fromString('2099-01-01T22:00:00Z');
  const [component]=c.parseResponses_([[feed(series)]]);
  const result=c.createEvent_(component,'Europe/Berlin');
  assert.equal(result.start.dateTime,'2099-01-03T08:00:00Z');
  assert.equal(result.end.dateTime,'2099-01-03T09:00:00Z');
  assert.deepEqual(Array.from(result.recurrence),['RRULE:FREQ=DAILY;COUNT=2']);
});

test('older standalone ranges become global rules alongside existing filters',()=>{
  const c=setup();
  const saved=c.readUserPreferences_({preferences:JSON.stringify({ignoreEvents:['Privat'],excludedDateRanges:[day]})});
  assert.deepEqual(JSON.parse(JSON.stringify(saved.ignoreEvents)),['Privat',day]);
  assert.equal('excludedDateRanges' in saved,false);
});

test('reject invalid calendar selections instead of applying the rule globally',()=>{
  const c=setup();
  for(const sourceIndex of [-1,1,0.5,'0',null]) {
    assert.throws(()=>c.saveAppSettings({settings:{sourceCalendars,ignoreEvents:[{...day,sourceIndex}]}}),/Kalenderquelle/);
  }
  assert.deepEqual(JSON.parse(JSON.stringify(c.getAppState().settings.ignoreEvents)),[day]);
});

test('preview and sync apply every criterion only to the selected subscription sharing a target',()=>{
  const c=setup();
  const sources=[['ROSTER','Dienstplan',null,'calendar-'+alice],['webcal://uni.example/secret','Dienstplan',null,'calendar-'+alice]];
  const rule={sourceIndex:1,...day,title:{$regex:'^chemie',$flags:'gi'},weekday:'Fr',start:'09:00',end:'10:00'};
  const settings={sourceCalendars:sources,ignoreEvents:[rule,'Privat'],consolidateEvents:false};
  c.saveAppSettings({settings,rosterUserId:'123',rosterUserToken:'saved'});
  const lesson=(id,title,start='20990102T080000Z',duration='PT1H')=>
    event(id,['SUMMARY:'+title,'DTSTART:'+start,'DURATION:'+duration]);
  c.getRosterICal_=()=>feed(lesson('own','Chemie DRK'),lesson('hidden','Privat'));
  c.UrlFetchApp={fetch:url=>{
    assert.equal(url,'https://uni.example/secret');
    return {getResponseCode:()=>200,getContentText:()=>feed(
      lesson('uni','Chemie Uni'),lesson('other','Biologie'),lesson('later','Chemie später','20990102T090000Z'),
      lesson('long','Chemie lang',undefined,'PT2H'),lesson('earlier','Chemie gestern','20990101T080000Z'),
      lesson('global','Privat Uni'))};
  }};
  const preview=ignoreEvents=>{
    const result=c.previewSynchronization({settings:{ignoreEvents}});
    assert.equal(result.errors.length,0);
    return Array.from(result.events,e=>e.title).sort();
  };
  const expected=['Biologie','Chemie DRK','Chemie gestern','Chemie lang','Chemie später'].sort();
  assert.deepEqual(preview(settings.ignoreEvents),expected);
  assert.deepEqual(preview([{...day,sourceIndex:0},'Privat']),expected.filter(t=>t!=='Chemie DRK').concat('Chemie Uni').sort());
  const writes=[];
  c.Calendar.Events={list:()=>({items:[]}),insert:e=>{writes.push(e.summary);return e;}};
  c.startSync();
  assert.deepEqual(writes.sort(),expected);
});

test('a calendar-only rule supports team feeds and never shifts when another source is inactive',()=>{
  const c=setup();
  c.saveAppSettings({settings:{sourceCalendars:[['ROSTER','Dienstplan'],...sourceCalendars],ignoreEvents:[{sourceIndex:1}]}});
  c.UrlFetchApp={fetch:()=>({getResponseCode:()=>200,getContentText:()=>feed(event('abonnement',['DTSTART:20990101T080000Z']))})};
  assert.equal(c.previewSynchronization({settings:{}}).events.length,0);
  c.saveAppSettings({settings:{sourceCalendars:[['TEAM_ROSTER:456','Dienstplan'],...sourceCalendars],ignoreEvents:[{sourceIndex:0}]},
    rosterUserId:'123',rosterUserToken:'saved'});
  c.getColleagueRosterICal_=()=>feed(event('team',['DTSTART:20990101T120000Z','SUMMARY:Team']));
  const preview=c.previewSynchronization({settings:{}});
  assert.equal(preview.errors.length,0);
  assert.deepEqual(Array.from(preview.events,e=>e.title),['Ohne Titel']);
});

test('weekday in a date rule is checked per occurrence and does not affect a second feed',()=>{
  const c=setup();
  c.ignoreEvents=[{from:'2099-01-01',to:'2099-01-04',sourceIndex:0,weekday:'Fr',title:'Kurs',start:'09:00'}];
  const text=series.replace('UID:series','UID:series\r\nSUMMARY:Kurs');
  const components=c.parseResponses_([[feed(text),null,0],[feed(text.replace('UID:series','UID:other')),null,1]]);
  const excluded=id=>Array.from(components.find(e=>e.getFirstPropertyValue('uid')===id).getAllProperties('exdate'),d=>d.toICALString());
  assert.deepEqual(excluded('series'),['EXDATE:20990102T080000Z']);
  assert.deepEqual(excluded('other'),[]);
});

test('a title-specific date rule checks the moved title even when the parent does not match',()=>{
  const c=setup();
  c.ignoreEvents=[{...day,title:'verschoben'}];
  const moved=event('series',['RECURRENCE-ID:20990103T080000Z','DTSTART:20990102T100000Z','DURATION:PT1H','SUMMARY:Verschoben']);
  const parsed=c.parseResponses_([[feed(series,moved)]]);
  assert.deepEqual(Array.from(c.previewEvents_(parsed,'Dienstplan','Europe/Berlin'),e=>e.start),
    ['2099-01-01T08:00:00.000Z','2099-01-02T08:00:00.000Z','2099-01-04T08:00:00.000Z']);
});
