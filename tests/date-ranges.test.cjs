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
  c.saveAppSettings({settings:{sourceCalendars,excludedDateRanges:[day]}});
  c.loadUserPreferences_();
  c.targetCalendarTimeZone='Europe/Berlin';
  c.UrlFetchApp={fetch:()=>({getResponseCode:()=>200,getContentText:()=>feed(...events)})};
  return c;
}

test('date ranges validate real dates and stay private to each account',()=>{
  const app=shared(),c=load(app,alice);
  assert.equal(c.getAppState().settings.excludedDateRanges.length,0);
  const ranges=[day,{from:'2028-02-29',to:'2028-03-01'}];
  c.saveAppSettings({settings:{excludedDateRanges:ranges}});
  for(const bad of [null,{},[],{from:'2099-01-01'}, {...day,from:'2099-01-03'},
    {...day,to:'2099-02-29'},{...day,to:'2099-04-31'},{...day,to:'2099-1-3'},
    {...day,to:'2099-01-03T00:00:00Z'},{...day,to:42}]) {
    assert.throws(()=>c.saveAppSettings({settings:{excludedDateRanges:[bad]}}),/Zeitraum/);
  }
  assert.deepEqual(JSON.parse(JSON.stringify(c.getAppState().settings.excludedDateRanges)),ranges);
  assert.equal(load(app,bob).getAppState().settings.excludedDateRanges.length,0);
});

test('both days count, but an event ending at the first midnight is outside',()=>{
  const c=setup();
  c.excludedDateRanges=[day,{from:'2099-03-01',to:'2099-03-03'}];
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
  c.excludedDateRanges=[{from:'2026-03-29',to:'2026-03-29'}];
  const text=feed(event('first',['DTSTART:20260328T230000Z']),event('next',['DTSTART:20260329T220000Z']));
  const ids=()=>Array.from(c.parseResponses_([[text]]),e=>e.getFirstPropertyValue('uid'));
  assert.deepEqual(ids(),['next']);
  c.targetCalendarTimeZone='UTC';
  assert.deepEqual(ids(),['first']);
});

test('date ranges apply to preview drafts without saving and cannot be bridged by merging',()=>{
  const c=setup(...[1,2,3].map(n=>event('day'+n,['SUMMARY:Dienst','DTSTART;VALUE=DATE:2099010'+n])));
  const preview=excludedDateRanges=>c.previewSynchronization({settings:{excludedDateRanges,consolidateMaxGapMinutes:2000}});
  assert.deepEqual(Array.from(preview([day]).events,e=>e.start),['2099-01-01','2099-01-03']);
  assert.equal(preview([]).events.length,1);
  assert.equal(c.getAppState().settings.excludedDateRanges.length,1);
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
  c.excludedDateRanges=[{from:'2099-01-01',to:'2099-01-02'},day];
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
  c.saveAppSettings({settings:{sourceCalendars,excludedDateRanges:[]}});
  c.startSync();
  assert.deepEqual(items.map(i=>i.id),['series','single']);
  assert.deepEqual(Array.from(items[0].recurrence),['RRULE:FREQ=DAILY;COUNT=4']);
  for(const removeEventsFromCalendar of [false,true]) {
    c.saveAppSettings({settings:{sourceCalendars,excludedDateRanges:[day],removeEventsFromCalendar}});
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
