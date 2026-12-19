const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const {test,before,after} = require('node:test');
const {chromium} = require('playwright');
const vm = require('node:vm');
const {load,shared,alice,bob} = require('./helpers/apps-script.cjs');
const {entry:annualEntry,services:annualServices}=require('./helpers/annual-roster.cjs');
const {setup:teamSetup,roster:teamRoster,day:teamDay}=require('./helpers/team-roster.cjs');
let browser;
// CI keeps these pictures as an artifact, so interface changes can be reviewed.
const screenshots=process.env.UI_SCREENSHOT_DIR || require('node:os').tmpdir();
fs.mkdirSync(screenshots,{recursive:true});
const shot=name=>path.join(screenshots,'dienstplan-'+name+'.png');
before(async()=>{
  browser=await chromium.launch({headless:true,
    ...(process.env.PLAYWRIGHT_CHROMIUM_EXECUTABLE_PATH ? {executablePath:process.env.PLAYWRIGHT_CHROMIUM_EXECUTABLE_PATH} : {}),
    args:['--no-sandbox'],
  });
});
after(async()=>{if(browser)await browser.close();});

async function open(settings={}, viewport={width:1120,height:950}, syncDelay=0,existingApp) {
  const app=existingApp||shared(),server=load(app,alice),calls=[],errors=[];
  (settings.sourceCalendars||[]).forEach((row,index)=>{
    if(!app.calendars.get(alice).some(cal=>cal.summary===row[1]))app.calendars.get(alice).push({id:'fixture-'+index,summary:row[1],timeZone:'Europe/Berlin',accessRole:'owner'});
  });
  server.UrlFetchApp={fetch:()=>({getResponseCode:()=>200,getContentText:()=>fs.readFileSync(path.join(__dirname,'../migration/Export.gs'),'utf8')})};
  let releaseSync=()=>{};
  const syncGate=syncDelay===-1 ? new Promise(resolve=>{releaseSync=resolve;}) : null;
  server.saveAppSettings({settings,rosterUserId:'123',rosterUserToken:'saved-token'});
  const actualRunSync=server.runSync_;
  server.runSync_=()=>0;
  const page=await browser.newPage({viewport,locale:'de-DE'});
  page.on('pageerror',error=>errors.push(error.message));
  await page.exposeFunction('serverCall',async({method,argument})=>{
    calls.push(method);
    if(method==='startSync' && syncDelay) {
      app.users.get(alice).set('syncProgress',JSON.stringify({phase:'Dienstplan: Termine verarbeiten',completed:3,total:7,status:'running',updatedAt:Date.now()}));
      if(syncGate) await syncGate;
      else await new Promise(resolve=>setTimeout(resolve,syncDelay));
    }
    return JSON.parse(JSON.stringify(argument===undefined ? await server[method]() : await server[method](argument)));
  });
  await page.evaluate(()=>{
    function runner(success,error) {
      return new Proxy({}, {get:(_,key)=>{
        if(key==='withSuccessHandler')return callback=>runner(callback,error);
        if(key==='withFailureHandler')return callback=>runner(success,callback);
        return argument=>window.serverCall({method:key,argument}).then(success,error);
      }});
    }
    window.google={script:{run:runner()}};
  });
  await page.setContent(fs.readFileSync(path.join(__dirname,'../Index.html'),'utf8'));
  await page.locator('#overview').waitFor({state:'visible'});
  await page.locator('#editSettings').click();
  // Most tests fill in fields from several tabs and source rows. For them every tab panel is shown
  // and every source row is open; realUi() gives a test the page as a person sees it.
  await page.evaluate(()=>{
    const style=document.createElement('style');style.id='testAllTabs';
    style.textContent='.tab-panel[data-inactive]{display:block!important}';document.head.append(style);
    const openRows=()=>document.querySelectorAll('#sources details:not([open])').forEach(row=>row.open=true);
    window.testRowObserver=new MutationObserver(openRows);window.testRowObserver.observe(document.getElementById('sources'),{childList:true});openRows();
  });
  return {page,app,server,calls,errors,actualRunSync,releaseSync:()=>releaseSync()};
}

const realUi=page=>page.evaluate(()=>{
  document.getElementById('testAllTabs').remove();window.testRowObserver.disconnect();
  document.querySelectorAll('#sources details').forEach(row=>row.open=false);
});
async function save(page) {
  // The save bar only exists while something is unsaved; touching a field is enough.
  const button=page.getByRole('button',{name:'Einstellungen speichern',exact:true});
  if(!(await button.isVisible()))await page.locator('[data-preference="howFrequent"]').dispatchEvent('change');
  await button.click();
  await page.getByText('Einstellungen gespeichert.',{exact:true}).waitFor();
}

test('German page round-trips legacy settings and regex rules without JSON fields or value loss',async()=>{
  const fixture={
    sourceCalendars:[['ROSTER','Mein Dienstplan','5'],['webcal://example.com/feed.ics','Privat','PALE_BLUE']],
    ignoreEvents:['Vorlesung',{$regex:'^910050',$flags:'gi'},{title:{$regex:'Chemie',$flags:'i'},weekday:2,start:'8:30',end:'10:00'}],
    rosterPlanningGroups:['29',335],rosterIgnoreList:['-','UL'],errorNotificationEmail:true,
  };
  const {page,server,errors}=await open(fixture);
  try {
    server.preferenceDefaults.futureOption='bleibt erhalten';
    await page.evaluate(()=>action('getAppState',''));
    const original=server.getAppState().settings;
    assert.equal(await page.locator('html').getAttribute('lang'),'de');
    // The templates are the only text boxes; no setting falls back to raw JSON.
    assert.equal(await page.locator('textarea:not([readonly]):not([data-preference$="Template"])').count(),0);
    assert.equal(await page.locator('[data-source-row]').count(),2);
    assert.equal(await page.locator('[data-rule-row]').count(),3);
    await save(page);
    const saved=server.getAppState().settings;
    assert.deepEqual({...JSON.parse(JSON.stringify(saved)),sourceCalendars:JSON.parse(JSON.stringify(original.sourceCalendars))},JSON.parse(JSON.stringify(original)));
    saved.sourceCalendars.forEach((row,index)=>{assert.deepEqual(Array.from(row).slice(0,3),Array.from(original.sourceCalendars[index]).slice(0,3));assert.ok(row[3]);});
    assert.equal(server.getAppState().hasToken,true);
    assert.equal(await page.locator('#token').inputValue(),'');
    assert.deepEqual(errors,[]);
    await page.screenshot({path:shot('settings-desktop'),fullPage:false});
  }finally{await page.close();}
});

test('manual synchronization shows live server progress and finishes the progress bar',async()=>{
  const {page,calls,releaseSync}=await open({}, {width:1120,height:950},-1);
  try {
    await page.locator('#sync').click();
    await page.getByText('Dienstplan: Termine verarbeiten',{exact:true}).waitFor();
    assert.equal(await page.getByRole('progressbar').getAttribute('max'),'7');
    assert.equal(await page.getByRole('progressbar').getAttribute('value'),'3');
    assert.equal(await page.locator('#preview').isDisabled(),true);
    releaseSync();
    await page.getByText('Synchronisierung abgeschlossen',{exact:true}).waitFor();
    assert.equal(await page.getByRole('progressbar').getAttribute('value'),'1');
    assert.equal(await page.locator('#preview').isDisabled(),false);
    assert.ok(calls.includes('getSyncProgress'));
  }finally{releaseSync();await page.close();}
});

test('sources, colors, weekdays, times and shift codes save through real server validation',async()=>{
  const {page,server,errors}=await open();
  try {
    await page.getByRole('button',{name:'Quelle hinzufügen',exact:true}).click();
    const source=page.locator('[data-source-row]').last();
    await source.getByLabel('Adresse des Kalender-Abos',{exact:true}).fill('https://example.com/feed.ics');
    await source.getByLabel('Name des neuen Kalenders',{exact:true}).fill('Fortbildungen');
    await source.getByLabel('Terminfarbe',{exact:true}).selectOption('9');
    await page.getByRole('button',{name:'Regel hinzufügen',exact:true}).click();
    const rule=page.locator('[data-rule-row]').last();
    await rule.getByLabel('Titel oder Suchmuster',{exact:true}).fill('Chemie');
    await rule.getByLabel('Wochentag',{exact:true}).selectOption('Mo');
    await rule.getByLabel('Beginn um',{exact:true}).fill('08:30');
    await rule.getByLabel('Ende um',{exact:true}).fill('10:00');
    await page.locator('[data-preference="rosterIgnoreList"]').fill('-, UL, F');
    await page.locator('[data-preference="howFrequent"]').selectOption('30');
    await save(page);
    const saved=JSON.parse(JSON.stringify(server.getAppState().settings));
    assert.deepEqual(saved.sourceCalendars[1],['https://example.com/feed.ics','Fortbildungen',9,'']);
    assert.deepEqual(saved.ignoreEvents,[{title:'Chemie',weekday:'Mo',start:'08:30',end:'10:00'}]);
    assert.deepEqual(saved.rosterIgnoreList,['-','UL','F']);
    assert.equal(saved.howFrequent,30);
    assert.deepEqual(errors,[]);
  }finally{await page.close();}
});

test('hidden autofilled credentials do not block saving, diagnostics or synchronization',async()=>{
  const {page,server,app,errors}=await open();
  const autofill=()=>page.evaluate(()=>{
    document.getElementById('employee').value='autofilled@example.com';
    document.getElementById('token').value='autofilled-password';
    document.getElementById('employee').dispatchEvent(new Event('input',{bubbles:true}));
  });
  try{
    assert.equal(await page.locator('#connectionFields').isVisible(),false);
    server.getRosterICal_=()=>{
      assert.equal(server.rosterUserId,'123');assert.equal(server.rosterUserToken,'saved-token');
      return 'BEGIN:VCALENDAR\r\nVERSION:2.0\r\nEND:VCALENDAR';
    };
    server.runSync_=()=>{assert.equal(server.rosterUserId,'123');assert.equal(server.rosterUserToken,'saved-token');return 0;};
    await autofill();
    await page.getByRole('button',{name:'Einstellungen speichern',exact:true}).click();
    await page.getByText('Einstellungen gespeichert.',{exact:true}).waitFor({timeout:2000});
    await autofill();await page.locator('#testConnection').click();
    await page.locator('#connectionResult').getByText('Verbindung funktioniert.',{exact:true}).waitFor({timeout:2000});
    await autofill();await page.locator('#preview').click();
    await page.locator('#previewPanel').waitFor({state:'visible',timeout:2000});
    assert.equal(await page.locator('#previewErrors').textContent(),'');
    await autofill();await page.locator('#sync').click();
    await page.getByText('Synchronisierung abgeschlossen',{exact:true}).waitFor({timeout:3000});
    assert.equal(app.users.get(alice).get('rosterUserId'),'123');
    assert.equal(app.users.get(alice).get('rosterUserToken'),'saved-token');
    assert.deepEqual(errors,[]);
  }finally{await page.close();}
});

test('editing credentials validates the visible employee ID in German and saves intentional changes',async()=>{
  const {page,app,calls}=await open();
  try{
    await page.locator('#editConnection').click();
    await page.locator('#employee').fill('not-a-number');
    await page.getByRole('button',{name:'Einstellungen speichern',exact:true}).click();
    await page.getByText('Die Mitarbeiter-ID darf nur Ziffern enthalten.',{exact:true}).waitFor({timeout:2000});
    assert.equal(await page.locator('#employee').evaluate(el=>el===document.activeElement),true);
    assert.equal(calls.includes('saveAppSettings'),false);
    await page.locator('#employee').fill(' 456 ');await page.locator('#token').fill('new-token');
    await save(page);
    assert.equal(app.users.get(alice).get('rosterUserId'),'456');
    assert.equal(app.users.get(alice).get('rosterUserToken'),'new-token');
  }finally{await page.close();}
});

test('an unconfigured ROSTER source does not block saving, previewing or enabling subscriptions',async()=>{
  const {page,app,server}=await open({sourceCalendars:[['ROSTER','Dienstplan',5,'calendar-'+alice],['https://example.com/feed.ics','Dienstplan',3,'calendar-'+alice]]});
  try{
    app.users.get(alice).delete('rosterUserId');app.users.get(alice).delete('rosterUserToken');
    server.getRosterICal_=()=>assert.fail('Unconfigured ROSTER must stay inactive');
    server.UrlFetchApp={fetch:()=>({getResponseCode:()=>200,getContentText:()=> 'BEGIN:VCALENDAR\r\nVERSION:2.0\r\nEND:VCALENDAR'})};
    await page.evaluate(()=>action('getAppState',''));
    assert.equal(await page.locator('#employee').inputValue(),'');
    await save(page);
    await page.locator('#preview').click();await page.locator('#previewPanel').waitFor({state:'visible'});
    assert.equal(await page.locator('#previewErrors').textContent(),'');
    await page.locator('#enable').click();await page.waitForFunction(()=>document.getElementById('status').textContent.includes('aktiv'));
    assert.equal(server.getAppState().enabled,true);assert.equal(server.getAppState().hasToken,false);
  }finally{await page.close();}
});

test('a failing user can copy a private error report directly from the app',async()=>{
  const {page,server,errors}=await open();
  try{
    server.runSync_=()=>{
      server.syncPhase='Private calendar: Termine verarbeiten';
      const error=new TypeError("Cannot read properties of undefined (reading 'private')");
      error.stack=error.message+'\n at processEvent_ (Helpers.gs:497:44)\n at runSync_ (Code:338:17)';
      throw error;
    };
    await page.locator('#sync').click();await page.locator('#errorDetails').waitFor({state:'visible'});
    await page.locator('#errorDetails summary').click();
    const report=await page.locator('#errorReport').inputValue();
    assert.ok(report.includes('Version: '+server.version));assert.ok(report.includes('Helpers.gs:497:44'));
    assert.equal(report.includes('saved-token'),false);assert.equal(report.includes('Private calendar'),false);
    assert.equal(await page.locator('#appVersion').textContent(),'Version '+server.version);
    await page.evaluate(()=>Object.defineProperty(navigator,'clipboard',{configurable:true,value:{writeText:async text=>{window.copiedReport=text;}}}));
    await page.locator('#copyErrorReport').click();await page.getByText('Fehlerbericht kopiert.',{exact:true}).waitFor();
    assert.equal(await page.evaluate(()=>window.copiedReport),report);
    await page.evaluate(()=>Object.defineProperty(navigator,'clipboard',{configurable:true,value:{writeText:async()=>{throw new Error('Clipboard blocked');}}}));
    await page.locator('#copyErrorReport').click();await page.getByText('Den markierten Bericht kopieren und weitergeben.',{exact:true}).waitFor();
    assert.equal(await page.locator('#errorReport').evaluate(el=>el.selectionEnd-el.selectionStart),report.length);
    const actualRunSync=server.runSync_;
  server.runSync_=()=>0;await page.locator('#sync').click();await page.locator('#errorDetails').waitFor({state:'hidden'});
    assert.deepEqual(errors,[]);
  }finally{await page.close();}
});

test('invalid regex and incomplete sources keep the existing saved preferences untouched',async()=>{
  const {page,server,calls}=await open();
  try {
    const original=server.getAppState().settings;
    await page.locator('#addRule').click();
    const rule=page.locator('[data-rule-row]').last();
    await rule.getByLabel('Titelsuche',{exact:true}).selectOption('regex');
    await rule.getByLabel('Titel oder Suchmuster',{exact:true}).fill('[');
    await page.getByRole('button',{name:'Einstellungen speichern',exact:true}).click();
    await page.getByText('Der reguläre Ausdruck oder seine Suchoptionen sind ungültig.',{exact:true}).waitFor();
    assert.deepEqual(server.getAppState().settings,original);
    assert.equal(calls.includes('saveAppSettings'),false);
    await rule.getByRole('button',{name:'Ausblendregel entfernen',exact:true}).click();
    await page.locator('#addSource').click();
    await page.getByRole('button',{name:'Einstellungen speichern',exact:true}).click();
    await page.getByText('Bitte eine gültige Kalender-Adresse eingeben.',{exact:true}).waitFor();
    assert.equal(calls.includes('saveAppSettings'),false);
  }finally{await page.close();}
});

test('enable saves draft changes first, pause keeps credentials, and disconnect removes only saved data',async()=>{
  const {page,server,calls}=await open();
  try {
    await page.locator('[data-preference="howFrequent"]').selectOption('60');
    await page.locator('#enable').click();
    await page.getByText('Automatischer Sync aktiviert.',{exact:true}).waitFor();
    assert.deepEqual(calls.slice(-2),['saveAppSettings','install']);
    assert.equal(server.getAppState().settings.howFrequent,60);
    assert.equal(server.getAppState().enabled,true);
    await page.locator('#stop').click();
    await page.getByText('Automatischer Sync pausiert. Die Einstellungen bleiben gespeichert.',{exact:true}).waitFor();
    assert.equal(server.getAppState().enabled,false);
    assert.equal(server.getAppState().hasToken,true);
    await page.getByText('Verbindung entfernen',{exact:true}).click();
    page.once('dialog',dialog=>dialog.accept());
    await page.locator('#disconnect').click();
    await page.getByText('Gespeicherte Daten gelöscht.',{exact:true}).waitFor();
    assert.equal(server.getAppState().hasToken,false);
  }finally{await page.close();}
});

test('mobile layout fits the viewport and expanded forms remain usable',async()=>{
  const {page,errors}=await open({}, {width:390,height:844});
  try {
    await page.locator('#addRule').click();
    assert.equal(await page.evaluate(()=>document.documentElement.scrollWidth>window.innerWidth),false);
    await page.screenshot({path:process.env.SETTINGS_SCREENSHOT_PATH || shot('settings-mobile'),fullPage:true});
    assert.deepEqual(errors,[]);
  }finally{await page.close();}
});

test('overview is compact, shows run results, and stores a calendar selection by ID',async()=>{
  const {page,app,server}=await open();
  try{
    app.users.get(alice).set('lastSyncStats',JSON.stringify({added:5,updated:2,removed:0}));
    server.install();await page.evaluate(()=>action('getAppState',''));
    await page.locator('#closeSettings').click();
    assert.equal(await page.locator('#preferences').isVisible(),false);
    assert.equal(await page.locator('#overview').isVisible(),true);
    assert.ok((await page.locator('#nextRun').textContent()).includes('ungefähr'));
    assert.equal(await page.locator('#metrics').textContent(),'5 hinzugefügt, 2 aktualisiert, 0 entfernt');
    assert.equal(await page.getByRole('heading',{name:'Kommende Termine',exact:true}).count(),0);
    await page.screenshot({path:shot('overview-desktop'),fullPage:true});
    await page.locator('#editSettings').click();
    assert.equal(await page.locator('#connectionFields').isVisible(),false);
    await page.locator('#editConnection').click();
    assert.equal(await page.locator('#connectionFields').isVisible(),true);
    await page.locator('[data-source-row]').first().getByLabel('Zielkalender',{exact:true}).selectOption('personal-'+alice);
    await save(page);assert.equal(server.getAppState().settings.sourceCalendars[0][3],'personal-'+alice);
  }finally{await page.close();}
});

test('connection check and preview display real parsed data without saving draft credentials or calendar events',async()=>{
  const {page,server,app}=await open();
  try{
    server.getRosterICal_=skip=>{
      assert.equal(skip,true);
      return 'BEGIN:VCALENDAR\r\nVERSION:2.0\r\nBEGIN:VEVENT\r\nUID:preview\r\nDTSTART:20990101T080000Z\r\nDTEND:20990101T160000Z\r\nSUMMARY:Vorschaudienst\r\nEND:VEVENT\r\nEND:VCALENDAR';
    };
    const original=app.users.get(alice).get('preferences');
    await page.locator('#testConnection').click();
    await page.waitForFunction(()=>document.getElementById('connectionResult').textContent.includes('funktioniert'));
    assert.equal(server.getAppState().connectionVerified,true);
    await page.locator('#preview').click();
    await page.locator('#previewEvents').getByText('Vorschaudienst',{exact:true}).waitFor();
    assert.ok((await page.locator('#previewNote').textContent()).includes('keine Kalendertermine geschrieben'));
    assert.equal(app.users.get(alice).get('preferences'),original);
    assert.equal(app.users.get(alice).get('rosterUserToken'),'saved-token');
  }finally{await page.close();}
});

test('connection check renews rejected saved credentials and the following preview succeeds',async()=>{
  const {page,server,app,errors}=await open();
  try{
    const original=app.users.get(alice).get('preferences'),requests=[];
    server.UrlFetchApp={fetch:(url,options)=>{
      requests.push(url);
      const refresh=url.endsWith('auth/refreshToken');
      const rejected=!refresh&&options.headers.authorization!=='Bearer renewed-token';
      return {getResponseCode:()=>rejected?403:200,getContentText:()=>JSON.stringify(rejected?{message:'Authorization has been denied for this request.'}:refresh?{data:'renewed-token'}:[])};
    }};
    await page.locator('#testConnection').click();
    await page.getByText('Verbindung funktioniert.',{exact:true}).first().waitFor();
    assert.equal(app.users.get(alice).get('rosterUserToken'),'renewed-token');
    await page.locator('#preview').click();
    await page.locator('#previewPanel').waitFor({state:'visible'});
    assert.equal(await page.locator('#previewErrors').textContent(),'');
    assert.equal(requests.filter(url=>url.endsWith('auth/refreshToken')).length,1);
    assert.equal(requests.length,4);
    assert.equal(app.users.get(alice).get('preferences'),original);
    assert.equal((await page.locator('body').textContent()).includes('renewed-token'),false);
    assert.deepEqual(errors,[]);
  }finally{await page.close();}
});

test('settings and dashboard previews accept regex rules and filter matching events',async()=>{
  const {page,server,app,calls,errors}=await open({ignoreEvents:[{$regex:'^Ausblenden',$flags:'i'},{title:{$regex:'Extern',$flags:'i'}}]});
  try{
    server.getRosterICal_=()=> 'BEGIN:VCALENDAR\r\nVERSION:2.0\r\n'+['Vorschaudienst','Ausblenden A','Extern A'].map((title,index)=>
      'BEGIN:VEVENT\r\nUID:preview-'+index+'\r\nDTSTART:20990101T080000Z\r\nDTEND:20990101T160000Z\r\nSUMMARY:'+title+'\r\nEND:VEVENT\r\n').join('')+'END:VCALENDAR';
    const original=app.users.get(alice).get('preferences');
    await page.locator('#preview').click();
    await page.locator('#previewEvents').getByText('Vorschaudienst',{exact:true}).waitFor();
    assert.equal(await page.locator('#previewEvents').getByText(/Ausblenden|Extern/).count(),0);
    await page.locator('#closeSettings').click();
    await page.evaluate(()=>document.getElementById('previewPanel').hidden=true);
    await page.locator('#dashboardPreview').click();
    await page.locator('#previewPanel').waitFor({state:'visible'});
    await page.locator('#previewEvents').getByText('Vorschaudienst',{exact:true}).waitFor();
    assert.equal(await page.locator('#previewEvents').getByText(/Ausblenden|Extern/).count(),0);
    assert.equal(calls.filter(method=>method==='previewSynchronization').length,2);
    assert.equal(app.users.get(alice).get('preferences'),original);
    assert.equal(app.users.get(alice).get('rosterUserToken'),'saved-token');
    assert.deepEqual(errors,[]);
  }finally{await page.close();}
});

test('owner access panel adds and removes emails without JSON or sending messages',async()=>{
  const {page,app}=await open();
  try{
    app.project.set('appOwnerEmail',alice);await page.evaluate(()=>action('getAppState',''));await page.locator('#closeSettings').click();
    await page.locator('#manageAccess').click();await page.locator('#inviteEmail').fill('new@example.com');await page.locator('#addInvite').click();
    await page.locator('#inviteList').getByText('new@example.com',{exact:true}).waitFor();
    assert.ok(JSON.parse(app.project.get('allowedUserEmails')).includes('new@example.com'));
    await page.getByRole('button',{name:'Zugriff für new@example.com entziehen',exact:true}).click();
    await page.locator('#inviteList').getByText('new@example.com',{exact:true}).waitFor({state:'detached'});
    assert.ok(!JSON.parse(app.project.get('allowedUserEmails')).includes('new@example.com'));
  }finally{await page.close();}
});

test('annual report merges identical night windows, groups stations and exports safe CSV',async()=>{
  const {page,server,app,calls,errors}=await open({addYearSummary:true,summaryYear:'2024'});
  try{
    const preferences=app.users.get(alice).get('preferences'),savedCount=app.users.get(alice).size;
    annualServices(server,[annualEntry('2026-02-02T20:00+01:00','2026-02-03T06:00+01:00'),annualEntry('2026-02-04T07:00+01:00','2026-02-04T19:30+01:00','Würselen 1 RTW 1'),annualEntry('2026-02-05T08:00+01:00','2026-02-05T16:00+01:00','=gefährlich')]);
    await page.locator('[data-preference="howFrequent"]').selectOption('30');
    await page.locator('#annualOpenSettings').click();await page.locator('#annualYear').fill('2026');await page.locator('#annualLoad').click();
    await page.locator('#annualResults').waitFor({state:'visible'});
    assert.equal(await page.locator('#annualMonths tr').count(),12);
    assert.ok((await page.locator('#annualProvenance').textContent()).includes('feiertage-api.de'));
    assert.equal(await page.locator('#annualMetrics .metric').count(),0);assert.equal(await page.locator('#annualMetrics dl').count(),3);
    assert.ok((await page.locator('#annualHeadline').textContent()).includes('30,50 Stunden'));
    assert.deepEqual(await page.locator('#annualMetrics > div').nth(1).locator('dt').allTextContents(),['20–6 Uhr','davon 0–4 Uhr¹']);
    assert.equal(await page.locator('#annualMonthDetails th:not([hidden])').count(),8);
    assert.equal(await page.locator('#annualMonths tr').first().locator('td').count(),8);
    const defaultCsv=await page.evaluate(()=>annualCsv());
    assert.ok(defaultCsv.includes('"Nacht_20_06_h"'));assert.equal(defaultCsv.includes('DRK_RTV_Nacht_20_06_h'),false);
    const callsBefore=calls.filter(method=>method==='getAnnualRosterSummary').length;
    await page.getByText('Weitere Optionen',{exact:true}).click();
    await page.locator('#annualNightStart').selectOption('21');
    assert.ok((await page.locator('#annualMetrics').textContent()).includes('DRK-RTV 21–69,00 h'));
    assert.equal(calls.filter(method=>method==='getAnnualRosterSummary').length,callsBefore);
    assert.equal(await page.locator('#annualMonthDetails th:not([hidden])').count(),9);
    assert.equal(await page.locator('#annualMonths tr').first().locator('td').count(),9);
    await page.locator('#annualFirstStation').fill('  würselen  2  ');
    assert.equal(await page.locator('#annualStationSummary').textContent(),'Erste Tätigkeitsstätte: würselen  2. 1 Dienstblock anderen Rettungswachen zugeordnet – Würselen 1: 1. Auswärtstätigkeit jeweils prüfen.');
    assert.equal(await page.locator('[data-annual-class]').nth(1).textContent(),'Andere Rettungswache / prüfen');
    assert.equal(await page.locator('[data-annual-class]').nth(2).textContent(),'Wache zuordnen / prüfen');
    await page.locator('#annualStationDetails summary').click();
    await page.getByLabel('=gefährlich',{exact:true}).fill('Würselen 2');
    assert.equal(await page.locator('[data-annual-class]').nth(2).textContent(),'Erste Tätigkeitsstätte');
    await page.locator('#annualDutyDetails summary').click();
    await page.locator('.annual-absence').first().fill('12.5');
    assert.equal(await page.locator('#annualAbsenceTotals').textContent(),'1 Abwesenheit erfasst · über 8 Stunden: 1 · über 12 Stunden: 1');
    assert.equal(await page.locator('[data-annual-class]').first().textContent(),'Erste Tätigkeitsstätte');
    const [download]=await Promise.all([page.waitForEvent('download'),page.locator('#annualDownload').click()]);
    assert.equal(download.suggestedFilename(),'Dienstplan-2026.csv');
    const csv=fs.readFileSync(await download.path(),'utf8');
    assert.ok(csv.includes('Fahrzeuge'));assert.ok(csv.includes('Rettungswachen_zugeordnet'));assert.ok(csv.includes('DRK_RTV_Nacht_21_06_h'));assert.ok(csv.includes('"12,5"'));assert.ok(csv.includes('"\'=gefährlich"'));
    assert.ok(csv.includes('steuerfreie_Verpflegungserstattung_EUR'));assert.equal(csv.includes('saved-token'),false);
    assert.ok(csv.includes('Pause_im_Nachtfenster_min'));assert.ok(csv.includes('Abfahrt_Wohnung'));
    const lines=csv.split('\r\n');assert.ok(lines.every(line=>line.split(';').length===lines[0].split(';').length));
    assert.equal(app.users.get(alice).get('preferences'),preferences);assert.equal(app.users.get(alice).size,savedCount);
    assert.equal(calls.includes('saveAppSettings'),false);assert.equal(calls.includes('startSync'),false);
    assert.equal(await page.locator('[data-preference="howFrequent"]').inputValue(),'30');
    await page.evaluate(()=>window.print=()=>{window.reportPrinted=Array.from(document.querySelectorAll('#annualResults details:not(#annualDutyDetails)')).every(node=>node.open);});await page.locator('#annualPrint').click();assert.equal(await page.evaluate(()=>window.reportPrinted),true);
    await page.emulateMedia({media:'print'});assert.equal(await page.locator('#preferences').isVisible(),false);assert.equal(await page.locator('#annualResults').isVisible(),true);
    assert.equal(await page.locator('#annualDutyDetails').isVisible(),false,'the printout leaves out the single duties');assert.equal(await page.locator('#annualMonthDetails').isVisible(),true);
    await page.emulateMedia({media:'screen'});await page.locator('#annualNightStart').selectOption('20');assert.equal(await page.locator('#annualMonthDetails th:not([hidden])').count(),8);await page.locator('#annualStationDetails summary').click();await page.locator('#annualDutyDetails summary').click();await page.getByText('Weitere Optionen',{exact:true}).click();await page.locator('#annualPanel').screenshot({path:shot('jahresuebersicht-desktop')});
    await page.locator('#annualYear').fill('2025');await page.locator('#annualYear').blur();assert.equal(await page.locator('#annualDownload').isDisabled(),true);
    assert.deepEqual(errors,[]);
  }finally{await page.close();}
});

test('annual report works on mobile and refuses missing holiday data instead of guessing',async()=>{
  const {page,server}=await open({}, {width:390,height:844});
  try{
    annualServices(server,[annualEntry('2026-02-02T20:00+01:00','2026-02-03T06:00+01:00')]);
    await page.locator('#annualOpenSettings').click();await page.locator('#annualYear').fill('2026');await page.locator('#annualLoad').click();
    await page.locator('#annualResults').waitFor({state:'visible'});
    assert.ok(await page.evaluate(()=>document.documentElement.scrollWidth<=innerWidth));
    await page.locator('#annualPanel').screenshot({path:shot('jahresuebersicht-mobile')});
    server.UrlFetchApp={fetch:url=>{assert.ok(url.startsWith('https://feiertage-api.de/'));return {getResponseCode:()=>503,getContentText:()=>''};}};
    await page.locator('#annualYear').fill('2025');await page.locator('#annualLoad').click();
    await page.waitForFunction(()=>document.getElementById('annualMessage').textContent.includes('Feiertags-API'));
    assert.equal(await page.locator('#annualDownload').isDisabled(),true);
  }finally{await page.close();}
});

test('migration provides an unchanged snippet, imports a pasted code and leaves the new sync paused',async()=>{
  const old=shared();old.project.delete('appOwnerEmail');old.project.set('rosterUserId','777');old.project.set('rosterUserToken','migration-test-secret');
  const oldServer=load(old,alice);
  vm.runInContext(fs.readFileSync(path.join(__dirname,'fixtures/legacy-settings.gs'),'utf8'),oldServer);
  vm.runInContext('howFrequent=60;',oldServer);
  vm.runInContext(fs.readFileSync(path.join(__dirname,'../migration/Export.gs'),'utf8'),oldServer);oldServer.prepareSharedAppMigration();
  const code=old.project.get('DienstplanMigration');
  const {page,server}=await open();
  try{
    await page.locator('#closeSettings').click();await page.locator('#openMigration').click();await page.locator('#copyMigration').click();
    await page.waitForFunction(()=>document.getElementById('migrationMessage').textContent.length>0);
    await page.locator('#migrationCode').fill(code);await page.locator('#replaceMigration').check();await page.locator('#importMigration').click();
    await page.waitForFunction(()=>document.getElementById('message').textContent.includes('Zugangsdaten übernommen'));
    assert.equal(server.getAppState().settings.howFrequent,60);assert.equal(server.getAppState().enabled,false);
    assert.equal(server.getAppState().rosterUserId,'777');assert.equal(await page.locator('#migrationCode').inputValue(),'');
    assert.equal((await page.locator('body').textContent()).includes('migration-test-secret'),false);
    await page.evaluate(()=>{
      document.getElementById('employee').value='autofilled@example.com';
      document.getElementById('token').value='autofilled-password';
      document.getElementById('employee').dispatchEvent(new Event('input',{bubbles:true}));
    });
    await save(page);
    server.runSync_=()=>{assert.equal(server.rosterUserId,'777');assert.equal(server.rosterUserToken,'migration-test-secret');return 0;};
    await page.locator('#sync').click();
    await page.getByText('Synchronisierung abgeschlossen',{exact:true}).waitFor();
    assert.equal(server.getAppState().rosterUserId,'777');
  }finally{await page.close();}
});

test('vehicle prefixes and saved ITW aliases identify stations without treating vehicles as workplaces',async()=>{
  const first=await open({howFrequent:30});let second;
  const entries=[
    annualEntry('2026-02-02T08:00+01:00','2026-02-02T16:00+01:00','Würselen 2 RTW X'),
    annualEntry('2026-02-03T08:00+01:00','2026-02-03T16:00+01:00','würselen 2 rtw Y'),
    annualEntry('2026-02-04T08:00+01:00','2026-02-04T16:00+01:00','Würselen 1 RTW Z'),
    annualEntry('2026-02-05T08:00+01:00','2026-02-05T16:00+01:00','ITW'),
    annualEntry('2026-02-06T08:00+01:00','2026-02-06T16:00+01:00','Würelen 2 RTW Y'),
    annualEntry('2026-02-07T08:00+01:00','2026-02-07T16:00+01:00','Unbekannt')
  ];
  async function report(page){await page.locator('#annualOpenSettings').click();await page.locator('#annualYear').fill('2026');await page.locator('#annualLoad').click();await page.locator('#annualResults').waitFor({state:'visible'});}
  try{
    const requests=annualServices(first.server,entries);
    const preferences=first.app.users.get(alice).get('preferences');
    await report(first.page);
    await first.page.locator('#annualFirstStation').fill('Würselen 2');
    const classes=first.page.locator('[data-annual-class]');
    assert.equal(await classes.nth(0).textContent(),'Erste Tätigkeitsstätte');
    assert.equal(await classes.nth(1).textContent(),'Erste Tätigkeitsstätte');
    assert.equal(await classes.nth(2).textContent(),'Andere Rettungswache / prüfen');
    assert.equal(await classes.nth(3).textContent(),'Wache zuordnen / prüfen');
    const before=requests.length;
    await first.page.locator('#annualStationDetails summary').click();
    await first.page.getByLabel('ITW',{exact:true}).fill('Würselen 2');
    await first.page.getByLabel('Würelen 2 RTW Y',{exact:true}).fill('Würselen 2');
    assert.equal(await classes.nth(3).textContent(),'Erste Tätigkeitsstätte');
    assert.equal(await classes.nth(4).textContent(),'Erste Tätigkeitsstätte');
    assert.equal(await classes.nth(5).textContent(),'Wache zuordnen / prüfen');
    assert.equal(await first.page.locator('#annualStationNames option').count(),2);
    await first.page.locator('#annualDutyDetails summary').click();
    await first.page.locator('.annual-duty-station').first().fill('Würselen 1');
    assert.equal(await classes.first().textContent(),'Andere Rettungswache / prüfen');
    await first.page.locator('#annualSaveStations').click();
    await first.page.getByText('Wachenzuordnung für 2026 gespeichert.',{exact:true}).waitFor();
    assert.equal(requests.length,before);
    assert.equal(first.app.users.get(alice).get('preferences'),preferences);
    second=await open({howFrequent:30}, {width:1120,height:950},0,first.app);
    annualServices(second.server,entries);await report(second.page);
    assert.equal(await second.page.locator('#annualFirstStation').inputValue(),'Würselen 2');
    assert.equal(await second.page.locator('[data-annual-class]').nth(3).textContent(),'Erste Tätigkeitsstätte');
    assert.equal(await second.page.locator('[data-annual-class]').nth(4).textContent(),'Erste Tätigkeitsstätte');
    assert.equal(await second.page.locator('[data-annual-class]').first().textContent(),'Erste Tätigkeitsstätte');
    assert.equal(await second.page.locator('.annual-duty-station').first().inputValue(),'');
    await second.page.locator('details.danger summary').click();second.page.once('dialog',dialog=>dialog.accept());await second.page.locator('#disconnect').click();
    await second.page.waitForFunction(()=>annualReport===null);
    assert.equal(first.app.users.get(alice).has('annualStations:2026'),false);
    assert.equal(await second.page.evaluate(()=>annualVehicleStations.size+annualDutyStations.size),0);
    assert.deepEqual(first.errors,[]);assert.deepEqual(second.errors,[]);
  }finally{if(second)await second.page.close();await first.page.close();}
});

test('a 110-duty report pages and filters locally while CSV and printing include the complete year',async()=>{
  const {page,server,calls,errors}=await open();
  try{
    const entries=Array.from({length:110},(_,index)=>{
      const start=Date.UTC(2026,0,1,8)+index*86400000;
      return annualEntry(new Date(start).toISOString(),new Date(start+8*3600000).toISOString(),['Würselen 2 RTW X','Würselen 1 RTW Z','ITW'][index%3]);
    });
    const requests=annualServices(server,entries);
    await page.locator('#annualOpenSettings').click();await page.locator('#annualYear').fill('2026');await page.locator('#annualLoad').click();
    await page.locator('#annualResults').waitFor({state:'visible'});
    await page.locator('#annualFirstStation').fill('Würselen 2');
    await page.locator('#annualDutyDetails summary').click();
    assert.equal(await page.locator('#annualRows tr').count(),20);
    assert.equal(await page.locator('#annualDutyPageStatus').textContent(),'1–20 von 110 Diensten');
    assert.ok((await page.locator('#annualHeadline').textContent()).includes('880,00 Stunden'));
    const sourceRequests=requests.length;
    await page.locator('#annualDutyNext').click();
    assert.equal(await page.locator('#annualDutyPageStatus').textContent(),'21–40 von 110 Diensten');
    await page.locator('.annual-absence').first().fill('12.5');
    await page.locator('#annualDutyNext').click();await page.locator('#annualDutyPrevious').click();
    assert.equal(await page.locator('.annual-absence').first().inputValue(),'12.5');
    await page.locator('#annualDutyFilter').selectOption('other');
    assert.equal(await page.locator('#annualDutyPageStatus').textContent(),'1–20 von 37 Diensten');
    assert.ok((await page.locator('[data-annual-class]').allTextContents()).every(text=>text==='Andere Rettungswache / prüfen'));
    await page.locator('#annualDutyNext').click();assert.equal(await page.locator('#annualRows tr').count(),17);
    assert.equal(await page.locator('#annualDutyNext').isDisabled(),true);
    await page.locator('#annualDutyFilter').selectOption('unclear');
    assert.equal(await page.locator('#annualDutyPageStatus').textContent(),'1–20 von 36 Diensten');
    await page.locator('#annualDutyFilter').selectOption('edited');
    assert.equal(await page.locator('#annualRows tr').count(),1);
    assert.equal(await page.locator('.annual-absence').first().inputValue(),'12.5');
    const csv=await page.evaluate(()=>annualCsv());assert.equal(csv.split('\r\n').length,111);assert.ok(csv.includes('"12,5"'));
    await page.evaluate(()=>window.print=()=>{window.printedDutyCount=document.querySelectorAll('#annualRows tr').length;});
    await page.locator('#annualPrint').click();
    assert.equal(await page.evaluate(()=>window.printedDutyCount),1,'printing keeps the filtered page instead of listing every duty');
    assert.equal(await page.locator('#annualRows tr').count(),1);
    assert.equal(await page.locator('#annualDutyFilter').inputValue(),'edited');
    assert.equal(requests.length,sourceRequests);assert.equal(calls.filter(method=>method==='getAnnualRosterSummary').length,1);
    assert.ok((await page.locator('#annualHeadline').textContent()).includes('880,00 Stunden'));
    assert.deepEqual(errors,[]);
  }finally{await page.close();}
});

test('K-coded sick days never appear as 24-hour duties in annual totals or CSV',async()=>{
  const {page,server,errors}=await open();
  try{
    annualServices(server,[
      annualEntry('2026-02-01T00:00+01:00','2026-02-02T00:00+01:00','Würselen 2 RTW 1','K','Tagdienst'),
      annualEntry('2026-02-02T00:00+01:00','2026-02-02T08:00+01:00')
    ]);
    await page.locator('#annualOpenSettings').click();await page.locator('#annualYear').fill('2026');await page.locator('#annualLoad').click();
    await page.locator('#annualResults').waitFor({state:'visible'});
    assert.ok((await page.locator('#annualHeadline').textContent()).includes('8,00 Stunden'));
    assert.equal(await page.locator('#annualRows tr').count(),1);
    assert.equal((await page.locator('#annualRows').textContent()).includes('· K'),false);
    const csv=await page.evaluate(()=>annualCsv()),lines=csv.split('\r\n');
    assert.equal(lines.length,2);assert.equal(lines[1].includes('"K"'),false);
    assert.ok(lines[1].includes('"D"'));assert.deepEqual(errors,[]);
  }finally{await page.close();}
});

test('colleague lookup searches names locally, explicitly selects duplicate names and saves the stable ID across reloads',async()=>{
  const {page,server,calls,errors}=await open();
  const team=teamSetup({groups:{29:teamRoster([{id:456,name:'Meyer, Alex'},{id:789,name:'Meyer, Alex'},{id:900,name:'Müller, Bea'}]),335:teamRoster([])}});
  server.UrlFetchApp=team.c.UrlFetchApp;
  try {
    const row=page.locator('[data-source-row]').first();
    await row.getByLabel('Quelle',{exact:true}).selectOption('TEAM_ROSTER');
    await row.getByLabel('Name der Person',{exact:true}).fill('Alex');
    assert.equal(calls.filter(method=>method==='getTeamRosterPeople').length,0);
    await row.getByRole('button',{name:'Suchen',exact:true}).click();
    await row.getByText('2 Treffer. Bitte die Person auswählen.',{exact:true}).waitFor();
    const matches=row.getByLabel('Person auswählen',{exact:true});
    assert.equal(await matches.inputValue(),'');
    assert.deepEqual(await matches.locator('option').allTextContents(),['Bitte auswählen','Alex Meyer · ID 456','Alex Meyer · ID 789']);
    await page.getByRole('button',{name:'Einstellungen speichern',exact:true}).click();
    await page.locator('#message').filter({hasText:'Bitte eine Person suchen'}).waitFor();
    await matches.selectOption('789');await save(page);
    const saved=server.getAppState().settings.sourceCalendars[0];
    assert.deepEqual(Array.from(saved),['TEAM_ROSTER:789','Dienstplan',5,'calendar-'+alice,'Alex Meyer']);
    assert.equal(await page.locator('[data-source-row]').first().getByLabel('Person auswählen',{exact:true}).inputValue(),'789');
    assert.equal(await row.getByLabel('Adresse des Kalender-Abos',{exact:true}).isVisible(),false);
    assert.deepEqual(errors,[]);
  }finally{await page.close();}
});

test('accent-insensitive colleague searches share a request across rows and fit a narrow screen',async()=>{
  const {page,server,calls,errors}=await open({}, {width:360,height:800});
  const team=teamSetup();server.UrlFetchApp=team.c.UrlFetchApp;
  try {
    const row=page.locator('[data-source-row]').first();
    await row.getByLabel('Quelle',{exact:true}).selectOption('TEAM_ROSTER');
    const query=row.getByLabel('Name der Person',{exact:true});
    await query.fill('Muller');await query.press('Enter');
    await row.getByText('1 Treffer. Bitte die Person auswählen.',{exact:true}).waitFor();
    await row.getByLabel('Person auswählen',{exact:true}).selectOption('789');
    await query.fill('Meyer');await row.getByRole('button',{name:'Suchen',exact:true}).click();
    await row.getByLabel('Person auswählen',{exact:true}).locator('option[value="456"]').waitFor({state:'attached'});
    await row.getByLabel('Person auswählen',{exact:true}).selectOption('456');
    await page.getByRole('button',{name:'Quelle hinzufügen',exact:true}).click();
    const second=page.locator('[data-source-row]').last();
    await second.getByLabel('Quelle',{exact:true}).selectOption('TEAM_ROSTER');
    await second.getByLabel('Name der Person',{exact:true}).fill('Nobody');
    await second.getByRole('button',{name:'Suchen',exact:true}).click();
    await second.getByText('Keine Person gefunden.',{exact:false}).waitFor();
    assert.equal(calls.filter(method=>method==='getTeamRosterPeople').length,1);
    assert.equal(team.requests.length,6);
    assert.equal(await page.evaluate(()=>document.documentElement.scrollWidth<=innerWidth),true);
    for(const control of [query,row.getByLabel('Person auswählen',{exact:true}),row.getByRole('button',{name:'Suchen',exact:true})])assert.ok((await control.boundingBox()).height>=44);
    await page.screenshot({path:shot('colleague-mobile'),fullPage:true});
    assert.deepEqual(errors,[]);
  }finally{await page.close();}
});

test('stale colleague lookup responses cannot overwrite a changed name; a failed request can be retried',async()=>{
  const {page,server,errors}=await open();
  const team=teamSetup();server.UrlFetchApp=team.c.UrlFetchApp;
  const realLookup=server.getTeamRosterPeople;
  let release;const gate=new Promise(resolve=>{release=resolve;});
  server.getTeamRosterPeople=async(input)=>{await gate;return realLookup(input);};
  try {
    const row=page.locator('[data-source-row]').first();
    await row.getByLabel('Quelle',{exact:true}).selectOption('TEAM_ROSTER');
    const query=row.getByLabel('Name der Person',{exact:true});
    await query.fill('Alex');await row.getByRole('button',{name:'Suchen',exact:true}).click();
    await row.getByText('Teamübersicht wird geladen …',{exact:true}).waitFor();
    await query.fill('Bea');release();
    await row.getByRole('button',{name:'Suchen',exact:true}).waitFor({state:'visible'});
    await page.waitForFunction(()=>!document.querySelector('.team-roster-picker button').disabled);
    assert.equal(await row.getByLabel('Person auswählen',{exact:true}).locator('option[value="456"]').count(),0);
    await row.getByRole('button',{name:'Suchen',exact:true}).click();
    await row.getByLabel('Person auswählen',{exact:true}).locator('option[value="789"]').waitFor({state:'attached'});
    // Re-render clears the completed lookup so a changed account cannot reuse its names.
    await page.evaluate(()=>action('getAppState',''));
    server.getTeamRosterPeople=()=>{throw new Error('Teamzugriff fehlgeschlagen');};
    await row.getByLabel('Quelle',{exact:true}).selectOption('TEAM_ROSTER');
    await row.getByLabel('Name der Person',{exact:true}).fill('Bea');
    await row.getByRole('button',{name:'Suchen',exact:true}).click();
    await row.getByText('Teamzugriff fehlgeschlagen',{exact:true}).waitFor();
    server.getTeamRosterPeople=realLookup;
    await row.getByRole('button',{name:'Suchen',exact:true}).click();
    await row.getByLabel('Person auswählen',{exact:true}).locator('option[value="789"]').waitFor({state:'attached'});
    assert.deepEqual(errors,[]);
  }finally{release();await page.close();}
});

test('legend plan times keep consecutive colleague early duties separate with crew descriptions in Calendar',async()=>{
  const app=shared();app.clock={now:Date.parse('2026-11-11T09:00:00Z')};
  const {page,server,errors,actualRunSync}=await open({}, {width:1120,height:950},0,app);
  const data=teamRoster([
    {id:456,name:'Meyer, Alex',days:[teamDay('2026-11-12T00:00:00+01:00','F'),teamDay('2026-11-13T00:00:00+01:00','F')]},
    {id:123,name:'User, Own',days:[teamDay('2026-11-12T00:00:00+01:00','F'),teamDay('2026-11-13T00:00:00+01:00','F')]},
    {id:700,name:'Example, Intern',days:[teamDay('2026-11-12T00:00:00+01:00','P'),teamDay('2026-11-13T00:00:00+01:00','P')]},
    {id:789,name:'Partner, Late',days:[teamDay('2026-11-12T00:00:00+01:00','S'),teamDay('2026-11-13T00:00:00+01:00','S')]}
  ]);
  data.data.legendDuties.entries=[
    {shortName:'F',longName:'AC 40 KTW 2',shiftTypeName:'Frühdienst',from:{hourOfDay:7,minute:30},to:{hourOfDay:16,minute:0},followingDaysTo:0,isFlexiTime:false},
    {shortName:'P',longName:'AC 40 KTW 2 Früh Prakti.',shiftTypeName:'Frühdienst',from:{hourOfDay:7,minute:30},to:{hourOfDay:16,minute:0},followingDaysTo:0,isFlexiTime:false},
    {shortName:'S',longName:'AC 40 KTW 2',shiftTypeName:'Spätdienst',from:{hourOfDay:16,minute:0},to:{hourOfDay:23,minute:30},followingDaysTo:0,isFlexiTime:false}
  ];
  const team=teamSetup({groups:{29:data,335:teamRoster([])}}),writes=[];
  server.UrlFetchApp=team.c.UrlFetchApp;
  server.Calendar.Events={list:()=>({items:[]}),insert:event=>{writes.push(JSON.parse(JSON.stringify(event)));return {};}};
  server.runSync_=actualRunSync;
  try {
    const row=page.locator('[data-source-row]').first();
    await row.getByLabel('Quelle',{exact:true}).selectOption('TEAM_ROSTER');
    await row.getByLabel('Name der Person',{exact:true}).fill('Alex');
    await row.getByRole('button',{name:'Suchen',exact:true}).click();
    await row.getByText('1 Treffer. Bitte die Person auswählen.',{exact:true}).waitFor();
    await row.getByLabel('Person auswählen',{exact:true}).selectOption('456');
    await page.getByLabel('Zeile einfügen',{exact:true}).selectOption('team');
    await page.getByLabel('Zeile einfügen',{exact:true}).selectOption('ablösung');
    await save(page);
    await page.locator('#sync').click();await page.getByText('Sync beendet.',{exact:true}).waitFor();
    assert.equal(writes.length,2);
    assert.deepEqual(writes.map(event=>[event.start.dateTime,event.end.dateTime]),[['2026-11-12T06:30:00Z','2026-11-12T15:00:00Z'],['2026-11-13T06:30:00Z','2026-11-13T15:00:00Z']]);
    assert.ok(writes.every(event=>!event.start.date&&event.description.includes('Frühdienst · 08h30')&&event.description.includes('Planzeiten aus der Legende')));
    assert.ok(writes.every(event=>event.description.includes('Team: Intern Example (Prakti.), Own User')&&event.description.includes('Ablösung: Late Partner')));
    assert.ok(writes.every(event=>!event.description.includes('Alex Meyer')));
    assert.match(server.getAppState().settings.descriptionTemplate,/\[Team: \{team\}\]\n\[Ablösung: \{ablösung\}\]/);
    assert.equal(team.requests.filter(request=>request.url.endsWith('team-duty/preload')).length,9);
    assert.equal(team.requests.filter(request=>request.url.includes('team-duty/roster/')).length,4);
    assert.match(await page.getByRole('textbox',{name:'Beschreibung',exact:true}).inputValue(),/\{ablösung\}/);
    assert.deepEqual(errors,[]);
  }finally{await page.close();}
});

test('overview reports a stalled schedule, repairs its triggers and lists grouped run history',async()=>{
  const {page,app,server,calls,errors}=await open();
  try{
    const user=app.users.get(alice),now=Date.now(),ago=minutes=>new Date(now-minutes*60000).toISOString();
    server.install();
    user.set('lastSyncAt',ago(4320));user.delete('nextInitialAt');
    user.set('syncProgress',JSON.stringify({phase:'Synchronisierung abgeschlossen',completed:1,total:1,status:'complete',updatedAt:now-4320*60000}));
    user.set('syncHistory',JSON.stringify([
      {at:ago(4320),since:ago(4500),ms:3100,ok:true,added:0,updated:0,removed:0,count:12},
      {at:ago(4600),ms:2400,ok:false,error:'Dienstplan-Zugriff abgelehnt (HTTP 401).'},
      {at:ago(4700),ms:12400,ok:true,added:12,updated:3,removed:1}]));
    await page.evaluate(()=>action('getAppState',''));
    await page.locator('#closeSettings').click();
    assert.equal(await page.locator('#statusCard').getAttribute('data-state'),'stalled');
    assert.equal(await page.locator('#status').textContent(),'Seit längerem kein Lauf');
    assert.match(await page.locator('#lastSync').textContent(),/vor 3 Tagen/);
    assert.equal(await page.locator('#stalledNotice').isVisible(),true);
    assert.equal(await page.locator('#setupGuide').isVisible(),false);
    await page.locator('#historyPanel summary').click();
    assert.deepEqual(await page.locator('#history .what').allTextContents(),[
      '12 Läufe ohne Änderungen','Fehler: Dienstplan-Zugriff abgelehnt (HTTP 401). · 2,4 s','12 neu · 3 geändert · 1 entfernt · 12 s']);
    assert.equal(await page.locator('#history li.failed').count(),1);
    assert.equal(await page.locator('#sourceSummary').textContent(),'1 Quelle → Dienstplan');
    await page.screenshot({path:shot('overview-stalled'),fullPage:true});
    await page.locator('#repairTriggers').click();
    await page.getByText('Auslöser neu eingerichtet.',{exact:true}).waitFor();
    assert.equal(calls.at(-1),'install');
    assert.equal(await page.locator('#statusCard').getAttribute('data-state'),'active');
    assert.equal(await page.locator('#stalledNotice').isVisible(),false);
    assert.equal(await page.locator('#dashboardPause').isVisible(),true);
    assert.equal(await page.locator('#dashboardEnable').isVisible(),false);
    await page.locator('#dashboardPause').click();
    await page.getByText('Automatischer Sync pausiert.',{exact:true}).waitFor();
    assert.equal(await page.locator('#statusCard').getAttribute('data-state'),'paused');
    assert.equal(await page.locator('#dashboardEnable').isVisible(),true);
    assert.deepEqual(errors,[]);
  }finally{await page.close();}
});

test('a failed run turns the status red, keeps the history current and a later success clears it',async()=>{
  const {page,server,errors}=await open();
  try{
    server.runSync_=()=>{throw new Error('Dienstplan nicht erreichbar');};
    await page.locator('#closeSettings').click();
    await page.locator('#dashboardSync').click();
    await page.locator('#statusCard[data-state="error"]').waitFor();
    assert.equal(await page.locator('#status').textContent(),'Letzter Lauf fehlgeschlagen');
    assert.equal(await page.locator('#lastError').textContent(),'Letzte Meldung: Dienstplan nicht erreichbar');
    assert.match(await page.locator('#history .what').first().textContent(),/^Fehler: Dienstplan nicht erreichbar/);
    server.runSync_=()=>0;
    await page.locator('#dashboardSync').click();
    await page.locator('#statusCard[data-state="paused"]').waitFor();
    assert.equal(await page.locator('#lastError').textContent(),'');
    assert.equal(await page.locator('#history li').count(),2);
    assert.match(await page.locator('#lastSync').textContent(),/gerade eben/);
    assert.deepEqual(errors,[]);
  }finally{await page.close();}
});

test('new accounts get a setup guide, and the owner an update notice, on a phone in dark mode',async()=>{
  const app=shared();app.project.set('appOwnerEmail',alice);
  const {page,server,errors}=await open({}, {width:390,height:844},0,app);
  try{
    assert.equal(await page.locator('#setupGuide').isVisible(),true);
    assert.equal(await page.locator('#setupSteps li').count(),4);
    assert.deepEqual(await page.locator('#setupSteps li.done strong').allTextContents(),['Dienstplan verbinden','Quellen und Kalender wählen']);
    server.getRosterICal_=()=>'BEGIN:VCALENDAR\nVERSION:2.0\nEND:VCALENDAR';
    await page.locator('#preview').click();await page.getByText('Vorschau geladen. Im Kalender wurde nichts geändert.',{exact:true}).waitFor();
    assert.equal(await page.locator('#setupSteps li.done').count(),3);
    assert.equal(await page.locator('#updateNotice').isVisible(),false);
    app.project.set('availableVersion',String(server.version+1));
    await page.evaluate(()=>action('getAppState',''));
    await page.locator('#closeSettings').click();
    assert.equal(await page.locator('#updateTitle').textContent(),'Version '+(server.version+1)+' ist verfügbar');
    assert.match(await page.locator('#privacyLink').getAttribute('href'),/datenschutz\.html$/);
    const light=await page.evaluate(()=>getComputedStyle(document.documentElement).backgroundColor);
    await page.emulateMedia({colorScheme:'dark'});
    const dark=await page.evaluate(()=>({page:getComputedStyle(document.documentElement).backgroundColor,
      text:getComputedStyle(document.body).color,card:getComputedStyle(document.getElementById('overview')).backgroundColor}));
    const brightness=color=>color.match(/\d+/g).slice(0,3).reduce((sum,part)=>sum+Number(part),0);
    assert.notEqual(dark.page,light);assert.ok(brightness(dark.page)<120);assert.ok(brightness(dark.card)<160);assert.ok(brightness(dark.text)>600);
    assert.equal(await page.evaluate(()=>document.documentElement.scrollWidth>window.innerWidth),false);
    await page.waitForTimeout(250); // Let colour transitions finish before the picture.
    await page.screenshot({path:shot('overview-mobile-dark'),fullPage:true});
    await page.locator('#editSettings').click();
    assert.equal(await page.evaluate(()=>document.documentElement.scrollWidth>window.innerWidth),false);
    await realUi(page);await page.locator('#tab-advanced').click();
    assert.equal(await page.locator('#advanced').isVisible(),true);assert.equal(await page.locator('#sectionSources').isVisible(),false);
    await page.screenshot({path:shot('settings-mobile-dark'),fullPage:true});
    assert.deepEqual(errors,[]);
  }finally{await page.close();}
});

// Runs inside the page: the contrast of every visible piece of text against what is painted behind it.
function lowContrastText(minimum) {
  const canvas=document.createElement('canvas').getContext('2d',{willReadFrequently:true});
  const rgba=color=>{canvas.clearRect(0,0,1,1);canvas.fillStyle=color;canvas.fillRect(0,0,1,1);const d=canvas.getImageData(0,0,1,1).data;return [d[0],d[1],d[2],d[3]/255];};
  const over=(top,under)=>[0,1,2].map(i=>top[i]*top[3]+under[i]*(1-top[3])).concat(1);
  const luminance=color=>color.slice(0,3).map(v=>{v/=255;return v<=.03928?v/12.92:Math.pow((v+.055)/1.055,2.4);}).reduce((sum,v,i)=>sum+v*[.2126,.7152,.0722][i],0);
  const backdrop=element=>{
    const layers=[];
    for(let node=element;node;node=node.parentElement){const color=rgba(getComputedStyle(node).backgroundColor);if(color[3]>0)layers.push(color);if(color[3]===1)break;}
    return layers.reverse().reduce((under,top)=>over(top,under),[255,255,255,1]);
  };
  const failures=[];
  for(const element of document.querySelectorAll('body *')){
    if(!element.checkVisibility({checkOpacity:true,checkVisibilityCSS:true})||element.closest(':disabled'))continue;
    // A template field shows its text through the coloured layer beneath it, which is measured like any other text.
    if(element.tagName==='TEXTAREA'&&element.closest('.template-input'))continue;
    const control=['INPUT','SELECT','TEXTAREA'].includes(element.tagName)&&element.type!=='checkbox';
    if(!control&&!Array.from(element.childNodes).some(node=>node.nodeType===3&&node.textContent.trim()))continue;
    const behind=backdrop(element),text=over(rgba(getComputedStyle(element).color),behind);
    const light=Math.max(luminance(text),luminance(behind)),dark=Math.min(luminance(text),luminance(behind));
    const ratio=(light+.05)/(dark+.05);
    if(ratio<minimum)failures.push(ratio.toFixed(2)+' '+element.tagName.toLowerCase()+(element.id?'#'+element.id:'')+' "'+(element.textContent||element.value||'').trim().slice(0,30)+'"');
  }
  return failures;
}
const pageBrightness=page=>page.evaluate(()=>getComputedStyle(document.documentElement).backgroundColor.match(/\d+/g).slice(0,3).reduce((sum,part)=>sum+Number(part),0));

test('all text stays readable in the light and dark scheme, automatic or chosen by hand',async()=>{
  const app=shared();app.project.set('appOwnerEmail',alice);
  const {page,server,errors}=await open({ignoreEvents:[{title:'Chemie',weekday:'Mo',start:'08:30',end:'10:00'}]},{width:1120,height:950},0,app);
  try{
    const user=app.users.get(alice);
    user.set('lastSyncAt',new Date(Date.now()-600000).toISOString());user.set('lastSyncStats',JSON.stringify({added:12,updated:3,removed:1}));
    user.set('lastSyncError','Dienstplan-Zugriff abgelehnt');user.set('lastSyncDiagnostic','Bericht');
    user.set('syncHistory',JSON.stringify([{at:new Date().toISOString(),ms:2100,ok:false,error:'Dienstplan-Zugriff abgelehnt'},{at:new Date(Date.now()-9e5).toISOString(),ms:4200,ok:true,added:1,updated:0,removed:0}]));
    app.project.set('availableVersion',String(server.version+1));
    await page.evaluate(()=>action('getAppState',''));
    await page.locator('#editConnection').click();
    // [device preference, choice in the app, expected result]
    for(const [device,choice,dark] of [['light','auto',false],['dark','auto',true],['light','dark',true],['dark','light',false]]){
      await page.emulateMedia({colorScheme:device});
      await page.locator('#themeChoice').selectOption(choice);
      await page.waitForTimeout(250); // Colour transitions end before measuring.
      const label=device+' device, '+choice+' choice';
      assert.equal(await pageBrightness(page)<150,dark,label);
      assert.equal(await page.evaluate(()=>document.querySelector('meta[name="color-scheme"]').content),choice==='auto'?'light dark':'only '+choice);
      for(const view of ['#closeSettings','#editSettings']){
        assert.deepEqual(await page.evaluate(lowContrastText,4.5),[],label+' before '+view);
        if(view==='#closeSettings'){await page.locator(view).click();await page.locator('#historyPanel:not([open]) summary').click({timeout:1000}).catch(()=>{});}
        else await page.locator(view).click();
      }
      if(dark&&choice==='dark')await page.screenshot({path:shot('settings-chosen-dark'),fullPage:true});
    }
    assert.deepEqual(errors,[]);
  }finally{await page.close();}
});

test('the public pages and the access notice are readable in both schemes',async()=>{
  const denied=load(shared(),'stranger@example.com').accessDeniedPage_();
  for(const colorScheme of ['light','dark']){
    const page=await browser.newPage({viewport:{width:900,height:900},colorScheme});
    try{
      for(const file of ['index.html','datenschutz.html']){
        await page.goto('file://'+path.join(__dirname,'../docs',file));
        assert.equal(await pageBrightness(page)<150,colorScheme==='dark',file);
        assert.deepEqual(await page.evaluate(lowContrastText,4.5),[],file+' in '+colorScheme);
      }
      await page.screenshot({path:shot('website-'+colorScheme)});
      await page.setContent(denied);
      assert.deepEqual(await page.evaluate(lowContrastText,4.5),[],'access notice in '+colorScheme);
    }finally{await page.close();}
  }
});

test('an expired roster access is shown once, with a direct way to enter a new token',async()=>{
  const {page,server,app,calls,errors,actualRunSync}=await open();
  try{
    server.runSync_=actualRunSync; // The real run, which renews the token first.
    server.UrlFetchApp={fetch:url=>({getResponseCode:()=>200,getContentText:()=>JSON.stringify(url.endsWith('auth/refreshToken')?{data:null}:[])})};
    await page.locator('#closeSettings').click();
    await page.locator('#dashboardSync').click();
    await page.locator('#statusCard[data-state="error"]').waitFor();
    assert.match(await page.locator('#lastError').textContent(),/neuen Dienstplan-Token eintragen/);
    // One report of the failure: the status card. No second copy in the progress bar or a banner.
    assert.equal(await page.locator('#syncPanel').isVisible(),false);
    assert.equal(await page.locator('#globalMessage').isVisible(),false);
    assert.equal(await page.locator('#tokenNotice').isVisible(),true);
    assert.equal(await page.locator('#connectionBadge').textContent(),'Zugangsdaten gespeichert – Verbindung noch prüfen');
    assert.equal(app.users.get(alice).get('rosterUserToken'),'saved-token');
    await page.screenshot({path:shot('token-expired'),fullPage:true});

    // Reloading the page shows the same single report.
    await page.evaluate(()=>initialize());
    assert.equal(await page.locator('#syncPanel').isVisible(),false);
    assert.equal(await page.locator('#globalMessage').isVisible(),false);

    await page.locator('#enterToken').click();
    assert.equal(await page.locator('#preferences').isVisible(),true);
    assert.equal(await page.locator('#token').isVisible(),true);
    assert.equal(await page.evaluate(()=>document.activeElement.id),'token');
    await page.locator('#token').fill('new-token');
    await save(page);
    assert.equal(app.users.get(alice).get('rosterUserToken'),'new-token');
    assert.equal(await page.locator('#tokenNotice').isVisible(),false);
    assert.ok(calls.includes('saveAppSettings'));
    assert.deepEqual(errors,[]);
  }finally{await page.close();}
});

test('the owner sees how every account is doing, and error emails are preselected',async()=>{
  const app=shared();app.project.set('appOwnerEmail',alice);
  app.project.set('allowedUserEmails',JSON.stringify([alice,bob,'carol@example.com']));
  const now=Date.now();
  app.project.set('health:'+bob,JSON.stringify({email:bob,enabled:true,interval:15,at:new Date(now-90*60000).toISOString(),ok:false,since:new Date(now-2*3600000).toISOString(),problem:'Dienstplan-Zugriff abgelehnt'}));
  app.project.set('health:carol@example.com',JSON.stringify({email:'carol@example.com',enabled:true,interval:15,at:new Date(now-10*60000).toISOString(),ok:true}));
  const {page,errors}=await open({}, {width:1120,height:950},0,app);
  try{
    assert.equal(await page.locator('#emailSettings select').inputValue(),'self');
    assert.match(await page.locator('#emailSettings').textContent(),/höchstens alle drei Tage/);
    await page.locator('#closeSettings').click();
    await page.locator('#manageAccess').click();
    await page.locator('#inviteList li').first().waitFor();
    const rows=await page.locator('#inviteList li').allTextContents();
    assert.ok(rows.some(row=>row.includes(bob)&&row.includes('Fehler seit')&&row.includes('Dienstplan-Zugriff abgelehnt')),rows.join('\n'));
    assert.ok(rows.some(row=>row.includes('carol@example.com')&&row.includes('Läuft · letzter Lauf vor 10 Minuten')),rows.join('\n'));
    assert.match(await page.locator('#ownerInfo').textContent(),/Noch keine Rückmeldung|Aktiviert|Läuft/);
    assert.equal(await page.locator('#inviteList .account-state.problem').count(),1);
    assert.deepEqual(await page.evaluate(lowContrastText,4.5),[]);
    await page.locator('#adminPanel').screenshot({path:shot('access-health')});
    assert.deepEqual(errors,[]);
  }finally{await page.close();}
});

test('after triggers were recreated on opening, the overview says so once',async()=>{
  const app=shared();
  const {page,server,errors}=await open({}, {width:1120,height:950},0,app);
  try{
    app.users.get(alice).set('triggersRepairedAt',new Date().toISOString());
    await page.evaluate(()=>initialize());
    await page.getByText('Die automatische Synchronisierung lief seit einiger Zeit nicht mehr und wurde beim Öffnen neu eingerichtet.',{exact:true}).waitFor();
    app.users.get(alice).set('triggersRepairedAt',new Date(Date.now()-3600000).toISOString());
    await page.evaluate(()=>{document.getElementById('globalMessage').textContent='';document.getElementById('message').textContent='';});
    await page.evaluate(()=>initialize());
    assert.equal(await page.getByText('wurde beim Öffnen neu eingerichtet',{exact:false}).count(),0,'An older repair is not announced again');
    assert.deepEqual(errors,[]);
  }finally{await page.close();}
});

test('missing Google permissions show a notice with a link to grant them',async()=>{
  const {page,server,errors}=await open();
  try{
    server.ScriptApp.AuthMode={FULL:'FULL'};
    server.ScriptApp.AuthorizationStatus={REQUIRED:'REQUIRED',NOT_REQUIRED:'NOT_REQUIRED'};
    server.ScriptApp.getAuthorizationInfo=()=>({getAuthorizationStatus:()=>'REQUIRED',getAuthorizationUrl:()=>'https://script.google.com/authorize?x'});
    await page.evaluate(()=>action('getAppState',''));
    await page.locator('#closeSettings').click();
    assert.equal(await page.locator('#authNotice').isVisible(),true);
    assert.equal(await page.locator('#authLink').getAttribute('href'),'https://script.google.com/authorize?x');
    await page.locator('#dashboardEnable').click();
    await page.getByText('Für automatische Läufe fehlen Berechtigungen. Bitte über „Berechtigungen erteilen“ allen Berechtigungen zustimmen und danach die Automatik aktivieren.',{exact:true}).waitFor();
    assert.deepEqual(await page.evaluate(lowContrastText,4.5),[]);
    await page.screenshot({path:shot('permissions-missing'),fullPage:false});
    server.ScriptApp.getAuthorizationInfo=()=>({getAuthorizationStatus:()=>'NOT_REQUIRED',getAuthorizationUrl:()=>null});
    await page.evaluate(()=>action('getAppState',''));
    assert.equal(await page.locator('#authNotice').isVisible(),false);
    assert.deepEqual(errors,[]);
  }finally{await page.close();}
});

test('inviting someone names the second step: sharing the script project as viewer',async()=>{
  const app=shared();app.project.set('appOwnerEmail',alice);
  app.project.set('allowedUserEmails',JSON.stringify([alice,bob]));
  app.project.set('health:'+bob,JSON.stringify({email:bob,enabled:true,interval:15,enabledAt:new Date(Date.now()-5*3600000).toISOString()}));
  const {page,errors}=await open({}, {width:1120,height:950},0,app);
  try{
    await page.locator('#closeSettings').click();
    await page.locator('#manageAccess').click();
    await page.locator('#inviteList li').first().waitFor();
    assert.equal(await page.locator('#projectLink').getAttribute('href'),'https://script.google.com/home/projects/script-'+alice+'/edit');
    assert.match(await page.locator('#adminPanel').textContent(),/Jede eingeladene Adresse braucht zwei Freigaben/);
    assert.match(await page.locator('#inviteList').textContent(),/Kein automatischer Lauf seit .* – Skriptprojekt als Betrachter geteilt\?/);
    await page.locator('#inviteEmail').fill('new@example.com');
    await page.locator('#addInvite').click();
    await page.getByText('Zugriff gespeichert. Teile jetzt das Skriptprojekt mit new@example.com als Betrachter und gib danach den App-Link weiter.',{exact:true}).waitFor();
    await page.getByRole('button',{name:'Zugriff für new@example.com entziehen',exact:true}).click();
    await page.getByText('Zugriff gespeichert.',{exact:true}).waitFor();
    assert.deepEqual(await page.evaluate(lowContrastText,4.5),[]);
    await page.locator('#adminPanel').screenshot({path:shot('access-sharing')});
    assert.deepEqual(errors,[]);
  }finally{await page.close();}
});

test('the template editor previews live, inserts placeholders, refuses typos and saves',async()=>{
  const {page,app,errors}=await open({sourceCalendars:[['ROSTER','Dienstplan','5']]});
  try {
    await realUi(page);await page.locator('#tab-templates').click();
    const description=page.getByRole('textbox',{name:'Beschreibung',exact:true});
    const title=page.getByRole('textbox',{name:'Titel eigener Dienste',exact:true});
    const preview=page.locator('#templatePreview'),card=preview.locator('.event-card');
    await card.locator('.event-card-title').waitFor();
    assert.equal(await card.locator('.event-card-title').textContent(),'ITW | ITW Aachen (Notfallsanitäter)');
    await title.fill('{code} ab ');
    await page.locator('#templateChips button',{hasText:'{beginn}'}).click();
    assert.equal(await title.inputValue(),'{code} ab {beginn}','the chip goes where the caret was');
    assert.equal(await card.locator('.event-card-title').textContent(),'ITW ab 07:30');
    await description.fill('[Ich löse ab: {übernahme}]\n{fahrzeug}\n{teem}');
    assert.match(await preview.textContent(),/Beschreibung: Unbekannter Platzhalter \{fahrzeug\}\. Unbekannter Platzhalter \{teem\}\. Meintest du \{team\}\?/);
    await page.getByRole('button',{name:'Einstellungen speichern',exact:true}).click();
    assert.match(await description.evaluate(control=>control.validationMessage),/^Unbekannter Platzhalter \{fahrzeug\}\./);
    await description.fill('{typ}');
    await page.getByLabel('Zeile einfügen',{exact:true}).selectOption('ablösung');
    await page.getByLabel('Zeile einfügen',{exact:true}).selectOption('ablösung');
    assert.equal(await description.inputValue(),'{typ}\n[Ablösung: {ablösung}]','a crew line is added once');
    // A ready-made line goes below the line the caret is in, not to the end.
    await description.fill('{name}\n{typ}\n{hinweis}');await description.evaluate(control=>control.setSelectionRange(3,3));
    await page.getByLabel('Zeile einfügen',{exact:true}).selectOption('team');
    assert.equal(await description.inputValue(),'{name}\n[Team: {team}]\n{typ}\n{hinweis}');
    await description.fill('[Ich löse ab: {übernahme}]');
    assert.equal(await card.locator('.event-card-description').textContent(),'Ich löse ab: Lena Probe');
    await save(page);
    const saved=JSON.parse(app.users.get(alice).get('preferences'));
    assert.equal(saved.rosterTitleTemplate,'{code} ab {beginn}');
    assert.equal(saved.descriptionTemplate,'[Ich löse ab: {übernahme}]');
    // Restoring the defaults can be taken back, until something is typed.
    const undo=page.getByRole('button',{name:'Rückgängig',exact:true});
    assert.equal(await undo.isVisible(),false);
    await page.getByRole('button',{name:'Standard wiederherstellen',exact:true}).click();
    assert.equal(await card.locator('.event-card-title').textContent(),'ITW | ITW Aachen (Notfallsanitäter)');
    await undo.click();
    assert.equal(await title.inputValue(),'{code} ab {beginn}');assert.equal(await description.inputValue(),'[Ich löse ab: {übernahme}]');
    assert.equal(await undo.isVisible(),false);
    await page.getByRole('button',{name:'Standard wiederherstellen',exact:true}).click();await title.pressSequentially(' ');
    assert.equal(await undo.isVisible(),false);
    assert.deepEqual(errors,[]);
  } finally {await page.close();}
});

test('the template editor suggests placeholders, formats text and shows each kind of duty',async()=>{
  const {page,app,errors}=await open({sourceCalendars:[['ROSTER','Dienstplan','5']]});
  try {
    await realUi(page);await page.locator('#tab-templates').click();
    const description=page.getByRole('textbox',{name:'Beschreibung',exact:true});
    const card=page.locator('#templatePreview .event-card'),list=page.locator('#templateSuggestions');
    assert.equal(await page.locator('#tab-templates').getAttribute('aria-selected'),'true');
    // Typing "{" offers placeholders; arrow keys and Enter pick one, also by its ASCII spelling.
    await description.fill('');await description.pressSequentially('Mit {ue');
    assert.equal(await list.locator('code').first().textContent(),'{übernahme}','names that start with the typed letters come first');
    await description.press('Enter');
    assert.equal(await description.inputValue(),'Mit {übernahme}');assert.equal(await list.isVisible(),false);
    await description.pressSequentially('\n- {te');await description.press('Enter');await description.press('ArrowLeft');
    await description.pressSequentially(':');
    assert.deepEqual(await list.locator('code').allTextContents(),['{team:einzeln}','{team:anzahl}']);
    await description.press('Escape');assert.equal(await list.isVisible(),false);
    await description.fill('{name}\n- {team:einzeln}\n[Karte](https://example.com/?q={arbeitsplatz})');
    // The toolbar wraps the selection.
    await description.evaluate(control=>control.setSelectionRange(0,6));
    await page.getByRole('button',{name:'Fett',exact:true}).click();
    assert.equal((await description.inputValue()).split('\n')[0],'**{name}**');
    // The preview is the formatted event, built from elements and never from raw HTML.
    assert.equal(await card.locator('.event-card-description b').textContent(),'ITW werktags Präsenz');
    assert.deepEqual(await card.locator('.event-card-description li').allTextContents(),['Max Mustermann','Erika Musterfrau']);
    assert.equal(await card.locator('.event-card-description a').getAttribute('href'),'https://example.com/?q=ITW%20Aachen');
    assert.match(await page.locator('#templatePreview .template-notes').textContent(),/^Formatiert\./);
    // Each example shows what stays when values are missing.
    await page.locator('#templateExample').selectOption('bare');
    assert.equal(await card.locator('.event-card-description li').count(),0);
    assert.equal(await card.locator('.event-card-title').textContent(),'ITW | ITW Aachen');
    await page.locator('#templateExample').selectOption('tentative');
    assert.match(await card.locator('.event-card-title').textContent(),/^Vorläufig: ITW/);
    await page.getByRole('textbox',{name:'Titel für Dienstpläne anderer Personen',exact:true}).focus();
    assert.equal(await page.locator('#templateExample').inputValue(),'colleague','the preview follows the field being edited');
    assert.equal(await card.locator('.event-card-title').textContent(),'Kim Muster · ITW');
    await page.locator('#templates details.template-help summary').nth(1).click();
    assert.equal(await page.locator('#templateSyntax .template-guide-row').count(),10);
    await page.locator('#templates').screenshot({path:shot('vorlagen-desktop')});
    await save(page);
    assert.equal(JSON.parse(app.users.get(alice).get('preferences')).descriptionTemplate,'**{name}**\n- {team:einzeln}\n[Karte](https://example.com/?q={arbeitsplatz})');
    assert.deepEqual(errors,[]);
  } finally {await page.close();}
});

test('each source is one closed line that names itself and opens for editing',async()=>{
  const app=shared();load(app,alice);app.calendars.get(alice).push({id:'cal-privat',summary:'Privat',timeZone:'Europe/Berlin',accessRole:'owner'});
  const {page,errors}=await open({sourceCalendars:[['ROSTER','Dienstplan',5,'calendar-'+alice],['TEAM_ROSTER:456','Dienstplan',3,'calendar-'+alice,'Kim Muster'],['https://calendar.example.org/a.ics','Privat',9,'cal-privat']]},{width:1120,height:950},0,app);
  try {
    await realUi(page);
    const rows=page.locator('#sources details');
    assert.equal(await rows.count(),3);
    assert.equal(await rows.evaluateAll(list=>list.some(row=>row.open)),false,'closed until needed');
    assert.deepEqual(await rows.locator('summary').evaluateAll(list=>list.map(node=>Array.from(node.children,child=>child.textContent))),
      [['Eigener Dienstplan','Dienstplan'],['Dienstplan von Kim Muster','Dienstplan'],['calendar.example.org','Privat']]);
    assert.equal(await rows.first().getByLabel('Zielkalender',{exact:true}).isVisible(),false);
    // Opening a line shows its fields; the line follows what is chosen.
    await rows.nth(2).locator('summary').click();
    await rows.nth(2).getByLabel('Zielkalender',{exact:true}).selectOption('__new');
    await rows.nth(2).getByLabel('Name des neuen Kalenders',{exact:true}).fill('Verein');
    assert.equal(await rows.nth(2).locator('.source-target').textContent(),'Verein');
    await page.getByRole('button',{name:'Quelle hinzufügen',exact:true}).click();
    assert.equal(await rows.count(),4);assert.equal(await rows.nth(3).evaluate(row=>row.open),true,'a new source opens for editing');
    await rows.nth(3).getByRole('button',{name:'Quelle entfernen',exact:true}).click();
    assert.equal(await rows.count(),3);
    // A mistake inside a closed line opens it.
    await rows.nth(2).getByLabel('Name des neuen Kalenders',{exact:true}).fill('');
    await rows.nth(2).locator('summary').click();
    await page.getByRole('button',{name:'Einstellungen speichern',exact:true}).click();
    assert.equal(await rows.nth(2).evaluate(row=>row.open),true);
    await page.screenshot({path:shot('quellen-desktop'),fullPage:true});
    assert.deepEqual(errors,[]);
  } finally {await page.close();}
});

test('settings are tabs: one area at a time, arrow keys, and a mistake opens its area',async()=>{
  const {page,errors}=await open({sourceCalendars:[['ROSTER','Dienstplan','5']]});
  try {
    await realUi(page);
    const tabs=page.locator('#sectionNav [role="tab"]');
    assert.deepEqual(await tabs.allTextContents().then(list=>list.map(text=>text.trim())),['Quellen','Dienstplan','Vorlagen','Abgleich','Ausblenden','Erweitert']);
    assert.equal(await page.locator('#tab-sources').getAttribute('aria-selected'),'true');
    assert.equal(await page.locator('.tab-panel:visible').count(),1);
    await page.locator('#tab-sync').click();
    assert.equal(await page.locator('#sectionSchedule').isVisible(),true);assert.equal(await page.locator('#sectionSources').isVisible(),false);
    await page.locator('#tab-sync').press('ArrowRight');
    assert.equal(await page.locator('#tab-rules').getAttribute('aria-selected'),'true');
    await page.locator('#tab-rules').press('ArrowLeft');await page.locator('#tab-sync').press('ArrowLeft');
    assert.equal(await page.locator('#tab-templates').getAttribute('aria-selected'),'true');
    // A field in another tab that cannot be saved brings its tab forward.
    await page.locator('#template-descriptionTemplate').fill('{fahrzeug}');
    await page.locator('#tab-advanced').click();
    await page.getByRole('button',{name:'Einstellungen speichern',exact:true}).click();
    assert.equal(await page.locator('#tab-templates').getAttribute('aria-selected'),'true');
    assert.equal(await page.locator('#template-descriptionTemplate').isVisible(),true);
    assert.deepEqual(errors,[]);
  } finally {await page.close();}
});

test('the save bar appears only with unsaved changes or a message, and roster settings only with a roster',async()=>{
  const {page,app,errors}=await open({sourceCalendars:[['ROSTER','Dienstplan','5']]});
  try {
    await realUi(page);
    const bar=page.locator('#savebar'),button=page.getByRole('button',{name:'Einstellungen speichern',exact:true});
    const tabs=()=>page.locator('#sectionNav [role="tab"]:visible').allTextContents().then(list=>list.map(text=>text.trim()));
    const shown=async(tab,selector)=>{await page.locator('#tab-'+tab).click();return page.locator(selector).isVisible();};
    assert.equal(await bar.isVisible(),false,'nothing to save right after loading');
    assert.equal(await page.getByText('Eigenen Dienstplan übernehmen').count(),0,'the source list alone decides');
    assert.deepEqual(await tabs(),['Quellen','Dienstplan','Vorlagen','Abgleich','Ausblenden','Erweitert']);
    assert.equal(await shown('sync','label:has([data-preference="rosterTimeZone"])'),true);
    assert.equal(await shown('rules','#shiftCodes'),true);
    // Without a roster among the sources its tabs and settings go.
    await page.locator('#tab-roster').click();await page.locator('#tab-sources').click();
    await page.locator('#sources details summary').first().click();
    const kind=page.locator('[data-source-row]').first().getByLabel('Quelle',{exact:true});
    await page.locator('#tab-templates').click();await page.locator('#tab-sources').click();
    await kind.selectOption('ICS');
    assert.deepEqual(await tabs(),['Quellen','Abgleich','Ausblenden','Erweitert']);
    assert.equal(await shown('sync','label:has([data-preference="rosterTimeZone"])'),false);
    assert.equal(await shown('rules','#shiftCodes'),false);
    assert.equal(await shown('advanced','label:has([data-preference="rosterUrl"])'),false);
    assert.equal(await page.locator('label:has([data-preference="showSkipMessage"])').isVisible(),true);
    assert.equal(await bar.isVisible(),true);assert.equal(await button.isVisible(),true);
    assert.equal(await page.locator('#dirtyHint').textContent(),'Änderungen noch nicht gespeichert.');
    // Another person's roster brings back what applies to it, but not the own-roster options.
    await page.locator('#tab-sources').click();await kind.selectOption('TEAM_ROSTER');
    assert.deepEqual(await tabs(),['Quellen','Dienstplan','Vorlagen','Abgleich','Ausblenden','Erweitert']);
    assert.equal(await shown('roster','#sectionConnection'),true);assert.equal(await page.locator('#sectionContent').isVisible(),false);
    // A tab that goes away while it is open hands over to the sources.
    await page.locator('#tab-sources').click();await kind.selectOption('ROSTER');await page.locator('#tab-templates').click();
    await page.evaluate(()=>{const control=document.querySelector('[data-source-kind]');control.value='ICS';control.dispatchEvent(new Event('change',{bubbles:true}));});
    assert.equal(await page.locator('#tab-sources').getAttribute('aria-selected'),'true');
    await kind.selectOption('ROSTER');
    await save(page);
    assert.equal(await button.isVisible(),false,'saved: only the confirmation remains');
    assert.equal(await bar.isVisible(),true);
    await page.locator('#tab-sync').click();await page.locator('[data-preference="onlyFutureEvents"]').check();
    assert.equal(await page.locator('#message').textContent(),'');assert.equal(await button.isVisible(),true);
    await save(page);
    await page.evaluate(()=>{$('message').textContent='';updateSavebar();});
    assert.equal(await bar.isVisible(),false,'once the confirmation is gone, so is the bar');
    assert.equal(JSON.parse(app.users.get(alice).get('preferences')).onlyFutureEvents,true);
    assert.deepEqual(errors,[]);
  } finally {await page.close();}
});

test('the template fields mark their parts in place and preview the duty the last run saw',async()=>{
  const app=shared(),server=load(app,alice),store=new Map();
  // What a run leaves in the account's own cache: the next duty, with the crew it worked out.
  store.set('previewDuty',JSON.stringify({tentative:false,crew:{team:true,ablösung:false,übernahme:false},values:{code:'ITN',arbeitsplatz:'ITW Aachen',rolle:'',name:'ITW werktags Nacht',typ:'Nachtdienst',person:'',bemerkung:[],team:['Max Mustermann'],ablösung:[],übernahme:[],hinweis:[],datum:'03.12.2026','datum:kurz':'03.12.',wochentag:'Donnerstag','wochentag:kurz':'Do',beginn:'16:00',ende:'07:30',dauer:'15h30'}}));
  const cache={getUserCache:()=>({get:key=>store.get(key)??null,put:(key,value)=>store.set(key,value),remove:key=>store.delete(key),removeAll:()=>{}}),getScriptCache:()=>({get:()=>null,put(){},remove(){}})};
  server.CacheService=cache;
  const {page,server:pageServer,errors}=await open({sourceCalendars:[['ROSTER','Dienstplan','5']]},{width:1120,height:950},0,app);
  try {
    pageServer.CacheService=cache;await page.evaluate(()=>action('getAppState',''));
    await realUi(page);await page.locator('#tab-templates').click();
    const description=page.getByRole('textbox',{name:'Beschreibung',exact:true}),card=page.locator('#templatePreview .event-card');
    assert.deepEqual(await page.locator('#templateExample option').allTextContents().then(list=>list.slice(0,2)),['Mein nächster Dienst','Eigener Dienst']);
    assert.equal(await card.locator('.event-card-title').textContent(),'ITN | ITW Aachen');
    assert.equal(await card.locator('.event-card-when').textContent(),'Donnerstag, 03.12.2026 · 16:00–07:30');
    // The team was worked out in that run, the relief was not: the preview says so instead of showing nothing.
    await description.fill('[Team: {team}]\n[Ablösung: {ablösung}]');
    assert.equal(await card.locator('.event-card-description').textContent(),'Team: Max Mustermann');
    assert.match(await page.locator('#templatePreview .template-notes').textContent(),/^\{ablösung\} erscheint hier erst nach dem nächsten Lauf/);
    // The coloured copy under the field always holds the same text and marks what is wrong.
    await description.fill('**{name}**\n- {team:einzeln}\n{teem} \\[x\\]');
    const layer=page.locator('#template-descriptionTemplate').locator('xpath=preceding-sibling::pre');
    assert.equal(await layer.textContent(),'**{name}**\n- {team:einzeln}\n{teem} \\[x\\]\n');
    assert.deepEqual(await layer.locator('.tpl-value').allTextContents(),['{name}','{team:einzeln}','{teem}']);
    assert.deepEqual(await layer.locator('.tpl-bad').allTextContents(),['{teem}']);
    assert.deepEqual(await layer.locator('.tpl-mark').allTextContents(),['**','**','- ','\\[','\\]']);
    // Both layers set the text identically, so every letter sits on its coloured copy.
    assert.deepEqual(await description.evaluate(control=>{const a=getComputedStyle(control),b=getComputedStyle(control.previousElementSibling);
      return ['fontFamily','fontSize','lineHeight','letterSpacing','paddingTop','paddingLeft','paddingRight','borderTopWidth','whiteSpace','overflowWrap'].filter(name=>a[name]!==b[name]);}),[]);
    assert.equal(await description.evaluate(control=>control.scrollHeight<=control.clientHeight+2),true,'the field grows instead of scrolling');
    // A title stays one line.
    const title=page.getByRole('textbox',{name:'Titel eigener Dienste',exact:true});
    await title.click();await title.press('End');await title.press('Enter');await title.pressSequentially('x');
    assert.equal((await title.inputValue()).includes('\n'),false);
    assert.deepEqual(errors,[]);
  } finally {await page.close();}
});

test('mobile Ausblendregeln combine a source, dates and title, validate and round-trip', async () => {
  const sources=[['ROSTER','Dienstplan'],['webcal://uni.example/secret-key','Dienstplan']];
  const {page, server, errors} = await open({sourceCalendars:sources,ignoreEvents:['Privat']}, {width:390,height:844});
  try {
    await realUi(page);
    await page.locator('#tab-rules').click();
    const add = page.getByRole('button',{name:'Regel hinzufügen'});
    const submit = page.getByRole('button',{name:'Einstellungen speichern',exact:true});
    const rule = page.locator('[data-rule-row]').last();
    const source = rule.getByLabel('Kalenderquelle',{exact:true});
    const from = rule.getByLabel('Von',{exact:true});
    const to = rule.getByLabel('Bis einschließlich',{exact:true});
    await add.click();
    assert.deepEqual(await source.locator('option').allTextContents(),
      ['Alle Quellen','1. Eigener Dienstplan → Dienstplan','2. uni.example → Dienstplan']);
    await source.selectOption({index:2});
    await rule.getByLabel('Titel oder Suchmuster',{exact:true}).fill('Chemie');
    await from.fill('2099-01-03');
    await submit.click();
    assert.equal(await to.evaluate(input=>input.validationMessage),'Bitte ein Enddatum wählen.');
    await to.fill('2099-01-02');
    await submit.click();
    assert.match(await to.evaluate(input=>input.validationMessage),/nicht vor/);
    const rules = () => JSON.parse(JSON.stringify(server.getAppState().settings.ignoreEvents));
    assert.deepEqual(rules(),['Privat']);
    await to.fill('2099-01-03');
    await add.click();
    await from.fill('2099-02-01');
    await to.fill('2099-02-14');
    await save(page);
    const scoped={sourceIndex:1,title:'Chemie',from:'2099-01-03',to:'2099-01-03'};
    assert.deepEqual(rules(),['Privat',scoped,{from:'2099-02-01',to:'2099-02-14'}]);
    assert.equal(await from.inputValue(),'2099-02-01');
    assert.equal(await page.evaluate(()=>document.documentElement.scrollWidth <= innerWidth),true);
    await rule.getByRole('button',{name:'Ausblendregel entfernen'}).click();
    assert.match(await source.locator('option:checked').innerText(),/uni.example/);
    await save(page);
    assert.deepEqual(rules(),['Privat',scoped]);
    assert.deepEqual(errors,[]);
  } finally {await page.close();}
});

test('rule source selection follows draft rows and never silently falls back to all sources',async()=>{
  const {page,server,errors}=await open({sourceCalendars:[['ROSTER','Dienstplan'],['TEAM_ROSTER:456','Dienstplan',5,'calendar-'+alice,'Alex Meyer']]});
  try {
    await page.locator('#addSource').click();
    await page.locator('[data-source-row]').last().getByLabel('Adresse des Kalender-Abos').fill('https://uni.example/secret');
    await page.locator('#addRule').click();
    await page.locator('[data-source-row]').last().locator('[data-calendar-target]').selectOption('calendar-'+alice);
    const source=page.getByLabel('Kalenderquelle',{exact:true});
    assert.match((await source.locator('option').allTextContents())[2],/Alex Meyer/);
    await source.selectOption({index:3});
    const remove=page.getByRole('button',{name:'Quelle entfernen',exact:true});
    await remove.first().click();
    await save(page);
    const rules=()=>JSON.parse(JSON.stringify(server.getAppState().settings.ignoreEvents));
    assert.deepEqual(rules(),[{sourceIndex:1}]);
    assert.match(await source.locator('option:checked').innerText(),/uni.example/);
    await remove.last().click();
    await page.getByRole('button',{name:'Einstellungen speichern',exact:true}).click();
    assert.match(await source.evaluate(input=>input.validationMessage),/neue Kalenderquelle/);
    assert.deepEqual(rules(),[{sourceIndex:1}]);
    await source.selectOption({index:1});
    await save(page);
    assert.deepEqual(rules(),[{sourceIndex:0}]);
    assert.deepEqual(errors,[]);
  } finally {await page.close();}
});
