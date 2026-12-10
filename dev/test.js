// End-to-end check of the demo build. Usage: node dev/build-demo.js && node dev/test.js [screenshot-dir]
const { chromium } = require('playwright');
const path = require('path');
const shots = process.argv[2];
const url = 'file://' + path.join(__dirname, 'demo.html');
let failed = 0;
const ok = (cond, msg) => { console.log((cond ? 'PASS ' : 'FAIL ') + msg); if (!cond) failed++; };

(async () => {
  const browser = await chromium.launch();
  const page = await browser.newPage({ viewport: { width: 1200, height: 900 } });
  const errors = [];
  page.on('pageerror', e => errors.push(e.message));
  page.on('dialog', d => { errors.push('alert: ' + d.message()); d.accept(); });
  const shot = async name => { if (shots) await page.screenshot({ path: path.join(shots, name + '.png'), fullPage: true }); };
  const as = async (email, view) => page.evaluate(([e, v]) => { window.MOCK_USER = e; resetMemo_(); return load().then(() => go(v)); }, [email, view]);
  // test code calls server functions directly, so start each call with an empty per-request cache like real Apps Script does
  const realEvaluate = page.evaluate.bind(page);
  page.evaluate = (fn, arg) => realEvaluate(() => resetMemo_()).then(() => realEvaluate(fn, arg));

  await page.goto(url);
  await page.waitForSelector('h2');
  ok(await page.locator('h2').innerText() === 'My check-ins', 'admin with a pending request lands on My check-ins');
  await shot('1-my-checkins');

  await page.click('nav button:has-text("Students")');
  ok(await page.locator('tbody tr').count() === 4, 'students table lists 4 sample students');
  await shot('2-students');

  // add a student, auto-adding staff
  await page.click('text=+ Add student');
  await page.fill('dialog input[type=text] >> nth=0', 'Test Kid');
  ok(await page.locator('dialog select >> nth=0 >> optgroup').count() === 6, 'accommodation bank offers 6 DCAP categories');
  await page.selectOption('dialog select >> nth=0', 'Extended time on assessments');
  await page.selectOption('dialog select >> nth=0', 'Preferential seating');
  await page.fill('dialog input[placeholder="Or type your own"]', '=HYPERLINK("x")');
  await page.click('dialog button:text-is("Add")');
  await page.click('dialog button[aria-label="Remove Preferential seating"]');
  await page.fill('dialog input[placeholder^="Add teachers not on the list"]', 't1@school.example, t2@school.example');
  await page.fill('dialog input[placeholder^="Add team members not on the list"]', 'para@school.example');
  await page.click('dialog button:has-text("Save")');
  await page.waitForSelector('text=New people who can now sign in: t1@school.example, t2@school.example, para@school.example');
  ok(await page.locator('tbody tr').count() === 5, 'new student appears');
  const staff = await page.evaluate(() => readTable_('Staff').map(s => s.Email + ':' + s.Role));
  ok(staff.includes('t1@school.example:Teacher') && staff.includes('para@school.example:Special Ed Teacher'), 'typed emails were added to Staff');

  // wrong-domain email is refused
  const bad = await page.evaluate(() => { try { api_saveStudent({ name: 'X', teachers: 'a@gmail.com' }); return 'saved'; } catch (e) { return e.message; } });
  ok(/not a @school.example/.test(bad), 'outside-domain email refused: ' + bad);

  // student addresses are blocked from being added and from signing in
  const blk = await page.evaluate(() => {
    saveSettingValue_('Block Emails Containing', 'stu., 29');
    let add; try { api_saveStudent({ name: 'X', teachers: 'stu.jane@school.example' }); add = 'saved'; } catch (e) { add = e.message; }
    appendRow_('Staff', { Email: 'kid29@school.example', Name: 'Kid', Role: 'Admin', Subject: '', Active: 'Yes' });
    window.MOCK_USER = 'kid29@school.example';
    const data = api_data();
    let call; try { api_saveSettings({}); call = 'ok'; } catch (e) { call = e.message; }
    window.MOCK_USER = 'coordinator@school.example';
    return { add, err: data.error, keys: Object.keys(data).join(), call };
  });
  ok(/looks like a student address/.test(blk.add), 'a student-pattern address cannot be added');
  ok(blk.err === 'NO_ACCESS' && blk.keys === 'error,email' && /do not have access/.test(blk.call), 'a student-pattern address is refused even if typed into the Staff tab as Admin');

  // request check-in
  await page.click('button.link:has-text("Test Kid")');
  await page.click('button:has-text("Request check-in")');
  await page.fill('dialog textarea', 'Meeting next week');
  await page.click('dialog button:has-text("Send emails")');
  await page.waitForSelector('text=Sent 2 requests in 2 emails.');
  const mail = await page.evaluate(() => MOCK_MAIL.map(m => ({ to: m.to, subject: m.subject, replyTo: m.replyTo, html: m.htmlBody })));
  ok(mail.length === 2 && mail[0].to === 't1@school.example' && mail[0].replyTo === 'coordinator@school.example', 'teacher emails sent with reply-to');
  ok(mail[0].subject.includes('Test K.') && !mail[0].html.includes('Test Kid'), 'email uses first name + last initial');
  ok(/\?r=[0-9a-f-]{36}/.test(mail[0].html), 'email contains request link');
  const dup = await page.evaluate(() => api_sendRequests({ studentIds: [readTable_('Students').pop()['Student ID']] }));
  ok(dup.created === 0 && dup.skipped === 2, 'duplicate pending requests are skipped');

  // teacher view
  await as('t1@school.example', 'mine');
  const tdata = await page.evaluate(() => api_data());
  ok(tdata.students.length === 1 && tdata.responses.length === 0 && !tdata.staffList && !tdata.students[0].team, 'teacher sees only their student, no team data');
  ok((await page.locator('nav button').count()) === 1, 'teacher has only the My check-ins tab');
  const denied = await page.evaluate(() => { try { api_sendRequests({ studentIds: ['SAMPLE-1'] }); return 'sent'; } catch (e) { return e.message; } });
  ok(/Choose at least one student you manage/.test(denied), 'teacher cannot send requests');
  const denied2 = await page.evaluate(() => { try { api_saveSettings({ 'School Name': 'x' }); return 'saved'; } catch (e) { return e.message; } });
  ok(denied2 === 'Admins only.', 'teacher cannot change settings');
  await page.click('button:has-text("Respond")');
  await shot('3-teacher-form');
  await page.click('.q >> nth=0 >> text="2"');
  await page.click('.q >> nth=1 >> text="1"');
  await page.click('.q >> nth=2 >> text="N/A"');
  await page.fill('textarea[name=strengths]', 'Great in discussions');
  await page.click('button.pick:text-is("Works well with peers")');
  await page.click('button.pick:text-is("Rushes through work")');
  await page.click('button.pick:text-is("Rushes through work")');
  await page.click('button.pick:text-is("Missing or late assignments")');
  await page.click('button.pick:text-is("I use all of these regularly")');
  await page.click('button.pick:text-is("All are helping")');
  await page.selectOption('select[aria-label="Add one from the district list…"]', 'Graphic organizers');
  await page.click('.q >> nth=4 >> text="Sometimes"');
  await page.click('.q >> nth=4 >> text="Somewhat"');
  await page.fill('textarea[name=weaknesses]', '=cmd() not turning in work');
  await page.check('input[name=followUp]');
  await page.click('button:has-text("Submit check-in")');
  await page.waitForSelector('text=Thank you!');
  ok(await page.locator('text=You are all caught up').count() === 1, 'teacher to-do list is empty after submitting');
  const last = await page.evaluate(() => { const r = readTable_('Responses').pop(); return { avg: r.Average, c: r.Weaknesses, s: r.Strengths, o: r['Other Supports'], acc: r.Accommodations, fu: r['Follow Up'] }; });
  ok(last.avg === 1.5 && last.fu === 'Yes' && last.c === '=cmd() not turning in work', 'response stored (avg 1.5, follow-up)');
  const accSaved = JSON.parse(last.acc);
  ok(accSaved['Extended time on assessments'].used === 'Sometimes' && accSaved['=HYPERLINK("x")'].used === 'Regularly' && accSaved['=HYPERLINK("x")'].helping === 'Yes' && !accSaved['Preferential seating'], 'quick fill + manual override stored for the chosen accommodations');
  ok(last.s === 'Great in discussions; Works well with peers' && last.o === 'Graphic organizers', 'tapped phrases and district-list pick stored: ' + last.s + ' / ' + last.o);
  const note = await page.evaluate(() => MOCK_MAIL[MOCK_MAIL.length - 1]);
  ok(/Follow-up needed/.test(note.subject) && note.to.includes('para@school.example') && note.to.includes('coordinator@school.example') && !note.htmlBody.includes('turning in'), 'team notified without comment text');
  const again = await page.evaluate(() => { try { api_submitResponse({ requestId: readTable_('Requests').filter(r => r['Teacher Email'] === 't1@school.example')[0]['Request ID'], ratings: { Engagement: 3 } }); return 'saved'; } catch (e) { return e.message; } });
  ok(/already been responded/.test(again), 'cannot answer the same request twice');
  const other = await page.evaluate(() => { try { api_submitResponse({ studentId: 'SAMPLE-2', ratings: { Engagement: 3 } }); return 'saved'; } catch (e) { return e.message; } });
  ok(/not listed as a teacher/.test(other), 'teacher cannot submit for a student they do not teach');

  // para (case manager) sees only their student
  await as('para@school.example', 'students');
  ok(await page.locator('tbody tr').count() === 1, 'para sees only assigned student');
  await page.click('button.link:has-text("Test Kid")');
  ok(await page.locator('text=Follow-up requested.').count() === 1, 'para sees follow-up flag');
  ok(await page.locator('.card:has-text("Strengths teachers are seeing") >> text=Great in discussions').count() === 1 && await page.locator('text=Graphic organizers').count() >= 1, 'special ed sees strengths and other supports reported');
  await page.click('button:has-text("Mark as done")');
  await page.waitForSelector('text=Follow-up done.');
  ok(true, 'follow-up marked done');

  // only admins can give new people access
  const lock = await page.evaluate(() => {
    const id = readTable_('Students').pop()['Student ID'];
    const base = { id, name: 'Test Kid', accommodations: ['Extended time on assessments'], team: 'para@school.example, coordinator@school.example' };
    let fresh; try { api_saveStudent(Object.assign({ teachers: 't1@school.example, newbie@school.example' }, base)); fresh = 'saved'; } catch (e) { fresh = e.message; }
    let known; try { api_saveStudent(Object.assign({ teachers: 't1@school.example, t2@school.example' }, base)); known = 'saved'; } catch (e) { known = e.message; }
    return { fresh, known, staff: readTable_('Staff').some(s => s.Email === 'newbie@school.example') };
  });
  ok(/Not on the staff list yet: newbie@school.example/.test(lock.fresh) && !lock.staff, 'a case manager cannot give a new person access');
  ok(lock.known === 'saved', 'a case manager can still assign people an admin already added');

  // teacher can start from their last answers
  await as('t1@school.example', 'mine');
  await page.click('button:has-text("Share an update")');
  await page.click('button:has-text("Start from my last answers")');
  const copied = await page.evaluate(() => ({ a0: document.querySelector('input[name=area0]:checked').value, u0: document.querySelector('input[name=used0]:checked').value, o: document.querySelector('textarea[name=otherSupports]').value }));
  ok(copied.a0 === '2' && copied.u0 === 'Sometimes' && copied.o === 'Graphic organizers', 'last answers are copied into the form');
  const listsDenied = await page.evaluate(() => { try { api_saveLists({ strengths: 'x' }); return 'saved'; } catch (e) { return e.message; } });
  ok(listsDenied === 'Admins only.', 'only admins can change the quick lists');

  // special ed teacher picks teachers from the staff list; admin pastes a list
  await as('coordinator@school.example', 'admin');
  await page.click('button:has-text("Paste a list")');
  await page.fill('dialog textarea', 'newt1@school.example\nnewt2@school.example, Nora Two, Art\nt1@school.example');
  await page.click('dialog button:has-text("Add people")');
  await page.waitForSelector('text=Added 2 people. 1 were already on the list.');
  await as('para@school.example', 'students');
  await page.click('button.link:has-text("Test Kid")');
  await page.click('button:text-is("Edit")');
  ok(await page.locator('dialog input[placeholder^="Add teachers not on the list"]').count() === 0, 'special ed teacher cannot type in new people');
  ok(await page.locator('[data-picker=Teachers] input:checked').count() === 2, 'current teachers are ticked in the picker');
  ok(await page.locator('[data-picker=Team] label:has-text("Nora Two")').count() === 0 && await page.locator('[data-picker=Teachers] label:has-text("Nora Two (Art)")').count() === 1, 'team picker lists only special ed staff; teacher picker lists everyone');
  await page.fill('dialog input[aria-label="Search teachers"]', 'nora');
  await page.check('[data-picker=Teachers] label:has-text("Nora Two") input');
  await page.click('dialog button:has-text("Save")');
  await page.waitForSelector('text=Saved.');
  const picked = await page.evaluate(() => readTable_('Students').pop().Teachers);
  ok(picked === 't1@school.example, t2@school.example, newt2@school.example', 'picked teacher saved: ' + picked);
  await page.evaluate(() => { const st = readTable_('Students').pop(); updateRow_('Students', st._row, { Teachers: 't1@school.example, t2@school.example' }); });

  // an admin manages people but does not see students unless on the team
  const adm = await page.evaluate(() => {
    appendRow_('Staff', { Email: 'office@school.example', Name: 'Office Admin', Role: 'Admin', Subject: '', Active: 'Yes' });
    window.MOCK_USER = 'office@school.example'; resetMemo_();
    const d = api_data();
    let act; try { api_sendRequests({ studentIds: ['SAMPLE-1'] }); act = 'sent'; } catch (e) { act = e.message; }
    saveSettingValue_('Admins See All Students', 'Yes'); resetMemo_();
    const all = api_data().students.length;
    saveSettingValue_('Admins See All Students', 'No');
    return { students: d.students.length, responses: d.responses.length, staff: d.staffList.length > 5, act, all };
  });
  ok(adm.students === 0 && adm.responses === 0 && adm.staff && /Choose at least one student you manage/.test(adm.act), 'an admin who is not on any team manages staff but sees no student data');
  ok(adm.all === 5, 'the "admins see every student" setting restores the overview');

  // stranger
  await as('nobody@school.example', 'mine');
  ok(await page.locator('text=You do not have access yet').count() === 1, 'unlisted account is refused');
  const stranger = await page.evaluate(() => { try { api_submitResponse({}); return 'x'; } catch (e) { return e.message; } });
  ok(/do not have access/.test(stranger), 'unlisted account cannot call the API');

  // reminders + scheduled check-ins
  const job = await page.evaluate(() => {
    const before = MOCK_MAIL.length;
    const reqs = readTable_('Requests').filter(r => r['Teacher Email'] === 't2@school.example');
    updateRow_('Requests', reqs[0]._row, { Created: new Date(Date.now() - 4 * 86400000) });
    const st = readTable_('Students').pop();
    const realFmt = Utilities.formatDate;
    Utilities.formatDate = (d, tz, f) => f === 'u' ? '2' : realFmt(d, tz, f); // pretend it is Tuesday
    dailyJob();
    const afterReminder = MOCK_MAIL.slice(before).map(m => m.subject);
    updateRow_('Students', st._row, { 'Check-in Every (days)': 7, 'Last Check-in': new Date(Date.now() - 8 * 86400000) });
    dailyJob();
    const sched = MOCK_MAIL.slice(before + afterReminder.length).map(m => m.to + '|' + m.subject);
    return { afterReminder, sched, type: readTable_('Requests').pop().Type };
  });
  ok(job.afterReminder.length === 1 && /^Reminder:/.test(job.afterReminder[0]), 'daily job sends one reminder');
  ok(job.sched.length === 1 && job.sched[0].startsWith('t1@') && job.type === 'Scheduled', 'scheduled check-in goes only to the teacher with nothing pending');

  // upcoming meeting -> automatic request, once
  const meet = await page.evaluate(() => {
    const st = readTable_('Students').pop();
    readTable_('Requests').forEach(r => { if (r['Student ID'] === st['Student ID'] && r.Status === 'Pending') updateRow_('Requests', r._row, { Status: 'Cancelled' }); });
    const iso = n => Utilities.formatDate(new Date(Date.now() + n * 86400000), '', 'yyyy-MM-dd');
    const realFmt = Utilities.formatDate;
    Utilities.formatDate = (d, tz, f) => f === 'u' ? '2' : realFmt(d, tz, f);
    updateRow_('Students', st._row, { 'Check-in Every (days)': '', 'Next Meeting': iso(25) });
    let n = MOCK_MAIL.length; dailyJob(); const far = MOCK_MAIL.length - n;
    updateRow_('Students', st._row, { 'Next Meeting': iso(8) });
    n = MOCK_MAIL.length; dailyJob(); const near = MOCK_MAIL.slice(n);
    n = MOCK_MAIL.length; dailyJob(); const again = MOCK_MAIL.length - n;
    const req = readTable_('Requests').pop();
    return { far, near: near.length, html: near[0].htmlBody, replyTo: near[0].replyTo, again, type: req.Type, by: req['Created By'], visible: (window.MOCK_USER = 'coordinator@school.example', api_data()).students.filter(s => s.name === 'Test Kid')[0].meeting === iso(8) };
  });
  ok(meet.far === 0, 'no email when the meeting is further away than the lead time');
  ok(meet.near === 2 && /team meeting for this student is coming up/.test(meet.html) && meet.type === 'Meeting', 'teachers are emailed automatically before a meeting');
  ok(meet.by === 'para@school.example' && meet.replyTo === 'para@school.example', 'meeting request comes from the student\'s team lead');
  ok(meet.again === 0, 'meeting request is sent only once per meeting date');
  ok(meet.visible, 'meeting date is returned to the app');

  // speed: reads per page load, batched writes, data returned with every save, data inlined into the page
  const speed = await page.evaluate(() => {
    window.MOCK_USER = 'coordinator@school.example';
    resetMemo_(); MOCK_STATS.reads = 0; api_data(); const loadReads = MOCK_STATS.reads;
    resetMemo_(); MOCK_STATS.writes = 0; MOCK_STATS.reads = 0;
    const ids = readTable_('Students').filter(s => String(s['Student ID']).startsWith('SAMPLE')).map(s => s['Student ID']);
    readTable_('Requests').forEach(r => { if (r.Status === 'Pending') updateRow_('Requests', r._row, { Status: 'Cancelled' }); });
    resetMemo_(); MOCK_STATS.writes = 0;
    const res = api_sendRequests({ studentIds: ids });
    resetMemo_();
    const out = doGet({ parameter: { s: 'SAMPLE-1' } }).html;
    const m = out.match(/var BOOT = (.*); y$/);
    const boot = JSON.parse(m[1]);
    return { loadReads, created: res.created, writes: MOCK_STATS.writes, hasData: !!(res.data && res.data.students), bootUser: boot.data.me.email, bootParam: boot.params.s, raw: m[1].includes('<') };
  });
  ok(speed.loadReads <= 6, 'loading the app reads each tab once (' + speed.loadReads + ' reads)');
  ok(speed.created >= 16 && speed.writes <= 6, speed.created + ' requests are written in ' + speed.writes + ' writes');
  ok(speed.hasData, 'saving returns fresh data in the same round trip');
  ok(speed.bootUser === 'coordinator@school.example' && speed.bootParam === 'SAMPLE-1' && !speed.raw, 'first screen data is inlined into the page, safely escaped');

  // backups
  const bk = await page.evaluate(() => {
    MOCK_DRIVE.copies.length = 0; MOCK_DRIVE.changed = Date.now() + 1000;
    saveSettingValue_('Backups To Keep', 3);
    const first = backup_(false);
    MOCK_DRIVE.changed = 0;
    const unchanged = backup_(false);
    for (let i = 0; i < 4; i++) backup_(true);
    let denied; window.MOCK_USER = 't1@school.example'; resetMemo_(); try { api_backupNow(); denied = 'ok'; } catch (e) { denied = e.message; }
    window.MOCK_USER = 'coordinator@school.example'; resetMemo_();
    return { first: !!first, unchanged, total: MOCK_DRIVE.copies.length, live: MOCK_DRIVE.copies.filter(c => !c.trashed).length, status: !!api_data().backup.last, denied };
  });
  ok(bk.first && bk.unchanged === null, 'backup is made when data changed and skipped when it has not');
  ok(bk.total === 5 && bk.live === 3 && bk.status, 'old backups are trimmed to the number to keep');
  ok(bk.denied === 'Admins only.', 'only admins can trigger a backup');

  // drafts survive leaving the form
  await as('t1@school.example', 'mine');
  await page.click('button:has-text("Share an update")');
  await page.click('.q >> nth=1 >> text="4"');
  await page.fill('textarea[name=weaknesses]', 'half-typed thought');
  await page.click('button:has-text("Cancel")');
  await page.click('button:has-text("Share an update")');
  const draft = await page.evaluate(() => ({ t: document.querySelector('textarea[name=weaknesses]').value, r: (document.querySelector('input[name=area1]:checked') || {}).value }));
  ok(draft.t === 'half-typed thought' && draft.r === '4' && await page.locator('text=We restored the answers').count() === 1, 'an unfinished check-in is restored from the draft');
  await page.click('button:has-text("Start over")');
  ok(await page.inputValue('textarea[name=weaknesses]') === '', 'Start over clears the draft');

  // admin pages
  await as('coordinator@school.example', 'students');
  await page.click('button.link:has-text("Avery Example")');
  await page.hover('.chart svg', { position: { x: 300, y: 100 } });
  ok(await page.locator('.tip').isVisible(), 'chart tooltip shows on hover');
  await shot('4-student');
  await page.click('nav button:has-text("Analysis")');
  await shot('5-analysis');
  await page.click('nav button:has-text("Staff & settings")');
  await page.fill('textarea[aria-label="Strength phrases"]', 'Shows up ready\nHelps others');
  await page.click('button:has-text("Save quick lists")');
  await page.waitForSelector('text=Quick lists saved.');
  const lists = await page.evaluate(() => api_data().lists);
  ok(lists.strengths.join() === 'Shows up ready,Helps others' && lists.accommodations.length > 50 && lists.weaknesses.length === 17, 'admin can edit the quick lists');
  await shot('6-admin');
  await page.setViewportSize({ width: 390, height: 800 });
  await page.click('nav button:has-text("Students")');
  await shot('7-mobile');

  // deep link
  const rid = await page.evaluate(() => readTable_('Requests').filter(r => r['Teacher Email'] === 'coordinator@school.example' && r.Status === 'Pending')[0]['Request ID']);
  ok(!!rid, 'sample pending request exists');
  ok(errors.length === 0, 'no page errors or alerts' + (errors.length ? ': ' + errors.join(' | ') : ''));
  await browser.close();
  console.log(failed ? failed + ' FAILED' : 'ALL PASSED');
  process.exit(failed ? 1 : 0);
})().catch(e => { console.error(e); process.exit(1); });
