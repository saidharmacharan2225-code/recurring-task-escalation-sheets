/**
 * The eight test cases from the brief, run against the same Engine the sheet
 * uses. They work on a throwaway in-memory copy, so live data is never touched.
 * Calendar used: Monday 2027-01-04 onwards, Mon-Sat office, 09:30-18:30.
 */
function sampleSettings_() {
  return {
    workDays: [1, 2, 3, 4, 5, 6], workStart: '09:30', workEnd: '18:30', holidays: [],
    reminderMinutes: 120, ackMinutes: 120, resolveMinutes: 360
  };
}

function sampleTasks_(start) {
  function t(id, name, owner, freq, due, proof, anchor) {
    return { id: id, name: name, owner: owner, freq: freq, dueTime: due, proof: proof,
      anchor: anchor, start: start, pattern: '', active: true };
  }
  return [
    t('DOU', 'Daily Operations Update', 'Employee A', 1, '18:00', 'UPDATE', 'CALENDAR'),
    t('PTA', 'Portal Task A', 'Employee B', 7, '17:00', 'TICKET', 'COMPLETION'),
    t('PTB', 'Portal Task B', 'Employee C', 15, '17:00', 'TICKET', 'COMPLETION'),
    t('PTC', 'Portal Task C', 'Employee D', 30, '17:00', 'TICKET', 'COMPLETION')
  ];
}

function sampleState_() {
  return {
    settings: sampleSettings_(),
    tasks: sampleTasks_('2027-01-04'),
    team: [
      { name: 'Employee A', role: 'Employee', email: 'a@example.com' },
      { name: 'Employee B', role: 'Employee', email: 'b@example.com' },
      { name: 'Employee C', role: 'Employee', email: 'c@example.com' },
      { name: 'Employee D', role: 'Employee', email: 'd@example.com' },
      { name: 'Ops Manager', role: 'Manager', email: 'manager@example.com' },
      { name: 'Founder', role: 'Leadership', email: 'leadership@example.com' }
    ],
    cycles: [], audit: []
  };
}

/** One automation tick: open cycles, then send whatever is owed. */
function tick_(state, at, outbox) {
  var now = Engine.parse(at);
  Engine.sync(state, now);
  Engine.plan(state, now).forEach(function (m) {
    outbox.push({ at: at, level: m.level, to: m.to, cycleIds: m.cycleIds.slice() });
    Engine.markSent(state, m, now);
  });
}

function runScenarios() {
  var results = [];
  function scenario(id, title, body) {
    var evidence = [], failed = 0;
    var check = function (label, ok) {
      evidence.push((ok ? 'PASS  ' : 'FAIL  ') + label);
      if (!ok) failed++;
    };
    try { body(check); } catch (e) { evidence.push('FAIL  crashed: ' + e.message); failed++; }
    results.push({ id: id, title: title, pass: failed === 0, evidence: evidence });
  }
  var at = Engine.parse, fmt = Engine.fmt;
  var get = function (st, id) { return Engine.findCycle(st, id); };
  var sent = function (box, level, id) {
    return box.filter(function (m) { return m.level === level && m.cycleIds.indexOf(id) >= 0; });
  };

  scenario('T1', 'Recurring cycle closes and the next one is prepared', function (check) {
    var st = sampleState_();
    Engine.sync(st, at('2027-01-04 10:00'));
    var r = Engine.complete(st, 'PTA#1', 'OPS-1001', 'Employee B', at('2027-01-04 12:00'));
    check('7-day task completed with a ticket: ' + r.message, r.ok);
    check('Cycle PTA#1 is closed', get(st, 'PTA#1').status === 'DONE');
    var next = get(st, 'PTA#2');
    check('PTA#2 was created by itself', !!next);
    check('PTA#2 is due 7 days later (2027-01-11 17:00): ' + fmt(next.dueAt), fmt(next.dueAt) === '2027-01-11 17:00');
    Engine.complete(st, 'PTB#1', 'OPS-1002', 'Employee C', at('2027-01-04 12:05'));
    check('15-day task rolls to 2027-01-19', fmt(get(st, 'PTB#2').dueAt) === '2027-01-19 17:00');
    Engine.complete(st, 'PTC#1', 'OPS-1003', 'Employee D', at('2027-01-04 12:10'));
    check('30-day task falling on Wednesday 2027-02-03 stays there', fmt(get(st, 'PTC#2').dueAt) === '2027-02-03 17:00');
  });

  scenario('T2', 'Single-point completion, with bad input refused', function (check) {
    var st = sampleState_();
    Engine.sync(st, at('2027-01-04 10:00'));
    check('Empty ticket refused', !Engine.complete(st, 'PTA#1', '', 'Employee B', at('2027-01-04 11:00')).ok);
    check('"done" is not a ticket', !Engine.complete(st, 'PTA#1', 'done', 'Employee B', at('2027-01-04 11:00')).ok);
    check('Valid ticket closes it', Engine.complete(st, 'PTA#1', 'ops-2001', 'Employee B', at('2027-01-04 11:05')).ok);
    var c = get(st, 'PTA#1');
    check('Who, when and ticket are on the same record', c.doneBy === 'Employee B' && c.proof === 'OPS-2001' && c.doneAt === at('2027-01-04 11:05'));
    var reuse = Engine.complete(st, 'PTB#1', 'OPS-2001', 'Employee C', at('2027-01-04 11:10'));
    check('Same ticket cannot close a second task: ' + reuse.message, !reuse.ok);
  });

  scenario('T3', 'Daily task with no Ticket ID', function (check) {
    var st = sampleState_();
    Engine.sync(st, at('2027-01-04 10:00'));
    check('"ok" is not an update', !Engine.complete(st, 'DOU@2027-01-04', 'ok', 'Employee A', at('2027-01-04 17:00')).ok);
    var r = Engine.complete(st, 'DOU@2027-01-04', 'Dispatch 14 orders, 2 pending with courier, stock checked.', 'Employee A', at('2027-01-04 17:05'));
    check('The posted update itself is stored as proof', r.ok && get(st, 'DOU@2027-01-04').proof.indexOf('Dispatch 14') === 0);
    Engine.sync(st, at('2027-01-05 09:30'));
    check('A new cycle opens the next working day', !!get(st, 'DOU@2027-01-05'));
    Engine.sync(st, at('2027-01-10 09:30'));
    check('No cycle on Sunday 2027-01-10', !get(st, 'DOU@2027-01-10'));
    check('Tomorrow cannot be completed in advance', !Engine.complete(st, 'DOU@2027-01-10', 'x'.repeat(20), 'Employee A', at('2027-01-09 10:00')).ok);
  });

  scenario('T4', 'Manager is emailed the same day', function (check) {
    var st = sampleState_(), box = [];
    tick_(st, '2027-01-04 10:00', box);
    tick_(st, '2027-01-04 15:10', box);
    check('Employee gets one reminder before the 17:00 deadline', sent(box, 'REMINDER', 'PTA#1').length === 1);
    check('No manager mail before the deadline', sent(box, 'L1', 'PTA#1').length === 0);
    tick_(st, '2027-01-04 17:10', box);
    var mail = sent(box, 'L1', 'PTA#1');
    check('Manager mailed at 17:10, same day, about Employee B / Portal Task A', mail.length === 1 && mail[0].to === 'manager@example.com');
    check('Three portal tasks late together arrive as ONE digest', mail.length === 1 && mail[0].cycleIds.length === 3);
  });

  scenario('T5', 'Manager acknowledgement is separate from completion', function (check) {
    var st = sampleState_(), box = [];
    tick_(st, '2027-01-04 10:00', box);
    tick_(st, '2027-01-04 17:10', box);
    check('A blank acknowledgement is refused', !Engine.acknowledge(st, 'PTA#1', 'Ops Manager', '', at('2027-01-04 17:30')).ok);
    var r = Engine.acknowledge(st, 'PTA#1', 'Ops Manager', 'Spoke to B, ticket by 11am tomorrow', at('2027-01-04 17:30'));
    check('Acknowledged with a note', r.ok && get(st, 'PTA#1').ackAt === at('2027-01-04 17:30'));
    check('Acknowledging does NOT close the task', get(st, 'PTA#1').status === 'OPEN');
    Engine.complete(st, 'PTA#1', 'OPS-5001', 'Employee B', at('2027-01-05 10:45'));
    check('Later completion is visible against the same alert, marked late', get(st, 'PTA#1').status === 'DONE' && get(st, 'PTA#1').late === 'YES');
    tick_(st, '2027-01-06 18:00', box);
    check('Resolved item never reaches leadership', sent(box, 'L2', 'PTA#1').length === 0);
  });

  scenario('T6', 'Leadership escalation on silence, and on non-resolution', function (check) {
    var st = sampleState_(), box = [];
    tick_(st, '2027-01-04 10:00', box);
    tick_(st, '2027-01-04 17:10', box);
    Engine.acknowledge(st, 'PTB#1', 'Ops Manager', 'Waiting on portal access', at('2027-01-04 17:20'));
    tick_(st, '2027-01-05 10:00', box);
    check('Still inside the review window: no escalation', box.filter(function (m) { return m.level === 'L2'; }).length === 0);
    tick_(st, '2027-01-05 10:20', box);
    check('PTA#1 escalated: nobody acknowledged', sent(box, 'L2', 'PTA#1').length === 1 && get(st, 'PTA#1').l2Reason.indexOf('acknowledge') >= 0);
    check('PTB#1 not escalated yet: it was acknowledged', sent(box, 'L2', 'PTB#1').length === 0);
    check('Resolve deadline is Tue 14:10 (6 office hours)', fmt(get(st, 'PTB#1').resolveDueAt) === '2027-01-05 14:10');
    tick_(st, '2027-01-05 14:00', box);
    check('Ten minutes before it: still with the manager', sent(box, 'L2', 'PTB#1').length === 0);
    tick_(st, '2027-01-05 14:20', box);
    check('PTB#1 escalated: acknowledged but still not done', sent(box, 'L2', 'PTB#1').length === 1 && get(st, 'PTB#1').l2Reason.indexOf('not done') >= 0);
  });

  scenario('T7', 'SLA timing counts office hours only', function (check) {
    var st = sampleState_(), box = [];
    tick_(st, '2027-01-09 09:30', box); // Saturday
    tick_(st, '2027-01-09 18:10', box);
    var c = get(st, 'DOU@2027-01-09');
    check('Saturday 18:00 daily task alerts Saturday 18:10', !!c.l1At);
    check('Review deadline skips Sunday: Mon 11:10 -> ' + fmt(c.ackDueAt), fmt(c.ackDueAt) === '2027-01-11 11:10');
    check('Resolve deadline is 6 office hours: Mon 15:10 -> ' + fmt(c.resolveDueAt), fmt(c.resolveDueAt) === '2027-01-11 15:10');
    var before = box.filter(function (m) { return m.level === 'L2'; }).length;
    tick_(st, '2027-01-10 12:00', box);
    check('Nothing is escalated on Sunday', sent(box, 'L2', 'DOU@2027-01-09').length === 0);
    var holiday = sampleSettings_();
    holiday.holidays = ['2027-01-11'];
    check('A holiday is skipped too', fmt(Engine.addWorkingMinutes(holiday, at('2027-01-09 18:10'), 120)) === '2027-01-12 11:10');
  });

  scenario('T8', 'Running the automation again changes nothing', function (check) {
    var st = sampleState_(), box = [];
    tick_(st, '2027-01-04 10:00', box);
    tick_(st, '2027-01-04 17:10', box);
    var cycles = st.cycles.length, mails = box.length, audit = st.audit.length;
    for (var i = 0; i < 25; i++) tick_(st, '2027-01-04 17:10', box);
    check('25 more runs: cycle count unchanged (' + cycles + ')', st.cycles.length === cycles);
    check('25 more runs: no extra email (' + mails + ')', box.length === mails);
    check('25 more runs: no extra log rows', st.audit.length === audit);
    Engine.complete(st, 'PTA#1', 'OPS-8001', 'Employee B', at('2027-01-04 17:30'));
    var again = Engine.complete(st, 'PTA#1', 'OPS-8002', 'Employee B', at('2027-01-04 17:31'));
    check('Second submission refused, first proof kept', !again.ok && get(st, 'PTA#1').proof === 'OPS-8001');
    check('Exactly one next cycle exists', Engine.cyclesOf(st, 'PTA').length === 2);
  });

  scenario('X1', 'Beyond the brief: failed mail is retried, waivers need reasons, outages recover', function (check) {
    var st = sampleState_();
    Engine.sync(st, at('2027-01-04 10:00'));
    var now = at('2027-01-04 17:10');
    var first = Engine.plan(st, now);
    var second = Engine.plan(st, now); // mail failed, so nothing was marked
    check('An unsent alert is still owed on the next run', first.length === second.length && second.length > 0);
    check('Waiver without a reason refused', !Engine.waive(st, 'PTC#1', 'Ops Manager', 'skip', now).ok);
    check('Waiver with a reason logged and next cycle opened', Engine.waive(st, 'PTC#1', 'Ops Manager', 'Portal retired this month', now).ok && !!get(st, 'PTC#2'));
    Engine.sync(st, at('2027-01-08 10:00'));
    check('After a 4-day outage every missed daily cycle exists', Engine.cyclesOf(st, 'DOU').length === 5);
  });

  return results;
}
