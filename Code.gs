/**
 * Engine: every business rule, with no Google services in it.
 * The sheet adapter and the test suite both call these functions, so what is
 * tested is exactly what runs.
 *
 * Time is "wall clock" milliseconds: 18:00 in the office is stored as 18:00 UTC.
 * This keeps the arithmetic free of time zone surprises.
 */
var Engine = (function () {
  var DAY = 86400000;
  var MIN = 60000;
  var BACKFILL_DAYS = 14; // after an outage, recreate at most this many days

  function parse(text) {
    if (!text) return null;
    var m = /^(\d{4})-(\d\d)-(\d\d)(?:[ T](\d\d):(\d\d))?/.exec(String(text));
    if (!m) throw new Error('Bad date: ' + text + ' (use yyyy-mm-dd or yyyy-mm-dd hh:mm)');
    return Date.UTC(+m[1], +m[2] - 1, +m[3], +(m[4] || 0), +(m[5] || 0));
  }
  function fmt(ms) {
    return ms == null ? '' : new Date(ms).toISOString().slice(0, 16).replace('T', ' ');
  }
  function day(ms) { return Math.floor(ms / DAY) * DAY; }
  function ymd(ms) { return fmt(ms).slice(0, 10); }
  function clockMinutes(hhmm) {
    var p = String(hhmm).split(':');
    return (+p[0]) * 60 + (+p[1] || 0);
  }

  function isWorkingDay(s, ms) {
    var weekday = new Date(ms).getUTCDay(); // 0 = Sunday
    return s.workDays.indexOf(weekday) >= 0 && s.holidays.indexOf(ymd(ms)) < 0;
  }
  function rollToWorkingDay(s, ms) {
    var d = day(ms);
    for (var i = 0; i < 60 && !isWorkingDay(s, d); i++) d += DAY;
    return d;
  }
  /** Adds office minutes: nights, weekly offs and holidays do not count. */
  function addWorkingMinutes(s, from, minutes) {
    var open = clockMinutes(s.workStart), close = clockMinutes(s.workEnd);
    if (close <= open) throw new Error('Work end must be after work start');
    var d = day(from), left = minutes;
    for (var i = 0; i < 400; i++, d += DAY) {
      if (!isWorkingDay(s, d)) continue;
      var start = Math.max(from, d + open * MIN);
      var end = d + close * MIN;
      if (start >= end) continue;
      var available = (end - start) / MIN;
      if (left <= available) return start + left * MIN;
      left -= available;
    }
    throw new Error('No working time found in the next 400 days');
  }

  function findTask(state, id) {
    return state.tasks.filter(function (t) { return t.id === id; })[0];
  }
  function findCycle(state, id) {
    return state.cycles.filter(function (c) { return c.id === id; })[0];
  }
  function cyclesOf(state, taskId) {
    return state.cycles.filter(function (c) { return c.taskId === taskId; });
  }
  function log(state, now, actor, action, cycleId, detail) {
    state.audit.push({ at: fmt(now), actor: actor, action: action, cycleId: cycleId || '', detail: detail || '' });
  }

  function newCycle(state, task, dueDay, id, now) {
    var cycle = {
      id: id, taskId: task.id, taskName: task.name, owner: task.owner, proofType: task.proof,
      dueAt: dueDay + clockMinutes(task.dueTime) * MIN, status: 'OPEN',
      doneAt: null, doneBy: '', proof: '', late: '',
      remindedAt: null, l1At: null, ackDueAt: null, resolveDueAt: null,
      ackAt: null, ackBy: '', ackNote: '', l2At: null, l2Reason: '',
      token: state.newToken ? state.newToken() : 'tok-' + id
    };
    state.cycles.push(cycle);
    log(state, now, 'system', 'CYCLE_OPENED', id, 'due ' + fmt(cycle.dueAt));
    return cycle;
  }

  /**
   * Creates whatever cycles should exist at `now`. Safe to run any number of
   * times: calendar cycles are keyed by date, and interval tasks can hold only
   * one open cycle.
   */
  function sync(state, now) {
    var s = state.settings;
    state.tasks.forEach(function (task) {
      if (!task.active) return;
      var mine = cyclesOf(state, task.id);
      var start = parse(task.start);
      if (task.anchor === 'CALENDAR') {
        // One cycle per scheduled day, even if an earlier one is still open.
        var step = Math.max(1, task.freq) * DAY;
        var first = start;
        var floor = day(now) - BACKFILL_DAYS * DAY;
        if (first < floor) first += Math.ceil((floor - first) / step) * step;
        for (var d = first; d <= day(now); d += step) {
          if (task.freq === 1 && !isWorkingDay(s, d)) continue;
          var due = task.freq === 1 ? d : rollToWorkingDay(s, d);
          var id = task.id + '@' + ymd(due);
          if (!findCycle(state, id)) newCycle(state, task, due, id, now);
        }
        return;
      }
      // COMPLETION anchor: the next clock starts when the last one is closed.
      if (mine.some(function (c) { return c.status === 'OPEN'; })) return;
      var last = mine[mine.length - 1];
      var next = last ? day(last.doneAt) + task.freq * DAY : start;
      newCycle(state, task, rollToWorkingDay(s, next), task.id + '#' + (mine.length + 1), now);
    });
    return state;
  }

  function statusOf(cycle, now) {
    if (cycle.status === 'DONE') return cycle.late === 'YES' ? 'Done late' : 'Done on time';
    if (cycle.status === 'WAIVED') return 'Waived';
    if (now > cycle.dueAt) return 'OVERDUE';
    return day(now) === day(cycle.dueAt) ? 'Due today' : 'Upcoming';
  }

  /** Daily work opens on its day. Longer cycles may be closed up to 2 days early. */
  function opensAt(state, cycle) {
    var task = findTask(state, cycle.taskId);
    var early = task ? Math.min(2, Math.max(0, task.freq - 1)) : 0;
    return day(cycle.dueAt) - early * DAY;
  }

  function checkProof(state, cycle, proof) {
    var task = findTask(state, cycle.taskId);
    var value = String(proof == null ? '' : proof).trim();
    if (cycle.proofType === 'TICKET') {
      value = value.toUpperCase();
      if (!value) return { error: 'Type the Ticket ID.' };
      var pattern = task && task.pattern ? task.pattern : '^[A-Z]{2,6}-\\d{3,}$';
      if (!new RegExp(pattern, 'i').test(value)) {
        return { error: 'That does not look like a Ticket ID (expected like OPS-1042).' };
      }
      var reused = state.cycles.filter(function (c) {
        return c.id !== cycle.id && c.proofType === 'TICKET' && c.proof === value;
      })[0];
      if (reused) return { error: value + ' was already used for ' + reused.taskName + ' (' + reused.id + ').' };
    } else if (value.length < 15) {
      return { error: 'Write what you shared (at least 15 characters).' };
    }
    return { value: value };
  }

  function complete(state, cycleId, proof, actor, now) {
    var cycle = findCycle(state, cycleId);
    if (!cycle) return { ok: false, message: 'That cycle no longer exists.' };
    if (cycle.status !== 'OPEN') return { ok: false, message: 'Already closed. Nothing was recorded twice.' };
    if (now < opensAt(state, cycle)) {
      return { ok: false, message: 'Too early. This opens on ' + ymd(opensAt(state, cycle)) + '.' };
    }
    var checked = checkProof(state, cycle, proof);
    if (checked.error) {
      log(state, now, actor, 'PROOF_REJECTED', cycleId, checked.error);
      return { ok: false, message: checked.error };
    }
    cycle.status = 'DONE';
    cycle.doneAt = now;
    cycle.doneBy = actor;
    cycle.proof = checked.value;
    cycle.late = now > cycle.dueAt ? 'YES' : 'NO';
    log(state, now, actor, 'COMPLETED', cycleId, checked.value);
    sync(state, now); // the next cycle exists before anyone looks again
    return { ok: true, message: cycle.late === 'YES' ? 'Recorded (late). Cycle closed.' : 'Recorded on time. Cycle closed.' };
  }

  function acknowledge(state, cycleId, actor, note, now) {
    var cycle = findCycle(state, cycleId);
    if (!cycle) return { ok: false, message: 'Unknown cycle.' };
    if (!cycle.l1At) return { ok: false, message: 'No alert has been raised for this yet.' };
    if (cycle.ackAt) return { ok: false, message: 'Already acknowledged on ' + fmt(cycle.ackAt) + '.' };
    var text = String(note || '').trim();
    if (text.length < 5) return { ok: false, message: 'Add a short note: what will happen next?' };
    cycle.ackAt = now;
    cycle.ackBy = actor;
    cycle.ackNote = text;
    log(state, now, actor, 'ACKNOWLEDGED', cycleId, text);
    return { ok: true, message: cycle.status === 'OPEN' ? 'Acknowledged. The task is still open.' : 'Acknowledged.' };
  }

  function waive(state, cycleId, actor, reason, now) {
    var cycle = findCycle(state, cycleId);
    if (!cycle || cycle.status !== 'OPEN') return { ok: false, message: 'Only an open cycle can be waived.' };
    var text = String(reason || '').trim();
    if (text.length < 10) return { ok: false, message: 'A waiver needs a real reason (10+ characters).' };
    cycle.status = 'WAIVED';
    cycle.doneAt = now;
    cycle.doneBy = actor;
    cycle.proof = 'WAIVED: ' + text;
    log(state, now, actor, 'WAIVED', cycleId, text);
    sync(state, now);
    return { ok: true, message: 'Waived and logged.' };
  }

  function personByName(state, name) {
    return state.team.filter(function (p) { return p.name === name; })[0];
  }
  function emailsByRole(state, role) {
    return state.team.filter(function (p) { return p.role === role && p.email; })
      .map(function (p) { return p.email; }).join(',');
  }

  /**
   * Which emails are owed right now. One message per recipient and level, so a
   * bad afternoon produces one digest, not ten mails. Nothing is marked here:
   * call markSent only after the mail really left, so a failure is retried.
   */
  function plan(state, now) {
    var s = state.settings;
    var groups = {};
    function add(level, to, cycle) {
      if (!to) return;
      var key = level + '|' + to;
      if (!groups[key]) groups[key] = { level: level, to: to, cycleIds: [] };
      groups[key].cycleIds.push(cycle.id);
    }
    state.cycles.forEach(function (c) {
      if (c.status !== 'OPEN') return;
      var owner = personByName(state, c.owner);
      var remindFrom = c.dueAt - s.reminderMinutes * MIN;
      if (!c.remindedAt && now >= remindFrom && now <= c.dueAt && owner) add('REMINDER', owner.email, c);
      if (!c.l1At && now > c.dueAt) add('L1', emailsByRole(state, 'Manager'), c);
      if (c.l1At && !c.l2At) {
        var noReview = !c.ackAt && now > c.ackDueAt;
        var unresolved = now > c.resolveDueAt;
        if (noReview || unresolved) add('L2', emailsByRole(state, 'Leadership'), c);
      }
    });
    return Object.keys(groups).map(function (k) { return groups[k]; });
  }

  function markSent(state, message, now) {
    var s = state.settings;
    message.cycleIds.forEach(function (id) {
      var c = findCycle(state, id);
      if (message.level === 'REMINDER') c.remindedAt = now;
      if (message.level === 'L1') {
        c.l1At = now;
        c.ackDueAt = addWorkingMinutes(s, now, s.ackMinutes);
        c.resolveDueAt = addWorkingMinutes(s, now, s.resolveMinutes);
      }
      if (message.level === 'L2') {
        c.l2At = now;
        c.l2Reason = !c.ackAt ? 'Manager did not acknowledge in time' : 'Still not done after the resolution window';
      }
      log(state, now, 'system', message.level + '_SENT', id, message.to);
    });
  }

  return {
    parse: parse, fmt: fmt, day: day, ymd: ymd, addWorkingMinutes: addWorkingMinutes,
    isWorkingDay: isWorkingDay, sync: sync, statusOf: statusOf, opensAt: opensAt,
    complete: complete, acknowledge: acknowledge, waive: waive, plan: plan, markSent: markSent,
    findCycle: findCycle, findTask: findTask, cyclesOf: cyclesOf, DAY: DAY, MIN: MIN
  };
})();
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
/**
 * Sheet adapter: reads the tabs into Engine state, calls Engine, writes back.
 * No business rule lives here.
 */
var TZ = 'Asia/Kolkata';

var TAB = {
  start: 'Start Here', manager: 'Manager Desk', tasks: 'Task Master', team: 'Team',
  settings: 'Settings', cycles: 'Cycles', mail: 'Email Log', audit: 'Audit Log', tests: 'Test Results'
};
var DESK_PREFIX = 'My Tasks - ';
var DESK_FIRST_ROW = 5;
var MGR_FIRST_ROW = 13;

var CYCLE_COLS = ['id', 'taskId', 'taskName', 'owner', 'proofType', 'dueAt', 'status', 'doneAt', 'doneBy',
  'proof', 'late', 'remindedAt', 'l1At', 'ackDueAt', 'resolveDueAt', 'ackAt', 'ackBy', 'ackNote',
  'l2At', 'l2Reason', 'token'];
var TIME_COLS = ['dueAt', 'doneAt', 'remindedAt', 'l1At', 'ackDueAt', 'resolveDueAt', 'ackAt', 'l2At'];

/* ---------- menu and setup ---------- */

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Ops Automation')
    .addItem('1. Set up / reset the workbook', 'setupWorkbook')
    .addItem('2. Run automation now', 'runAutomation')
    .addItem('3. Run the test suite', 'runTestSuite')
    .addSeparator()
    .addItem('Demo: make today\'s work overdue and alert', 'demoOverdue')
    .addItem('Demo: jump ahead to leadership escalation', 'demoEscalate')
    .addItem('Demo: back to the real clock', 'demoRealClock')
    .addToUi();
}

function setupWorkbook() {
  withLock_(function () {
    var ss = SpreadsheetApp.getActive();
    ss.setSpreadsheetTimeZone(TZ);
    var me = Session.getEffectiveUser().getEmail();
    var parts = me.split('@');
    var alias = function (tag) { return parts[0] + '+' + tag + '@' + parts[1]; };

    var today = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
    writeTable_(TAB.tasks, ['Task ID', 'Task', 'Assigned To', 'Every N days', 'Due time', 'Proof (TICKET or UPDATE)',
      'Next cycle counts from (COMPLETION or CALENDAR)', 'First due date', 'Ticket pattern (optional)', 'Active'],
      sampleTasks_(today).map(function (t) {
        return [t.id, t.name, t.owner, t.freq, t.dueTime, t.proof, t.anchor, t.start, t.pattern, 'YES'];
      }));
    writeTable_(TAB.team, ['Name', 'Role (Employee / Manager / Leadership)', 'Email'], [
      ['Employee A', 'Employee', alias('employeeA')], ['Employee B', 'Employee', alias('employeeB')],
      ['Employee C', 'Employee', alias('employeeC')], ['Employee D', 'Employee', alias('employeeD')],
      ['Ops Manager', 'Manager', me], ['Leadership', 'Leadership', alias('leadership')]
    ]);
    writeTable_(TAB.settings, ['Setting', 'Value', 'Meaning'], [
      ['Working days', 'Mon,Tue,Wed,Thu,Fri,Sat', 'Days that count'],
      ['Work start', '09:30', 'Office opens (IST)'],
      ['Work end', '18:30', 'Office closes (IST)'],
      ['Holidays', '2027-01-26', 'Comma separated yyyy-mm-dd'],
      ['Reminder minutes', '120', 'Employee reminder this long before the deadline'],
      ['Review minutes', '120', 'Office minutes the manager has to acknowledge'],
      ['Resolve minutes', '360', 'Office minutes before an open item goes to leadership'],
      ['Send real emails', 'YES', 'NO = only write to the Email Log'],
      ['Web app URL', '', 'Paste the deployed /exec URL for one-click acknowledgement'],
      ['Demo clock', '', 'Leave blank for real time. yyyy-mm-dd hh:mm to simulate']
    ]);
    writeTable_(TAB.cycles, CYCLE_COLS, []);
    writeTable_(TAB.mail, ['Sent at', 'Level', 'To', 'Subject', 'Cycles', 'Result'], []);
    writeTable_(TAB.audit, ['At', 'Actor', 'Action', 'Cycle', 'Detail'], []);
    buildStartTab_();

    var state = loadState_();
    Engine.sync(state, now_());
    saveState_(state);
    render_(state);
    installTriggers_();
    orderTabs_(state);
  });
  SpreadsheetApp.getActive().toast('Workbook ready. Automation runs every 10 minutes.');
}

function installTriggers_() {
  ScriptApp.getProjectTriggers().forEach(function (t) { ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('runAutomation').timeBased().everyMinutes(10).create();
  ScriptApp.newTrigger('handleEdit').forSpreadsheet(SpreadsheetApp.getActive()).onEdit().create();
}

function buildStartTab_() {
  var rows = [
    ['Recurring Task, Pending Report and Escalation System'],
    [''],
    ['EMPLOYEE: open your "My Tasks" tab. Ticket task: type the Ticket ID in the yellow cell. Done.'],
    ['DAILY UPDATE: type the update once, click the WhatsApp link to post that same text, then tick "Posted".'],
    ['MANAGER: open "Manager Desk". Write what happens next, then tick Acknowledge. Acknowledging does not close a task.'],
    ['LEADERSHIP: you are mailed only if a manager stays silent or an item stays open past the resolution window.'],
    [''],
    ['TO TEST (menu "Ops Automation"):'],
    ['  Run the test suite  ->  results appear in "Test Results". It uses a throwaway copy, never your data.'],
    ['  Demo: make today\'s work overdue  ->  real alert mail to the manager address in "Team".'],
    ['  Demo: jump ahead to escalation  ->  real mail to the leadership address.'],
    ['  Put your own address in "Team" to receive the mails yourself.'],
    [''],
    ['Times are IST. Cycles, Email Log and Audit Log are written by the system: do not type in them.']
  ];
  var sh = sheet_(TAB.start);
  sh.clear();
  sh.getRange(1, 1, rows.length, 1).setValues(rows).setWrap(true);
  sh.setColumnWidth(1, 820);
  sh.getRange('A1').setFontSize(16).setFontWeight('bold').setFontColor('#0b3d91');
}

function orderTabs_(state) {
  var ss = SpreadsheetApp.getActive();
  var order = [TAB.start].concat(deskNames_(state), [TAB.manager, TAB.tasks, TAB.team, TAB.settings,
    TAB.cycles, TAB.mail, TAB.audit, TAB.tests]);
  sheet_(TAB.tests);
  order.forEach(function (name, i) {
    var sh = ss.getSheetByName(name);
    if (!sh) return;
    ss.setActiveSheet(sh);
    ss.moveActiveSheet(i + 1);
  });
  // Headers alone autosize too narrow for what the logs will hold.
  var widths = {};
  widths[TAB.mail] = widths['Demo Run Evidence'] = [130, 80, 320, 460, 260, 100];
  widths[TAB.audit] = [130, 220, 160, 140, 420];
  widths[TAB.cycles] = [110, 70, 170, 100, 80, 120, 70, 120, 160, 260, 50, 120, 120, 120, 120, 120, 160, 260, 120, 260, 120];
  Object.keys(widths).forEach(function (name) {
    var sheet = ss.getSheetByName(name);
    if (sheet) widths[name].forEach(function (w, i) { sheet.setColumnWidth(i + 1, w); });
  });
  var blank = ss.getSheetByName('Sheet1');
  if (blank && blank.getLastRow() === 0) ss.deleteSheet(blank);
  ss.setActiveSheet(ss.getSheetByName(TAB.start));
}

/* ---------- the automation ---------- */

function runAutomation() {
  withLock_(function () {
    var state = loadState_();
    var now = now_();
    Engine.sync(state, now);
    var mailRows = [];
    Engine.plan(state, now).forEach(function (message) {
      var mail = compose_(state, message);
      try {
        if (state.sendMail) {
          MailApp.sendEmail({ to: message.to, subject: mail.subject, htmlBody: mail.html, body: mail.text });
        }
        Engine.markSent(state, message, now);
        mailRows.push([Engine.fmt(now), message.level, message.to, mail.subject, message.cycleIds.join(', '),
          state.sendMail ? 'SENT' : 'LOG ONLY']);
      } catch (e) {
        // Not marked as sent, so the next run tries again.
        mailRows.push([Engine.fmt(now), message.level, message.to, mail.subject, message.cycleIds.join(', '),
          'FAILED: ' + e.message]);
      }
    });
    appendRows_(TAB.mail, mailRows);
    saveState_(state);
    render_(state);
  });
}

function compose_(state, message) {
  var cycles = message.cycleIds.map(function (id) { return Engine.findCycle(state, id); });
  var titles = {
    REMINDER: 'Due soon: ' + cycles.length + ' task(s)',
    L1: 'PENDING: ' + cycles.map(function (c) { return c.owner + ' - ' + c.taskName; }).join('; '),
    L2: 'ESCALATION: ' + cycles.length + ' unresolved task(s)'
  };
  var intro = {
    REMINDER: 'These are due today. Open your My Tasks tab and record them.',
    L1: 'These were not completed by the deadline. Please acknowledge with your next step.',
    L2: 'These are still unresolved after the manager window.'
  };
  var sheetUrl = SpreadsheetApp.getActive().getUrl();
  var rows = '', text = intro[message.level] + '\n\n';
  cycles.forEach(function (c) {
    var extra = message.level === 'L2'
      ? (!c.ackAt ? 'Manager has not acknowledged' : 'Manager said: ' + c.ackNote) : '';
    var link = '';
    if (message.level === 'L1' && state.webUrl) {
      link = '<a href="' + state.webUrl + '?c=' + encodeURIComponent(c.id) + '&t=' + encodeURIComponent(c.token) +
        '">Acknowledge</a>';
    }
    rows += '<tr><td>' + esc_(c.owner) + '</td><td>' + esc_(c.taskName) + '</td><td>' + Engine.fmt(c.dueAt) +
      '</td><td>' + esc_(extra) + '</td><td>' + link + '</td></tr>';
    text += c.owner + ' | ' + c.taskName + ' | due ' + Engine.fmt(c.dueAt) + (extra ? ' | ' + extra : '') + '\n';
  });
  text += '\n' + sheetUrl;
  var html = '<p>' + intro[message.level] + '</p>' +
    '<table border="1" cellpadding="6" style="border-collapse:collapse;font-family:Arial;font-size:13px">' +
    '<tr style="background:#0b3d91;color:#fff"><th>Who</th><th>Task</th><th>Due (IST)</th><th>Note</th><th></th></tr>' +
    rows + '</table><p><a href="' + sheetUrl + '">Open the sheet</a></p>';
  return { subject: titles[message.level], html: html, text: text };
}

/* ---------- edits: the one place people type ---------- */

function handleEdit(e) {
  var range = e.range, sh = range.getSheet(), name = sh.getName();
  var row = range.getRow(), col = range.getColumn();
  var isDesk = name.indexOf(DESK_PREFIX) === 0 && row >= DESK_FIRST_ROW && (col === 5 || col === 6);
  var isManager = name === TAB.manager && row >= MGR_FIRST_ROW && (col === 7 || col === 9);
  if (!isDesk && !isManager) return;

  withLock_(function () {
    var state = loadState_();
    var now = now_();
    var editor = e.user && e.user.getEmail ? e.user.getEmail() : '';
    var values = sh.getRange(row, 1, range.getNumRows(), 10).getValues();

    values.forEach(function (v, i) {
      var result = null;
      if (isDesk) {
        var id = v[7], cycle = id && Engine.findCycle(state, id);
        if (!cycle) return;
        var actor = name.slice(DESK_PREFIX.length) + (editor ? ' <' + editor + '>' : '');
        var proof = String(v[4]).trim();
        var posted = v[5] === true;
        if (cycle.proofType === 'TICKET' && proof) result = Engine.complete(state, id, proof, actor, now);
        else if (cycle.proofType === 'UPDATE' && proof && posted) result = Engine.complete(state, id, proof, actor, now);
        else if (cycle.proofType === 'UPDATE' && proof) {
          var link = 'https://wa.me/?text=' + encodeURIComponent('Daily Operations Update ' + Engine.ymd(cycle.dueAt) + ': ' + proof);
          sh.getRange(row + i, 7).setFormula('=HYPERLINK("' + link.slice(0, 1900) + '","Post to WhatsApp, then tick Posted")');
          return;
        } else if (posted) result = { ok: false, message: 'Type the update first.' };
        if (result && !result.ok) {
          sh.getRange(row + i, 7).setValue(result.message);
          if (cycle.proofType === 'UPDATE') sh.getRange(row + i, 6).setValue(false);
          return;
        }
      } else {
        var cycleId = v[9];
        if (!cycleId) return;
        var who = editor || 'Manager';
        if (col === 9 && String(v[8]).trim()) result = Engine.waive(state, cycleId, who, v[8], now);
        else if (col === 7 && v[6] === true) result = Engine.acknowledge(state, cycleId, who, v[7], now);
        if (result && !result.ok) {
          sh.getRange(row + i, 11).setValue(result.message);
          sh.getRange(row + i, 7).setValue(false);
          return;
        }
      }
      if (result && result.ok) SpreadsheetApp.getActive().toast(result.message);
    });

    saveState_(state);
    render_(state);
  });
}

/* ---------- views ---------- */

function deskNames_(state) {
  return state.team.filter(function (p) { return p.role === 'Employee'; })
    .map(function (p) { return DESK_PREFIX + p.name; });
}

function render_(state) {
  var now = now_();
  state.team.filter(function (p) { return p.role === 'Employee'; }).forEach(function (p) {
    renderDesk_(state, p.name, now);
  });
  renderManager_(state, now);
}

function renderDesk_(state, person, now) {
  var sh = sheet_(DESK_PREFIX + person);
  // Keep half-typed updates so a background run never erases someone's words.
  var drafts = {};
  if (sh.getLastRow() >= DESK_FIRST_ROW) {
    sh.getRange(DESK_FIRST_ROW, 1, sh.getLastRow() - DESK_FIRST_ROW + 1, 8).getValues().forEach(function (v, i) {
      var f = sh.getRange(DESK_FIRST_ROW + i, 7).getFormula();
      if (v[7]) drafts[v[7]] = { proof: v[4], next: f || v[6] };
    });
  }
  sh.getRange(1, 1, Math.max(sh.getMaxRows(), 50), 8).clear().clearDataValidations();

  var mine = state.cycles.filter(function (c) { return c.owner === person; });
  var open = mine.filter(function (c) { return c.status === 'OPEN'; })
    .sort(function (a, b) { return a.dueAt - b.dueAt; });
  var done = mine.filter(function (c) { return c.status !== 'OPEN'; }).slice(-5).reverse();

  sh.getRange('A1').setValue(person + ': what needs you').setFontSize(16).setFontWeight('bold');
  var late = open.filter(function (c) { return Engine.statusOf(c, now) === 'OVERDUE'; }).length;
  sh.getRange('A2').setValue(late ? late + ' OVERDUE. Do these first.' : 'Nothing overdue.')
    .setFontColor(late ? '#b00020' : '#1b7f3b').setFontWeight('bold');
  sh.getRange(4, 1, 1, 8).setValues([['Task', 'Due (IST)', 'Status', 'Proof needed',
    'Ticket ID / your update', 'Posted', 'Next step', 'Ref']]).setBackground('#0b3d91').setFontColor('#ffffff').setFontWeight('bold');

  var row = DESK_FIRST_ROW;
  open.forEach(function (c) {
    var status = Engine.statusOf(c, now);
    var daily = c.proofType === 'UPDATE';
    var draft = drafts[c.id] || { proof: '', next: '' };
    sh.getRange(row, 1, 1, 4).setValues([[c.taskName, Engine.fmt(c.dueAt), status,
      daily ? 'The update you post in the group' : 'Portal Ticket ID']]);
    sh.getRange(row, 8).setValue(c.id);
    var canDo = now >= Engine.opensAt(state, c);
    if (canDo) {
      sh.getRange(row, 5).setBackground('#fff3b0').setNumberFormat('@').setValue(draft.proof);
      if (daily) sh.getRange(row, 6).insertCheckboxes();
    }
    var next = canDo ? (draft.next || (daily ? 'Type the update in the yellow cell' : 'Type the Ticket ID in the yellow cell'))
      : 'Opens ' + Engine.ymd(Engine.opensAt(state, c));
    if (String(next).charAt(0) === '=') sh.getRange(row, 7).setFormula(next);
    else sh.getRange(row, 7).setValue(next);
    if (status === 'OVERDUE') sh.getRange(row, 1, 1, 4).setBackground('#fde0e0');
    else if (status === 'Due today') sh.getRange(row, 1, 1, 4).setBackground('#fff8e1');
    row++;
  });

  if (done.length) {
    row += 2;
    sh.getRange(row, 1).setValue('Recently closed').setFontWeight('bold');
    done.forEach(function (c) {
      row++;
      sh.getRange(row, 1, 1, 4).setValues([[c.taskName, Engine.fmt(c.doneAt), Engine.statusOf(c, now), c.proof]])
        .setFontColor('#666666');
    });
  }
  [220, 130, 100, 200, 300, 60, 290, 110].forEach(function (w, i) { sh.setColumnWidth(i + 1, w); });
  sh.getRange(DESK_FIRST_ROW, 4, 40, 2).setWrap(true);
  sh.setFrozenRows(4);
}

function renderManager_(state, now) {
  var sh = sheet_(TAB.manager);
  // Keep a note the manager is still typing.
  var notes = {};
  if (sh.getLastRow() >= MGR_FIRST_ROW) {
    sh.getRange(MGR_FIRST_ROW, 1, sh.getLastRow() - MGR_FIRST_ROW + 1, 10).getValues()
      .forEach(function (v) { if (v[9]) notes[v[9]] = v[7]; });
  }
  sh.getRange(1, 1, Math.max(sh.getMaxRows(), 100), 11).clear().clearDataValidations();
  sh.getRange('A1').setValue('Manager Desk').setFontSize(16).setFontWeight('bold');
  sh.getRange('A2').setValue('Last automation run: ' + Engine.fmt(now) + ' IST' + (state.demo ? '  (DEMO CLOCK)' : ''));

  var people = state.team.filter(function (p) { return p.role === 'Employee'; });
  var summary = [['Person', 'Overdue', 'Due today', 'Escalated open', 'Closed', 'On time %']];
  people.forEach(function (p) {
    var mine = state.cycles.filter(function (c) { return c.owner === p.name; });
    var open = mine.filter(function (c) { return c.status === 'OPEN'; });
    var done = mine.filter(function (c) { return c.status === 'DONE'; });
    var count = function (s) { return open.filter(function (c) { return Engine.statusOf(c, now) === s; }).length; };
    var onTime = done.filter(function (c) { return c.late === 'NO'; }).length;
    summary.push([p.name, count('OVERDUE'), count('Due today'),
      open.filter(function (c) { return c.l2At; }).length, done.length,
      done.length ? Math.round(100 * onTime / done.length) + '%' : '-']);
  });
  sh.getRange(4, 1, summary.length, 6).setValues(summary);
  sh.getRange(4, 1, 1, 6).setBackground('#0b3d91').setFontColor('#ffffff').setFontWeight('bold');

  sh.getRange(MGR_FIRST_ROW - 2, 1).setValue('Needs your attention (type a note, then tick Acknowledge)').setFontWeight('bold');
  sh.getRange(MGR_FIRST_ROW - 1, 1, 1, 11).setValues([['Person', 'Task', 'Due (IST)', 'Task state', 'Alert sent',
    'Escalation', 'Acknowledge', 'Your note / next step', 'Waive (type reason)', 'Ref', 'Message']])
    .setBackground('#0b3d91').setFontColor('#ffffff').setFontWeight('bold');

  var items = state.cycles.filter(function (c) {
    // Stays listed until reviewed, even after the employee finishes late.
    return (c.status === 'OPEN' && now > c.dueAt) || (c.l1At && !c.ackAt && c.status === 'DONE');
  }).sort(function (a, b) { return a.dueAt - b.dueAt; });

  items.forEach(function (c, i) {
    var row = MGR_FIRST_ROW + i;
    sh.getRange(row, 1, 1, 6).setValues([[c.owner, c.taskName, Engine.fmt(c.dueAt), Engine.statusOf(c, now),
      c.l1At ? Engine.fmt(c.l1At) : 'next run', c.l2At ? c.l2Reason : (c.ackDueAt && !c.ackAt ? 'review by ' + Engine.fmt(c.ackDueAt) : '-')]]);
    if (c.l1At && !c.ackAt) {
      sh.getRange(row, 7).insertCheckboxes();
      sh.getRange(row, 8).setBackground('#fff3b0').setValue(safe_(notes[c.id] || ''));
    } else if (c.ackAt) {
      sh.getRange(row, 7).setValue('Yes, ' + Engine.fmt(c.ackAt));
      sh.getRange(row, 8).setValue(c.ackNote);
    }
    if (c.status === 'OPEN') sh.getRange(row, 9).setBackground('#eeeeee');
    sh.getRange(row, 10).setValue(c.id);
  });
  if (!items.length) sh.getRange(MGR_FIRST_ROW, 1).setValue('Nothing pending.').setFontColor('#1b7f3b');
  [140, 200, 130, 100, 130, 250, 110, 300, 200, 110, 260].forEach(function (w, i) { sh.setColumnWidth(i + 1, w); });
}

/* ---------- storage ---------- */

function loadState_() {
  var config = {};
  readRows_(TAB.settings).forEach(function (r) { config[r[0]] = String(r[1]).trim(); });
  var dayNames = ['sun', 'mon', 'tue', 'wed', 'thu', 'fri', 'sat'];
  var workDays = String(config['Working days']).toLowerCase().split(',')
    .map(function (d) { return dayNames.indexOf(d.trim().slice(0, 3)); })
    .filter(function (d) { return d >= 0; });
  if (!workDays.length) throw new Error('Settings: "Working days" is empty');

  var state = {
    settings: {
      workDays: workDays,
      workStart: config['Work start'], workEnd: config['Work end'],
      holidays: String(config['Holidays'] || '').split(',').map(function (h) { return h.trim(); }),
      reminderMinutes: Number(config['Reminder minutes']),
      ackMinutes: Number(config['Review minutes']),
      resolveMinutes: Number(config['Resolve minutes'])
    },
    sendMail: config['Send real emails'] === 'YES',
    webUrl: config['Web app URL'],
    demo: !!config['Demo clock'],
    tasks: readRows_(TAB.tasks).filter(function (r) { return r[0]; }).map(function (r) {
      return { id: String(r[0]), name: r[1], owner: r[2], freq: Number(r[3]), dueTime: String(r[4]),
        proof: String(r[5]).toUpperCase(), anchor: String(r[6]).toUpperCase(), start: String(r[7]),
        pattern: String(r[8]), active: String(r[9]).toUpperCase() === 'YES' };
    }),
    team: readRows_(TAB.team).filter(function (r) { return r[0]; }).map(function (r) {
      return { name: r[0], role: r[1], email: String(r[2]).trim() };
    }),
    cycles: readRows_(TAB.cycles).filter(function (r) { return r[0]; }).map(function (r) {
      var c = {};
      CYCLE_COLS.forEach(function (key, i) {
        c[key] = TIME_COLS.indexOf(key) >= 0 ? Engine.parse(r[i]) : String(r[i]);
      });
      return c;
    }),
    audit: [],
    newToken: function () { return Utilities.getUuid(); }
  };
  state.tasks.forEach(function (t) {
    if (!(t.freq >= 1) || !/^\d{1,2}:\d\d$/.test(t.dueTime)) {
      throw new Error('Task Master: check frequency and due time of ' + t.id);
    }
  });
  return state;
}

function saveState_(state) {
  var rows = state.cycles.map(function (c) {
    return CYCLE_COLS.map(function (key) {
      var v = TIME_COLS.indexOf(key) >= 0 ? Engine.fmt(c[key]) : c[key];
      return safe_(v);
    });
  });
  if (rows.length) {
    sheet_(TAB.cycles).getRange(2, 1, rows.length, CYCLE_COLS.length).setNumberFormat('@').setValues(rows);
  }
  appendRows_(TAB.audit, state.audit.map(function (a) {
    return [a.at, a.actor, a.action, a.cycleId, a.detail];
  }));
  state.audit = [];
}

/** Text typed by people must never become a live formula. */
function safe_(v) {
  return typeof v === 'string' && /^[=+\-@]/.test(v) ? '\'' + v : v;
}
function esc_(s) {
  return String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}
function sheet_(name) {
  var ss = SpreadsheetApp.getActive();
  return ss.getSheetByName(name) || ss.insertSheet(name);
}
function readRows_(name) {
  var sh = sheet_(name);
  if (sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).getDisplayValues();
}
function writeTable_(name, header, rows) {
  var sh = sheet_(name);
  sh.clear();
  sh.getRange(1, 1, Math.max(sh.getMaxRows(), 1), header.length).setNumberFormat('@');
  sh.getRange(1, 1, 1, header.length).setValues([header]).setBackground('#0b3d91').setFontColor('#ffffff').setFontWeight('bold');
  if (rows.length) sh.getRange(2, 1, rows.length, header.length).setValues(rows);
  sh.setFrozenRows(1);
  sh.autoResizeColumns(1, header.length);
}
function appendRows_(name, rows) {
  if (!rows.length) return;
  var sh = sheet_(name);
  sh.getRange(sh.getLastRow() + 1, 1, rows.length, rows[0].length).setNumberFormat('@')
    .setValues(rows.map(function (r) { return r.map(safe_); }));
}
function withLock_(fn) {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    fn();
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
}

/* ---------- clock and demo ---------- */

function now_() {
  var demo = '';
  readRows_(TAB.settings).forEach(function (r) { if (r[0] === 'Demo clock') demo = String(r[1]).trim(); });
  return Engine.parse(demo || Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm'));
}
function setClock_(value) {
  var sh = sheet_(TAB.settings);
  readRows_(TAB.settings).forEach(function (r, i) {
    if (r[0] === 'Demo clock') sh.getRange(i + 2, 2).setNumberFormat('@').setValue(value);
  });
}
function demoOverdue() {
  var state = loadState_(), now = now_();
  Engine.sync(state, now);
  var open = state.cycles.filter(function (c) { return c.status === 'OPEN'; });
  if (!open.length) return SpreadsheetApp.getActive().toast('Nothing open.');
  var soonest = open.sort(function (a, b) { return a.dueAt - b.dueAt; })[0];
  setClock_(Engine.fmt(Math.max(soonest.dueAt + 70 * Engine.MIN, now)));
  runAutomation();
}
function demoEscalate() {
  var state = loadState_();
  var waiting = state.cycles.filter(function (c) { return c.status === 'OPEN' && c.l1At && !c.l2At; });
  if (!waiting.length) return SpreadsheetApp.getActive().toast('Run the overdue demo first.');
  var latest = Math.max.apply(null, waiting.map(function (c) { return c.ackDueAt; }));
  setClock_(Engine.fmt(latest + 5 * Engine.MIN));
  runAutomation();
}
function demoRealClock() {
  setClock_('');
  runAutomation();
}

/* ---------- tests and web acknowledgement ---------- */

function runTestSuite() {
  var results = runScenarios();
  var rows = [];
  results.forEach(function (r) {
    r.evidence.forEach(function (line, i) {
      rows.push([i ? '' : r.id, i ? '' : r.title, i ? '' : (r.pass ? 'PASS' : 'FAIL'), line]);
    });
  });
  writeTable_(TAB.tests, ['Test', 'What it proves', 'Result', 'Evidence (from the live engine)'], rows);
  var sh = sheet_(TAB.tests);
  sh.setColumnWidth(2, 380);
  sh.setColumnWidth(4, 620);
  rows.forEach(function (r, i) {
    if (r[2]) sh.getRange(i + 2, 3).setBackground(r[2] === 'PASS' ? '#c8f0d0' : '#fde0e0').setFontWeight('bold');
  });
  var passed = results.filter(function (r) { return r.pass; }).length;
  SpreadsheetApp.getActive().toast(passed + ' of ' + results.length + ' scenarios passed.');
}

/**
 * The mail link only SHOWS a page. Recording needs a button press, so mail
 * scanners that open every link cannot acknowledge on the manager's behalf.
 */
function doGet(e) {
  var id = (e.parameter.c || ''), token = (e.parameter.t || '');
  var cycle = Engine.findCycle(loadState_(), id);
  if (!cycle || cycle.token !== token) return HtmlService.createHtmlOutput('<p>This link is not valid.</p>');
  var data = JSON.stringify([id, token]).replace(/</g, '\\u003c');
  return HtmlService.createHtmlOutput(
    '<div style="font-family:Arial;max-width:460px;margin:24px auto">' +
    '<h3>' + esc_(cycle.owner) + ' - ' + esc_(cycle.taskName) + '</h3><p>Due ' + Engine.fmt(cycle.dueAt) + ' IST</p>' +
    '<textarea id="n" rows="4" style="width:100%" placeholder="What happens next?"></textarea>' +
    '<p><button onclick="send()">Acknowledge</button></p><p id="r"></p></div>' +
    '<script>var d=' + data + ';function send(){google.script.run.withSuccessHandler(function(m){' +
    'document.getElementById("r").textContent=m;}).ackFromWeb(d[0],d[1],document.getElementById("n").value);}</script>'
  ).addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function ackFromWeb(id, token, note) {
  var message = 'This link is not valid.';
  withLock_(function () {
    var state = loadState_();
    var cycle = Engine.findCycle(state, id);
    if (!cycle || cycle.token !== token) return;
    var result = Engine.acknowledge(state, id, 'Manager (email link)', note, now_());
    message = result.message;
    saveState_(state);
    render_(state);
  });
  return message;
}
