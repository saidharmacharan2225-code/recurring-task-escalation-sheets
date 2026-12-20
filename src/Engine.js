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
