# Recurring Task Tracking, Pending Reports and Escalation

A Google Sheets + Apps Script system for recurring operational work: task becomes due, employee records it once, manager is alerted the same day, leadership hears about it only if it stays stuck.

## Try it in three minutes

Use the **Ops Automation** menu in the sheet.

1. **Run the test suite.** The 8 test cases from the brief (plus one extra) run on a throwaway copy and write evidence to `Test Results`.
2. Put your own email against *Ops Manager* and *Leadership* in the `Team` tab.
3. **Demo: make today's work overdue and alert.** You get the manager mail.
4. In `Manager Desk`, write a note on one item and tick **Acknowledge**.
5. **Demo: jump ahead to leadership escalation.**
6. **Demo: back to the real clock.** Use *Set up / reset* for a clean slate.

## How people use it

| Who | Where | What they do |
|---|---|---|
| Employee, ticket task | own `My Tasks` tab | type the Ticket ID. That is the whole job |
| Employee, daily task | own `My Tasks` tab | type the update, click the WhatsApp link, tick `Posted` |
| Manager | `Manager Desk` or the link in the mail | write the next step, acknowledge |
| Leadership | inbox | nothing, unless something is stuck |

## The daily task, which has no Ticket ID

The employee writes the update **once**, in the sheet. The sheet builds a WhatsApp link with that exact text, so posting it to the group needs no retyping. Ticking `Posted` closes the day and stores the text, name and time.

**Honest limit:** a normal WhatsApp group gives no official way to read its messages, so the system cannot prove the message arrived. It keeps the text so the manager can compare it with the group. If proof must be automatic, the next step is to collect updates in Google Chat or a form, or to use the WhatsApp Business Platform for a one-to-one bot (it does not sit in ordinary groups).

## SLA and escalation, and why

Office hours are Mon-Sat, 09:30-18:30 IST. Nights, Sundays and holidays do not count.

| Moment | Action | Reason |
|---|---|---|
| 2 h before deadline | one reminder to the employee | cheapest way to prevent an alert |
| Deadline passes (next run, at most 10 min) | manager mail, **same day** | the brief's requirement, while it can still be fixed |
| +2 office hours, no acknowledgement | leadership | silence is the failure worth escalating fast |
| +6 office hours, still not done | leadership, even if acknowledged | an acknowledgement must not park a task for ever |

Example: a 17:00 task missed on Monday mails the manager about 17:10, needs acknowledgement by Tuesday 10:10, and must be closed by Tuesday 14:10. All numbers are cells in `Settings`.

**No repeated mail:** one reminder, one manager alert and one escalation per cycle, ever. Items due together are sent as one digest. A mail that fails to send is not marked as sent, so it is retried.

## Cycle logic

* **Portal tasks (7/15/30 days):** next due = completion date + N days, moved off non-working days. Late work does not create a pile of back-to-back deadlines.
* **Daily task:** one cycle per working day, even if yesterday's is still open, so a missed day stays visible.
* A task can instead be set to fixed calendar dates in `Task Master`.
* A manager can waive a cycle only with a written reason.

## No duplicates

Daily cycles are keyed by date, interval tasks can hold one open cycle, a closed cycle cannot be completed again, one Ticket ID cannot close two tasks, and every write is behind a script lock.

## Tabs

`Start Here`, `My Tasks - <name>`, `Manager Desk`, `Task Master`, `Team`, `Settings`, `Cycles` (the ledger), `Email Log`, `Audit Log`, `Test Results`.

## Code

* `src/Engine.js` - all rules, no Google calls
* `src/Tests.js` - the scenarios
* `src/Sheet.js` - tabs, edits, mail, triggers, demo, web acknowledgement
* `Code.gs` - the three joined, as pasted into Apps Script
* `test/` - runs the engine and the sheet code in a browser (`python -m http.server`, then open `/test/`)

## Before real use

* Protect each `My Tasks` tab to its owner and hide the system tabs. With shared edit access, the recorded "who" is the tab's owner; Google hides editor emails outside a company domain.
* The web acknowledgement link needs the script deployed as a web app and its URL pasted into `Settings`. Without it, acknowledge in `Manager Desk`.
* Gmail limits how many mails a script may send per day; digests keep this small.

Built with AI assistance, which the brief allows.
