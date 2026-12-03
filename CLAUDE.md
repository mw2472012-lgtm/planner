# Martin's Planner system: read this first

Martin (Basildon, Essex; cabinet maker) is not a coder. Answer first, keep it short, give one best pick, do the work yourself rather than handing him steps, and never ask him to copy, paste or configure anything you can do. He uses this from his Android phone (Wispr Flow for dictation) and a Windows laptop.

Before changing anything, read the **Sorting rules** tab in both sheets and check your change against every line. He has had to re-explain features in the past because a session didn't do this.

## The parts

| Part | What it is | Where |
|---|---|---|
| **Personal** and **WORK** Google Sheets | The real lists. Everything else reads or writes these. | Personal `1_V6vrgl6jfVMnTlC40_zy7Sn7__FdjIFXh8avcVB3_A`, WORK `1ueRmxGq1M2oQX3TkOfiEPdLRHQ-Yw9h5eAbsH-C5tOc` |
| **Sorting rules** tab (each sheet) | His written rules: pages, areas, a dated change log. The nightly filing job sorts by it. Add a log row for every behaviour change. | in each sheet |
| **Sheet script** | Bound to each sheet (Extensions > Apps Script > Code.gs; leave the `Details` file alone). Sorting on edit, Done handling, notes pop-up, 10am email, reminders. | `apps-script/sheets/Code.gs` |
| **Planner script** | Standalone Apps Script web app ("Planner app", Drive id `1imfL8rjtqZ1x6Dd1hAk7ZYe-2zMKj_uDETd7tY_G7plR-6OiRqp3PLl2`). The phone apps talk to the sheets through it. Also runs `endOfDay` (~12:30am), `clearDoneRows` (Sunday ~9pm) and `autoUpdate` (every 10 min). | `apps-script/Code.gs` |
| **Planner app** | Phone/desktop web app (PWA), GitHub Pages, live on merge to `main`. Scope is `./index.html` only, so Voice notes can be its own app. | `index.html`, https://mw2472012-lgtm.github.io/planner/index.html |
| **Voice notes app** | Separate home-screen app: big text box for Wispr Flow, saves to a hidden **Voice inbox** tab in Personal (Note, Recorded, ID). | `voice/`, https://mw2472012-lgtm.github.io/planner/voice/ |
| **Notes inbox** | Claude Doc he can also dictate into. | https://claude.ai/artifact/LFvfVm7p4KC3E4EMJatzd3 |

**No hand copying any more:** both Google scripts pull new code from `main` by themselves within 10 minutes (`autoUpdate`). Always keep `function autoUpdate(` in `apps-script/Code.gs` and `function onEdit(` in `apps-script/sheets/Code.gs`, or updates stop. Run `node --check` on a `.js` copy of any `.gs` file you change.

## Nightly jobs (scheduled tasks on his account)

1. **7:47pm "Voice notes → Notes inbox (7:47pm) v2"**: copies Voice inbox rows into the Notes inbox, then deletes them.
2. **7:59pm "File evening notes (Personal & WORK) - 7:59pm"**: files Notes inbox notes into the right sheet/tab/area using Sorting rules (inserted at the top, marked New), clears the inbox, then passes any to-do items that are really app changes to the builder.
3. **"Planner: build app changes from my to-do list"**: builds those requests on a `claude/todo-…` branch, opens a PR and merges it itself. It also has its own 8:23pm schedule, which normally says "Nothing new" (that's fine). On 3 Dec 2026 it built both requests by 8:02pm.

So **app requests he writes on his lists get built automatically**. Before building one by hand, check the PRs (`gh api 'repos/mw2472012-lgtm/planner/pulls?state=all&per_page=30'`): it may already be done.

## His rules (current, 3 Dec 2026)

- **Priority order:** High, New, Medium, blank, Low. Only High sits at the very top. New items go under High (in the app, in the sheets, and after the 8pm filing once PR #11's `eveningSort_` is merged; otherwise at the 12:30am tidy).
- **Done/Bought:** ticking it (in the app or the sheet) strikes the row through and leaves it in place for the day. Overnight it moves to the bottom of its own priority group. Done rows are deleted every Sunday night. "Put it back" unticks it. To film's Captured? keeps the row.
- **Each task page:** wording, Priority, Area, extra To film fields (Type, Use for, File name), 📅 Remind me on (date + optional time), 🔁 Repeat (Once / Every 1, 3 or 6 hrs), ✏️ Last changed, a 📝 **Add notes** button pinned at the bottom (saved as the cell note on the 📝 column, blue when present), and Move to (other tab or the other sheet).
- **Reminders:** emailed to his Hotmail by the sheet script. A repeat only runs on that day, from 9am if no time is set, and stops when the task is done. Date-only reminders go in the 10am email.
- **10am email:** High to-dos (not done ones) plus top things to film. No emails on Saturday or Sunday.
- **List bottom button:** "＋ Add new task". There's an ↶ Undo under every text box.
- **Voice notes:** no autosave. A note saves only when he taps **Save note**. Undo on an empty box brings back the last saved note. Notes are filed at 8pm.

## Gotchas learned the hard way

- After an app update, his phone keeps running the old copy until he swipes the app away and reopens it (sometimes twice). Tell him that before assuming a change failed.
- Phone shows "install Chrome": an Android/Chrome problem, not the code. Update Chrome, check it's enabled, or uninstall and reinstall the two apps from Chrome (⋮ → Install app).
- A cloud session can't click on his phone or laptop. For on-device jobs, he should start a chat from the Claude desktop app on his laptop.
- A merge from an interactive cloud session can be blocked. Then give him one PR link and say **scroll down → Merge pull request → Confirm merge**. Check `mergeable_state` is `clean` first, so the button is really there.
- `main` moves under you (the builder merges on its own): always branch from a fresh `origin/main`.
- Scheduled tasks that start a new thread can't have their prompt edited from a session, and a task created from an interactive cloud session may get no connectors. Check before relying on one.
