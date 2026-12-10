# Student Tracker

A simple replacement for the shared Google Doc that special ed teachers use to collect information from gen ed teachers about students with 504 plans: the **strengths** and **weaknesses** teachers are seeing, and which **accommodations** they are using.

- **Special ed teachers / case managers / paras** tick students and click *Request check-ins*. Each teacher gets **one email** with a link.
- **Gen ed teachers** answer a two-minute form: 1–5 ratings, strengths, weaknesses, how often they use each accommodation and whether it helps, any other supports they use, and "please follow up with me". They can also reply to the email, or share an update without being asked.
- **Fast to fill in**: teachers tap ready-made strength and weakness phrases, use *I use all of these regularly* to fill the accommodations in one tap, or *Start from my last answers* and change only what is different.
- **Accommodation bank**: when setting up a student you pick accommodations from a drop-down grouped by category (seeded from the Holliston DCAP secondary-level lists), or type your own. Admins edit the bank and the phrases under *Staff & settings → Quick lists*.
- **Meeting dates**: set each student's next meeting date. Teachers are emailed for their input automatically 10 days before (changeable in Settings), once per meeting, with the reply due the day before.
- **Automatic**: reminders for unanswered requests, optional recurring check-ins per student (weekly, every 2 weeks, monthly…), and an email to the student's team when a teacher flags a concern.
- **Private by email**: only people an admin has added by school email can open it. Teachers see only their own check-ins. Special ed teachers see only the students whose team they are on. Admins manage the staff list and settings, and do not see student information unless they are on that student's team.
- **Data over time**: per-student trend charts, a printable progress report for 504 meetings, school-wide analysis, and CSV download.

Everything runs inside your school Google account (one Google Sheet + Apps Script). No server, no cost, no outside service.

![Students](docs/students.png)

| Teacher form | Student page | Analysis |
|---|---|---|
| ![Teacher form](docs/teacher-form.png) | ![Student page](docs/student.png) | ![Analysis](docs/analysis.png) |

## Install (about 10 minutes, once)

1. Create a new **Google Sheet** in your school account. Name it e.g. "Student Tracker (data)". **Do not share it** — it will hold all the data.
2. In the sheet: **Extensions → Apps Script**.
3. Delete what is in `Code.gs` and paste in the contents of [`Code.gs`](Code.gs) from this repository.
4. Click **+ → HTML**, name the file exactly `App`, and paste in the contents of [`App.html`](App.html). Save.
5. Reload the spreadsheet. A **Student Tracker** menu appears. Choose **1. Set up** and approve the permission prompt. (This creates the tabs, makes you the Admin, and turns on the 7 a.m. daily automation.)
6. Back in Apps Script: **Deploy → New deployment → Web app** with
   - *Execute as*: **Me**
   - *Who has access*: **Anyone within (your school domain)**

   Click Deploy and open the web app link once. That link is what you share with staff (it is also under **Student Tracker → 2. Show web app link**).
7. Optional: **Student Tracker → Load sample data** to try it with made-up students, then **Remove sample data**.

To update later:

1. Paste the new `Code.gs` and `App.html` over the old ones and save.
2. In the spreadsheet choose **Student Tracker → 1. Set up** again and approve any new permission prompt. (Skipping this can leave the web app showing an authorization error.)
3. In Apps Script choose **Deploy → Manage deployments → Edit → Version: New version** (this keeps the same link).

## Backups and lost work

- **Daily backup copies.** Every morning, if anything changed, a dated copy of the whole spreadsheet is saved to a private Drive folder called "Student Tracker backups (private)". The newest 30 are kept (changeable in Settings). *Staff & settings → Backups* shows when the last one ran and has a **Back up now** button.
- **To restore**, open a backup copy. It is a complete, working spreadsheet: either copy the rows you need back into the live sheet, or deploy the copy as the web app.
- **Version history.** Google Sheets also keeps its own history: *File → Version history* in the data spreadsheet.
- **Teacher drafts.** A check-in a teacher has started is kept in their browser until they submit it, so a closed tab or dropped connection does not lose their typing.
- Backup copies contain student data. Keep the backup folder unshared, like the spreadsheet itself.

## How it works, step by step

1. **The admin** installs the app, then opens *Staff & settings* and adds everyone: **Paste a list** takes one school email per line (teachers in one go, special ed teachers in another). Nobody else can sign in.
2. **Each special ed teacher** opens *Students → + Add student*, picks the accommodations from the district list, ticks that student's **teachers** from the staff list, and sets the next meeting date. The special ed teacher is on the student's team automatically and can tick colleagues (paras, counselors) to share it with.
3. **Requests go out** — when the special ed teacher clicks *Request check-ins*, automatically before a meeting, or on a recurring schedule.
4. **Teachers** click the link in the email, sign in with their school Google account, and answer in a couple of minutes.
5. **The special ed teacher** reads the results on the student's page: strengths and weaknesses from each teacher, which accommodations are being used, and the trend over time.

| Role | Can do | Can see |
|---|---|---|
| Admin | Add and remove staff, change settings and quick lists, run backups | The staff list. Students only if on that student's team (changeable in Settings) |
| Special Ed Teacher (also paras, counselors) | Create students, pick their teachers, request check-ins, mark follow-ups done | Everything for students whose team they are on — nothing for anyone else's |
| Teacher | Answer check-ins, share an update | Their own students' names, grades and accommodations, and their own answers |

**Who can get in:** the person who installs it is the Admin. Only people an admin has added by school email can sign in — there is no sign-up and no way for anyone else to join. Special ed teachers pick a student's teachers from the staff list and cannot add new people themselves (changeable in Settings). To remove someone, untick **Can sign in** under *Staff & settings*.

## Privacy notes

- Access is checked on every request against the **Staff** tab, using the person's Google sign-in. Links in emails do not work without signing in as the right person.
- Keep the spreadsheet itself unshared. Anyone with access to the sheet can see everything — this is the one place all the data sits together, so the account that owns it matters. A shared office or department account that nobody uses day to day is a better owner than one teacher's personal Drive.
- Emails name students as "First L." by default and never include teacher comments (changeable in Settings).
- Only addresses in your school's domain can be added (changeable in Settings).
- **Students cannot see anything**: only emails on the Staff list get in. For a hard stop, fill in *Settings → Never give access to emails containing* with whatever marks a student address at your school (for example graduation years). Matching addresses can never be added or sign in, even by mistake.
- After saving a student, the app lists any new people who were just given access so a mistyped address is caught straight away.
- Check with your district about where 504 records may be stored before entering real student data.

## Troubleshooting

- **"You do not have access yet"** — the email shown has not been added, or the person is signed in to a personal Google account. If someone is signed in to several Google accounts at once, have them use a window with only the school account.
- **Emails have no link / "web app link is not known"** — open the web app once as the owner, or paste the link into *Settings → Web app link*.
- **No reminders are going out** — run **Student Tracker → 1. Set up** again (re-creates the daily timer) and check *Pause automation* is "No". Nothing is sent on weekends.

## For developers

`dev/` holds a test harness that runs the real `Code.gs` and `App.html` in a browser against fake Google services:

```bash
node dev/build-demo.js
```

```bash
node dev/test.js
```

Open `dev/demo.html` to click around (add `?as=someone@school.example` to view as another user).
