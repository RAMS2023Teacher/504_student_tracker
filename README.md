# 504 Check-ins

A simple replacement for the shared Google Doc used to collect teacher feedback on students with 504 plans.

- **Plan summaries go to gen ed teachers**: each student has strengths, areas of need, and accommodations. Send the summary to the student's teachers in one click (new teachers get it automatically). Teachers click *I have read this*, and you can see who has and has not.
- **Paras / case managers** tick students and click *Request check-ins*. Each teacher gets **one email** with a link.
- **Teachers** answer a two-minute form (1–5 ratings, how each accommodation is working, comments, "please follow up with me"). They can also reply to the email, or share an update without being asked.
- **Automatic**: reminders for unanswered requests, optional recurring check-ins per student (weekly, every 2 weeks, monthly…), and an email to the student's team when a teacher flags a concern.
- **Private by email**: only people you add by school email can open it. Teachers see only their own check-ins; team members see only their assigned students; admins see everything.
- **Data over time**: per-student trend charts, a printable progress report for 504 meetings, school-wide analysis, and CSV download.

Everything runs inside your school Google account (one Google Sheet + Apps Script). No server, no cost, no outside service.

![Students](docs/students.png)

| Plan summary a teacher sees | Teacher check-in form | Analysis |
|---|---|---|
| ![Plan summary](docs/plan-summary.png) | ![Teacher form](docs/teacher-form.png) | ![Analysis](docs/analysis.png) |

## Install (about 10 minutes, once)

1. Create a new **Google Sheet** in your school account. Name it e.g. "504 Check-ins (data)". **Do not share it** — it will hold all the data.
2. In the sheet: **Extensions → Apps Script**.
3. Delete what is in `Code.gs` and paste in the contents of [`Code.gs`](Code.gs) from this repository.
4. Click **+ → HTML**, name the file exactly `App`, and paste in the contents of [`App.html`](App.html). Save.
5. Reload the spreadsheet. A **504 Check-ins** menu appears. Choose **1. Set up** and approve the permission prompt. (This creates the tabs, makes you the Admin, and turns on the 7 a.m. daily automation.)
6. Back in Apps Script: **Deploy → New deployment → Web app** with
   - *Execute as*: **Me**
   - *Who has access*: **Anyone within (your school domain)**

   Click Deploy and open the web app link once. That link is what you share with staff (it is also under **504 Check-ins → 2. Show web app link**).
7. Optional: **504 Check-ins → Load sample data** to try it with made-up students, then **Remove sample data**.

To update later, paste the new files over the old ones and choose **Deploy → Manage deployments → Edit → Version: New version** (this keeps the same link).

## Everyday use

| Who | What they do |
|---|---|
| Admin | *Staff & settings*: add people by email, set reminder timing, pause automation over vacations. |
| Para / case manager | *Students*: add students (strengths, areas of need, accommodations, teachers' emails, team emails), send plan summaries, request check-ins, read results, mark follow-ups done. |
| Teacher | Click the email link → read the plan summary or fill in the check-in form. *My students* lists their students, each plan summary, and anything waiting. |

Adding a student and typing teacher or team emails automatically gives those people access — there is no separate invitation step. To remove someone, untick **Can sign in** under *Staff & settings*.

## Privacy notes

- Access is checked on every request against the **Staff** tab, using the person's Google sign-in. Links in emails do not work without signing in as the right person.
- Keep the spreadsheet itself unshared. Anyone with access to the sheet can see everything.
- Emails name students as "First L." by default and contain only a link — never strengths, needs, accommodations, or teacher comments. Those are shown after sign-in.
- Only addresses in your school's domain can be added (changeable in Settings).
- Check with your district about where 504 records may be stored before entering real student data.

## Troubleshooting

- **"You do not have access yet"** — the email shown has not been added, or the person is signed in to a personal Google account. If someone is signed in to several Google accounts at once, have them use a window with only the school account.
- **Emails have no link / "web app link is not known"** — open the web app once as the owner, or paste the link into *Settings → Web app link*.
- **No reminders are going out** — run **504 Check-ins → 1. Set up** again (re-creates the daily timer) and check *Pause automation* is "No". Nothing is sent on weekends.

## For developers

`dev/` holds a test harness that runs the real `Code.gs` and `App.html` in a browser against fake Google services:

```bash
node dev/build-demo.js
```

```bash
node dev/test.js
```

Open `dev/demo.html` to click around (add `?as=someone@school.example` to view as another user).
