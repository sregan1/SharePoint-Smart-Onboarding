# Changelog

All notable changes to this project are documented here.

---

## [1.0.0] — 2026-12-18

### Added

- **Details stay open** — in My tasks, **Show details** and **Hide details** are remembered in the person's browser, so
  someone who needs the details every time doesn't have to open them each time.
- **Power Automate suggestions** — the user guide now has step-by-step instructions for a scheduled "Daily task digest"
  flow, plus an optional weekly summary, to cover the reminders the app can't send on a timer.  Nothing is installed.
- **Customizable email wording** — Admin → Email lists all six emails (task assigned, also notify copy, announcement, all
  tasks done, task reassigned, overdue reminder).  Each has its own plain-text subject and message for Onboarding and for
  Offboarding, with placeholders such as `{name}` and `{taskList}`, a preview, a **Send a test to me** button and a reset
  to the built-in wording.  Text is escaped, and mistakes are explained before saving.  Nothing changes until an admin
  edits an email.  The assignment, also-notify and announcement emails can also include any form answer, such as
  `{answer_Department}`, with a button for each question.  Stored as hidden settings in the Form Fields list, so no new list or column is needed.
- **Edit a request** — People → Edit changes a hire's or departure's answers.  Moving the start date or last day
  moves the due dates of unfinished tasks, and a new name is copied onto the tasks.
- **Starter default tasks** — setup adds a few example default tasks for each process when a process has none.  They
  start turned off and unassigned, so no tasks are created until an admin reviews, assigns and turns on each one.
- **Also notify** — a default task can name extra email addresses, such as a team mailbox.  Each address gets one FYI
  email listing the new tasks that name it.  This adds an **Also notify** column to the Task Templates list, so an
  existing site runs **Set up** once after upgrading.
- **Admin → Email** — an optional shared mailbox to send every email from instead of the person who triggered it, and a
  **Send a test email to me** button that checks the setup and explains any failure.  Needs **Microsoft Graph, Mail.Send.Shared** approved and Send As permission on the mailbox.
- **Every column shows in the lists** — Set up adds any column missing from each list's default view, so opening an
  Onboarding list in SharePoint shows all of its columns.  Existing sites get this the next time **Set up** runs.
- **Announcements** — Admin → Announcements takes a list of addresses, per process, that get one email whenever a request
  is submitted, with no tasks attached.  It shows the name, date, job title, department and manager by default, or every
  answer when asked.  It is stored in the Form Fields list as a hidden setting, so no new list or column is needed.
- **Email through Microsoft Graph** — Microsoft retired SharePoint's email service, so mail is now sent as the signed-in
  person through Graph.  A tenant admin approves **Microsoft Graph, Mail.Send** (delegated) once in SharePoint admin
  center > API access.  See "Email notifications" in the user guide.
- **Email fails gracefully** — without that approval, a submission still succeeds and shows a calm note, "Email
  notifications were not sent", with a **Show details** link, and stops after the first blocked email.  Overdue
  reminders show the same note.  Specific messages cover a missing token, a 403, a missing mailbox and a busy service.
- **Export CSV** on People, and **Overdue** / **Due this week** filters and a search box on My tasks.
- **Confirm before reminders** — the overdue reminder button shows how many people and tasks it covers first.
- **Form-only links** — add `?view=form` (and `&process=newhire` or `departure`) to the page address to show only the
  request form.  Admin → Access and setup lists the links to copy.
- **View as** — a site owner can preview what a submitter, task assignee or person with no access sees, without changing
  any permissions.
- **Admin-only task preview** on the new request form.
- **Reassign a task** from the People view (the new owner is emailed), and **copy default tasks** between
  onboarding and offboarding.
- **Weekday offsets** — a template can count its due offset in weekdays instead of calendar days.
- **Completion email** — when the last task of a request is finished, its manager and the person who submitted it are told.
- **Reminder limit** — a task is reminded about at most once a day.
- **People summary** (requests in progress, departures, overdue and finished tasks), and a **Show more** button after 50 people.

### Upgrading from a pre-release build

After deploying, a site owner opens Admin, runs **Set up**, then **Reset list permissions**.  See "Upgrading an existing
site" in the user guide.

### Changed

- **"Task templates" are now called "Default tasks"** on screen and in the guide.  The SharePoint list keeps the name
  "Onboarding Task Templates", so nothing changes on existing sites.
- **Each group sees only its own tab** — submitters see only **New request**, task assignees see only **My tasks**, and
  **People** is for site owners only.
- **Renamed the group "Onboarding Task Owners" to "Onboarding Task Assignees"** to avoid confusion with site owners.
  Setup renames an existing group in place, so its members and permissions carry over.
- **Both groups get Read on the site** during setup, so members can open the page.  A subsite that inherits its
  permissions is told to grant Read on the parent site instead.
- **Paging on My tasks** — each person's tasks show 25 at a time, and the list shows 20 people at a time, each with **Show more**.  Completed tasks list newest first.
- **Copy from offboarding/onboarding** asks for confirmation and a tick box first, and reports how many copies were
  made if it fails partway.
- The unassigned task preview says **Unassigned**, and the setup message names the lists or columns that are missing.

- **Task assignees can read request details** — the Onboarding Task Assignees group gets Read on the Hires list, and
  each person's tasks in My tasks have a **Show details** button that lists the answers on the request's form.  On a
  site set up earlier, **Set up** adds this Read permission without removing anything else.
- **Limit what assignees see** — Admin → Forms has a "What task assignees can see" checklist per process.  Unticked
  answers are hidden in My tasks.  It limits the app's screens only, because assignees can read the Hires list in SharePoint.
- Lists are indexed on the columns tasks are looked up by, and deleting a request in the list also deletes its tasks.
- If a request was saved but its tasks could not be created, the form says so and blocks a second submit.
- The Offboarding badge is now orange instead of red, which stays reserved for overdue work.

- **Onboarding and offboarding** — every part of the web part handles both new hires and departures.
  Each has its own form questions, its own task templates, and tasks counted from the start date or the last day.
  A starter departure form (last day, reason for leaving, equipment to return, exit interview, forward email)
  is created by setup.  Job title, department, manager and notes share their columns with the new hire form.
- **New hire intake form** — submit a new hire with a form built from an editable list of questions.
  The task list a hire will get is previewed as you fill in the form.
- **Automatic task creation** — submitting a hire creates a task for each matching task template, with due
  dates counted from the hire's start date, and emails each assignee a summary.
- **My tasks** — a personal task list grouped by hire, with overdue and due-soon counts, instructions, and
  one-click completion.  Site owners can switch to everyone's tasks.
- **People** — progress for every hire and departure with a filter by kind, their answers and tasks, a **Create missing tasks** retry, and delete.
- **Admin** — edit task templates (named person or the hire's manager, due offset, optional rule on a form
  answer), add and change intake form questions (each adds a column to the Hires list), email overdue
  reminders, and see who can do what.
- **One-click setup** — creates the Onboarding Hires, Tasks, Task Templates and Form Fields lists, the starter
  form, and the Onboarding Submitters and Onboarding Task Assignees groups with list permissions.
- **Ready-made page** — an Onboarding page with the web part is created when the app is added to a site.
- **Test harness** — `npm test` runs date and rule tests, service tests against an in-memory imitation of the
  SharePoint REST API, UI tests for every role, and web part lifecycle tests.
