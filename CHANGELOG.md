# Changelog

All notable changes to this project are documented here.

---

## [1.0.0] — 2026-12-14

### Added

- **Edit a request** — People → Edit changes a hire's or departure's answers.  Moving the start date or last day
  moves the due dates of unfinished tasks, and a new name is copied onto the tasks.
- **Starter task templates** — setup adds a few templates for each process (assigned to the manager) when a
  process has none, so a new site creates tasks right away.  Reassign them as needed.
- **Export CSV** on People, and **Overdue** / **Due this week** filters and a search box on My tasks.
- **Confirm before reminders** — the overdue reminder button shows how many people and tasks it covers first.
- **Admin-only task preview** on the new request form.
- **Reassign a task** from the People view (the new owner is emailed), and **copy task templates** between
  onboarding and offboarding.
- **Weekday offsets** — a template can count its due offset in weekdays instead of calendar days.
- **Completion email** — when the last task of a request is finished, its manager and the person who submitted it are told.
- **Reminder limit** — a task is reminded about at most once a day.
- **People summary** (requests in progress, departures, overdue and finished tasks), and a **Show more** button after 50 people.

### Changed

- **Task owners can no longer open the Hires list**, which holds personal details such as the reason for leaving.
  Tasks now carry the person's name, so My tasks works without it.  On a site set up earlier, use
  **Reset list permissions** after re-running setup.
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
  form, and the Onboarding Submitters and Onboarding Task Owners groups with list permissions.
- **Ready-made page** — an Onboarding page with the web part is created when the app is added to a site.
- **Test harness** — `npm test` runs date and rule tests, service tests against an in-memory imitation of the
  SharePoint REST API, UI tests for every role, and web part lifecycle tests.
