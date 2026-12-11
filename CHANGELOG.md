# Changelog

All notable changes to this project are documented here.

---

## [1.0.0] — 2026-12-11

### Added

- **New hire intake form** — submit a new hire with a form built from an editable list of questions.
  The task list a hire will get is previewed as you fill in the form.
- **Automatic task creation** — submitting a hire creates a task for each matching task template, with due
  dates counted from the hire's start date, and emails each assignee a summary.
- **My tasks** — a personal task list grouped by hire, with overdue and due-soon counts, instructions, and
  one-click completion.  Site owners can switch to everyone's tasks.
- **Hires** — progress for every hire, their answers and tasks, a **Create missing tasks** retry, and delete.
- **Admin** — edit task templates (named person or the hire's manager, due offset, optional rule on a form
  answer), add and change intake form questions (each adds a column to the Hires list), email overdue
  reminders, and see who can do what.
- **One-click setup** — creates the Onboarding Hires, Tasks, Task Templates and Form Fields lists, the starter
  form, and the Onboarding Submitters and Onboarding Task Owners groups with list permissions.
- **Ready-made page** — an Onboarding page with the web part is created when the app is added to a site.
- **Test harness** — `npm test` runs date and rule tests, service tests against an in-memory imitation of the
  SharePoint REST API, UI tests for every role, and web part lifecycle tests.
