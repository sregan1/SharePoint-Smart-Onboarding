# SharePoint Smart Onboarding — Onboarding, Offboarding and Task Tracking

A free, open-source SPFx web part that gives HR and managers one place to submit new hires and departures, and gives everyone else a simple list of the onboarding and offboarding tasks assigned to them.  Everything is stored in SharePoint lists on one site.  There is no Power Automate flow, no service account and no external service.

![SPFx](https://img.shields.io/badge/SPFx-1.21.1-0078D4?logo=microsoft&logoColor=white) ![React](https://img.shields.io/badge/React-17.0.1-61DAFB?logo=react&logoColor=black) ![TypeScript](https://img.shields.io/badge/TypeScript-5.3-3178C6?logo=typescript&logoColor=white) ![Fluent UI](https://img.shields.io/badge/Fluent%20UI-v9-0078D4?logo=microsoft&logoColor=white)

---

## Features

| Area | What it does |
|---|---|
| **New hire and departure forms** | Each is built from its own editable list of questions.  The form shows the tasks that will be created, updating as you fill it in. |
| **Task templates** | Separate sets for onboarding and offboarding.  One template per task: a named person (or the person's manager), a due date counted from the start date or last day, instructions, and an optional rule such as "Department is IT". |
| **Automatic tasks** | Submitting a request creates the matching tasks and emails each assignee one summary.  When the last task is finished, the manager and submitter are told. |
| **My tasks** | Overdue and due-soon counts, tasks grouped by person, instructions, and one-click completion. |
| **People** | Progress per hire or departure (filter by kind), a summary row, their answers and tasks, edit (due dates follow a new start date or last day), reassign a task, **Create missing tasks** (safe to repeat), CSV export and delete. |
| **Admin** | Edit templates (weekday offsets, copy between processes) and form questions for either process, email overdue reminders after a confirmation, and see who can do what. |
| **One-click setup** | Creates the lists, the starter new hire and departure forms and the permission groups. |

## Lists

All four lists are created on the site where the app is added.

| List | Holds |
|---|---|
| Onboarding Hires | One item per new hire or departure, marked by a Process column.  Each form question is a column. |
| Onboarding Tasks | One item per task, linked to its hire or departure. |
| Onboarding Task Templates | The rules that decide which tasks each kind of request gets. |
| Onboarding Form Fields | The questions on the new hire and departure forms. |

## Permissions

Setup creates two SharePoint groups and sets list permissions.  Site owners are the administrators.

| Group | Hires | Tasks | Templates | Form questions |
|---|---|---|---|---|
| Site owners | Full control | Full control | Full control | Full control |
| Onboarding Submitters | Contribute | Contribute | Read | Read |
| Onboarding Task Owners | none | Contribute | none | Read |

Everyone who can work tasks can open every task; **My tasks** filters to the signed-in person for convenience, not security.  Add people to the groups from the **Admin → Access and setup** tab.

## Requirements

- SharePoint Online.
- A site owner to add the app to the site and run setup once.
- Assignees need an email address on their account to receive notifications.  Emails are sent with SharePoint's built-in email service, so no extra API permission approval is needed.  That service delivers to people inside your organization only, from a no-reply address.

## Install

1. Download `smart-onboarding.sppkg` from the [latest release](../../releases/latest).
2. Upload it to your tenant App Catalog and deploy.
3. On the site that will host onboarding, **Add an app** and choose **Smart Onboarding**.  An **Onboarding** page with the web part is created in Site Pages.  The app cannot be deployed tenant-wide because it creates that page.
4. Open the page as a site owner and choose **Set up now**.
5. Add people to the **Onboarding Submitters** and **Onboarding Task Owners** groups, then review the starter task templates on the **Admin** tab.

## Build

```
npm install
npm run build        # development bundle
npm run workbench    # gulp serve (copy config/serve.json.template to config/serve.json first)
npm run ship         # production .sppkg in sharepoint/solution
```

Requires Node 18.17.1 or later 18.x (see `.nvmrc`).

## Tests

`npm test` compiles the sources and runs the suite with Node's built-in test runner.  It needs no SharePoint tenant.

| Part | Covers |
|---|---|
| `dateUtils`, `taskRules` | Date-only handling across time zones, due-date math, task rules, column-name generation. |
| Service tests | Setup and repair, permission layout and effective rights, submitting hires and departures, task generation and retries, email, reminders, form questions, templates, people search. |
| UI tests (jsdom) | The real screens for each role: first-run setup, My tasks, New request (both forms), People, Admin. |
| Web part tests | Lifecycle safety (theme change and render before `onInit`), the property pane, rendering. |

The service tests run against `tests/fakeSharePoint.ts`, an in-memory imitation of the SharePoint REST calls the solution makes.  It is strict where SharePoint is strict (unknown columns, missing `IF-MATCH`, date-only values returned as local midnight, paged results), so mistakes surface as failures.  It cannot prove behavior on a real tenant, so run through the install steps once on a test site before rolling out.

Use `npm test -- <name>` to run only the test files whose name contains `<name>`.

## Notes and limits

- Tasks are created from the browser of the person who submits the hire.  If the connection drops part-way, open the hire in **Hires** and choose **Create missing tasks**; tasks that already exist are skipped.
- Overdue reminders are sent on demand from the Admin tab.  Nothing runs on a schedule, because the solution has no background service.
- Changing a template or a form question does not change hires or tasks that already exist.

See the [User Guide](USER-GUIDE.md) for day-to-day use.  Licensed under the [MIT License](LICENSE).
