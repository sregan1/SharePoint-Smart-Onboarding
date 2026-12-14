# Smart Onboarding — User Guide (v1.0.0)

## Contents

- [Which tabs you see](#which-tabs-you-see)
- [Submit a new hire](#submit-a-new-hire)
- [Submit a departure](#submit-a-departure)
- [Work your tasks](#work-your-tasks)
- [Follow hires and departures](#follow-hires-and-departures)
- [Admin](#admin)
- [Troubleshooting](#troubleshooting)

## Which tabs you see

| Tab | Who sees it |
|---|---|
| **My tasks** | Anyone who can work tasks |
| **New request** | Onboarding Submitters and site owners |
| **People** | Onboarding Submitters and site owners |
| **Admin** | Site owners |

If you see no tabs, ask a site owner to add you to a group.

## Submit a new hire

1. Open **New request**, make sure **New hire** is selected, and fill in the form.  Fields marked required must be filled in.
2. Site owners also see a **Tasks that will be created** panel that updates as you choose answers, such as Department.
3. Choose **Submit new hire**.  The hire is saved, the tasks are created and each assignee gets an email.
4. If the screen warns that some tasks have no assignee, fix the template on the Admin tab, open the hire in **People** and choose **Create missing tasks**.
5. If it says the person was saved but their tasks failed, do not submit again.  Open them in **People** and choose **Create missing tasks**.

## Submit a departure

1. Open **New request** and choose the **Departure** tab.
2. Fill in the form, including the **Last day**, the reason for leaving and any equipment to return.
3. Choose **Submit departure**.  The tasks are created, with due dates counted from the last day, and each assignee gets an email.

New hires and departures have separate questions and separate task templates.

## Work your tasks

1. Open **My tasks**.  Tasks are grouped by person, soonest date first.  Departures are marked **Offboarding** and show the last day.
2. Select **Show instructions** for details.  Choose **Start** to mark a task in progress.
3. Tick the box to mark a task complete.  Untick to reopen it.  When the last task for a person is finished, their manager and whoever submitted the request get an email.
4. Use **Open**, **Overdue**, **Due this week**, **Completed** and **All** to change what you see, and the search box to find a task or person.  Site owners can turn on **Show everyone's tasks**.

## Follow hires and departures

**People** shows the progress of each new hire and departure.  Use **Everyone**, **New hires** and **Departures** to filter.  Select a person to see their answers and every task with its assignee and status.  The row at the top counts requests in progress, departures, overdue tasks and finished tasks.  The list shows 50 people at a time; choose **Show more** for the rest.

- **Edit** changes a person's answers.  If you move the start date or last day, the due dates of unfinished tasks move with it.
- **Reassign** (next to a task) gives it to someone else and emails them.
- **Create missing tasks** fills in any tasks that were not created.
- **Export CSV** downloads the people shown.
- **Delete** removes the person and all of their tasks.

Task owners cannot open this tab: the people list holds personal details such as the reason for leaving.

## Admin

### Task templates

Each template creates one task.  Choose **Onboarding** or **Offboarding** above the list to edit that set.

- **Assigned to** is a named person.  Turn on the manager option to give the task to the hire's manager instead.
- **Due** counts days from the start date (onboarding) or the last day (offboarding).  Use a negative number for before it.
- **Only create this task when** limits a task to some hires, such as when Department is IT or Equipment includes Laptop.  Rules work on choice and Yes/No questions.
- Turn on **Count weekdays only** to skip weekends when counting the due date.
- Mark a template inactive to stop using it without deleting it.
- **Copy from offboarding** (or onboarding) copies the other set of templates into this one.  Check the assignees afterward.
- A new site starts with a few templates for each process, assigned to the person's manager.  Change or delete them.

### Forms

Choose **Onboarding** or **Offboarding**, then add, rename, reorder and turn off questions.  A new question adds a column to the Onboarding Hires list.  The type of a question cannot be changed after it is created.  Name, Start date (Last day on the departure form) and Manager are core questions: they drive task due dates and manager assignment, so they cannot be turned off.

### Access and setup

Shows the groups and what each can do, with links to manage their members.  **Email overdue reminders** shows how many people and tasks it covers, then sends each person one email listing their overdue tasks.  A task is reminded about at most once a day.  **Reset list permissions** restores the standard layout.  **Repair setup** re-creates anything missing.

## Troubleshooting

| Symptom | What to do |
|---|---|
| "Onboarding isn't set up on this site yet" | A site owner opens the page and chooses **Set up now**. |
| Emails did not arrive | The assignee may have no email on their account, or may be outside your organization.  The tasks still appear in their list. |
| A hire has no tasks | Open it in **People** and choose **Create missing tasks**. |
| New question missing from the form | Check that **Show on the form** is on. |
