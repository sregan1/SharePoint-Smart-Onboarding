# Smart Onboarding — User Guide (v1.0.0)

## Contents

- [Which tabs you see](#which-tabs-you-see)
- [Share a form-only link](#share-a-form-only-link)
- [Submit a new hire](#submit-a-new-hire)
- [Submit a departure](#submit-a-departure)
- [Work your tasks](#work-your-tasks)
- [Follow hires and departures](#follow-hires-and-departures)
- [Admin](#admin)
- [Email notifications](#email-notifications)
- [Optional: automate reminders with Power Automate](#optional-automate-reminders-with-power-automate)
- [Upgrading an existing site](#upgrading-an-existing-site)
- [Troubleshooting](#troubleshooting)

## Which tabs you see

| Tab | Who sees it |
|---|---|
| **My tasks** | Onboarding Task Assignees and site owners |
| **New request** | Onboarding Submitters and site owners |
| **People** | Site owners |
| **Admin** | Site owners |

If you see no tabs, ask a site owner to add you to a group.

## Share a form-only link

![Previewing the form as a submitter](docs/screenshots/06_view_as_preview.png)

Add options to the page address to show only the request form, with no tabs:

| Address ends with | Shows |
|---|---|
| `?view=form` | The form, with the New hire and Departure switch |
| `?view=form&process=newhire` | Only the new hire form |
| `?view=form&process=departure` | Only the departure form |

Site owners can copy these on **Admin → Access and setup → Form links**.  People still need to be in the **Onboarding Submitters** group, and the page needs to be open to them.  You can also open a tab directly with `?view=tasks`, `?view=people` or `?view=admin`.

## Submit a new hire

![The new hire form, with the admin task preview](docs/screenshots/02_new_request.png)

1. Open **New request**, make sure **New hire** is selected, and fill in the form.  Fields marked required must be filled in.
2. Site owners also see a **Tasks that will be created** panel that updates as you choose answers, such as Department.
3. Choose **Submit new hire**.  The hire is saved, the tasks are created and each assignee gets an email.
4. If the screen warns that some tasks have no assignee, fix the template on the Admin tab, open the hire in **People** and choose **Create missing tasks**.
5. If it says the person was saved but their tasks failed, do not submit again.  Open them in **People** and choose **Create missing tasks**.

## Submit a departure

1. Open **New request** and choose the **Departure** tab.
2. Fill in the form, including the **Last day**, the reason for leaving and any equipment to return.
3. Choose **Submit departure**.  The tasks are created, with due dates counted from the last day, and each assignee gets an email.

New hires and departures have separate questions and separate default tasks.

## Work your tasks

![My tasks](docs/screenshots/01_my_tasks.png)

1. Open **My tasks**.  Tasks are grouped by person, soonest date first.  Departures are marked **Offboarding** and show the last day.
2. Select **Show instructions** for a task's instructions.  Select **Show details** under a person's name to see the answers on their request's form, such as job title, department and equipment.  An admin can hide some answers.  The app remembers your choice: if you leave details open, they open on their own next time, in the same browser.  Choose **Hide details** to turn that off.  Choose **Start** to mark a task in progress.
3. Tick the box to mark a task complete.  Untick to reopen it.  When the last task for a person is finished, their manager and whoever submitted the request get an email.
4. Use **Open**, **Overdue**, **Due this week**, **Completed** and **All** to change what you see, and the search box to find a task or person.  Site owners can turn on **Show everyone's tasks**.

## Follow hires and departures

![People](docs/screenshots/03_people.png)

**People** shows the progress of each new hire and departure.  Use **Everyone**, **New hires** and **Departures** to filter.  Select a person to see their answers and every task with its assignee and status.  The row at the top counts requests in progress, departures, overdue tasks and finished tasks.  The list shows 50 people at a time; choose **Show more** for the rest.

- **Edit** changes a person's answers.  If you move the start date or last day, the due dates of unfinished tasks move with it.
- **Reassign** (next to a task) gives it to someone else and emails them.
- **Create missing tasks** fills in any tasks that were not created.
- **Export CSV** downloads the people shown.
- **Delete** removes the person and all of their tasks.

Task assignees do not see this tab.  They see a request's details through **Show details** in My tasks instead.

## Admin

![Admin setup and form links](docs/screenshots/05_admin_setup.png)

### Default tasks

Each default task creates one task for every request it applies to.  Choose **Onboarding** or **Offboarding** above the list to edit that set.

![Default tasks](docs/screenshots/04_task_templates.png)

- **Assigned to** is a named person.  Turn on **Assign to the manager named on the request** to give the task to whoever is entered as the manager on each request.  The named person is the fallback when no manager is entered.
- **Also notify** (optional) takes one or more email addresses, separated by semicolons, such as a team mailbox like `it-helpdesk@company.com`.  Each address gets one FYI email listing the new tasks that name it, when a request is submitted.  The assignee still owns the task and gets their own email.  Use a mail-enabled address: a distribution list, Microsoft 365 group or shared mailbox.  A SharePoint or security group has no email address.  Some mail groups reject outside senders by default, so allow your submitters to send to them.
- **Due** counts days from the start date (onboarding) or the last day (offboarding).  Use a negative number for before it.
- **Only create this task when** limits a task to some hires, such as when Department is IT or Equipment includes Laptop.  Rules work on choice and Yes/No questions.
- Turn on **Count weekdays only** to skip weekends when counting the due date.
- Mark a template inactive to stop using it without deleting it.
- **Copy from offboarding…** (or onboarding) copies the other set of default tasks into this one.  It asks you to confirm and tick a box first, because nothing is replaced and the copies can only be removed one at a time.  Check the assignees afterward.
- A new site starts with a few example default tasks for each process.  They are **turned off and unassigned**, so submitting a request creates no tasks until you review them.  Open each one, choose who it goes to (a named person, or the manager named on the request), save and turn it on.  Delete the ones you don't want.

### Forms

Choose **Onboarding** or **Offboarding**, then add, rename, reorder and turn off questions.  A new question adds a column to the Onboarding Hires list.  The type of a question cannot be changed after it is created.  Name, Start date (Last day on the departure form) and Manager are core questions: they drive task due dates and manager assignment, so they cannot be turned off.

#### What task assignees can see

Below the questions, **What task assignees can see** lists every question on the form.  Untick one to hide its answer from the **Show details** panel in My tasks.  This limits what the app shows only.  Task assignees can read the Onboarding Hires list in SharePoint, so do not rely on it to protect sensitive information.  Everything is shown by default.

![What task assignees can see](docs/screenshots/08_assignee_visibility.png)

### Announcements

Choose **Onboarding** or **Offboarding**, then add the addresses that should be told about every request, such as a new hire team mailbox.  Each time a request is submitted, they get one email with the person's name, the start date or last day, and the job title, department and manager when the form has them.  No tasks are attached, and nobody has to act on it.  Leave the box empty to send nothing.

- Use a mail-enabled address: a distribution list, Microsoft 365 group or shared mailbox.  A SharePoint or security group has no email address.  Some mail groups reject outside senders by default, so allow your submitters to send to them.
- By default the email leaves out personal details.  Tick **Include every answer on the form** to list every answer, including things like a personal email address.
- The announcement is sent once, when the request is submitted, and not again when you later choose **Create missing tasks**.
- The email goes out as the person who submitted the request, so it needs the Mail.Send approval described under Email notifications.  Without it, the request still saves and the calm "Email notifications were not sent" note appears.
- To announce a request only to the people on one task, use **Also notify** on that default task instead.

### Access and setup

Shows the groups and what each can do, with links to manage their members.  **Email overdue reminders** shows how many people and tasks it covers, then sends each person one email listing their overdue tasks.  A task is reminded about at most once a day.  **Reset list permissions** restores the standard layout.  Use the **View as** menu at the top to see the tabs and screens a submitter, a task assignee or someone with no access would see, without changing anyone's permissions.  Only the screens change: you are still a site owner, so what you do and the data you see use your real access.  The setup status at the top says "Everything looks good" when all four lists and their columns are in place, and no update is needed.  **Repair setup** is only needed when it reports something missing, and re-creates it.

### List permissions

Set up gives each of the four lists these permissions:

| List | Site owners | Onboarding Submitters | Onboarding Task Assignees |
|---|---|---|---|
| Onboarding Hires | Full control | Add and edit | Read only |
| Onboarding Tasks | Full control | Add and edit | Add and edit |
| Onboarding Task Templates | Full control | Read only | No access |
| Onboarding Form Fields | Full control | Read only | Read only |

Both groups also get Read on the site, so members can open the page.

**Reset list permissions** puts this layout back.  Use it only if someone can't get into the app, or sees more than they should.  Nobody is removed from the Onboarding groups.  If you shared one of the lists directly with a person or another group, that sharing is removed.

## Email notifications

Smart Onboarding emails assignees when tasks are created, tells the manager and submitter when the last task is done, and sends overdue reminders.  Microsoft retired SharePoint's own email service, so the app sends mail through Microsoft Graph as the person who triggered it: a submitter for assignment emails, an admin for reminders.  That person needs an Exchange Online mailbox.

![Admin Email tab with the test button](docs/screenshots/07_admin_email.png)

**Change what the emails say.**  Below the sender settings, **Email wording** lists the six emails the app sends: Task assigned, Also notify copy, Announcement, All tasks done, Task reassigned and Overdue reminder.  Choose **Onboarding** or **Offboarding**, open an email, and edit its subject and message.  Onboarding and Offboarding have their own wording.

- Choose a placeholder button, such as `{name}` or `{date}`, to insert it where your cursor is.  It is replaced with the real value when the email is sent.  `{taskList}`, `{details}` and `{link}` work in the message only, not the subject.
- **Form answers:** the Task assigned, Also notify copy and Announcement emails also show a row of buttons, one per question on your form, such as Department or Employment type.  Choosing one inserts a placeholder like `{answer_Department}`, which is replaced with what was entered for that person.  If you type one yourself, the name is `answer_` followed by the question's column name, so a question you add later works the same way.  Answers an assignee isn't allowed to see (see **What task assignees can see**) come out empty in the assignee and Also notify emails.  An unanswered optional question is simply blank.
- A blank line starts a new paragraph.  Text is plain: anything you type is shown as typed.
- **Preview** shows the email with example values.  **Send a test to me** sends it to you, marked "[Test]".
- **Save** applies it to future emails.  A **Customized** badge marks emails you changed.  **Reset to built-in wording** goes back to the original text.
- If something isn't allowed, such as a placeholder that email doesn't have, a note explains it and Save stays off.

**Check it any time:** Admin > Email has a **Send a test email to me** button that sends one email using the current settings and explains any failure.

**One-time setup (tenant admin):**

1. Deploy the package to the app catalog.
2. In SharePoint admin center, go to **Advanced** > **API access**.
3. Under **Pending requests**, select **Microsoft Graph, Mail.Send** and choose **Approve or reject** > **Approve**.
4. Wait a few minutes.  People may need to sign out and back in, or refresh with a hard reload, before it takes effect.

The permission is delegated: the app can only send as the signed-in person, and cannot read mail.

**Optional: send from a shared mailbox.**  By default, emails come from whoever triggered them.  To send from one address instead, such as `onboarding@company.com`:

1. Approve **Microsoft Graph, Mail.Send.Shared** in API access, next to `Mail.Send`.
2. In Exchange admin center, open the shared mailbox and give **Send As** permission to everyone who submits requests and to site owners.  Exchange needs a mail-enabled group for this, so use a mail-enabled security group or Microsoft 365 group that contains the same people as **Onboarding Submitters**.  A SharePoint-only group has no mail address.
3. In **Admin > Email**, enter the mailbox under **Send from a shared mailbox (optional)** and choose **Save**.  Leave it empty to go back to the default.
4. Choose **Send a test email to me** to check it.  If it fails, **Show details** gives the reason.

If someone lacks Send As permission, their emails show the calm "Email notifications were not sent" note, with the reason under **Show details**.  The setting applies to the whole site.

**If it isn't approved:** the app still works.  A submission shows "has been submitted" and how many tasks were created, plus a blue note, "Email notifications were not sent", with a **Show details** link that gives the technical reason.  Assignees still find their tasks in **My tasks**.  The same note appears when you send overdue reminders.  A person with no email address on their account is skipped with a yellow warning.

## Optional: automate reminders with Power Automate

The app sends email when someone triggers it, such as submitting a request or choosing **Email overdue reminders**.  It has no timer of its own.  A scheduled Power Automate flow fills that gap.  You build it yourself in Power Automate; nothing here is installed by the app.

**Recommended: one "Daily task digest" flow.**  Every weekday morning it emails each person one message that lists their overdue tasks and the tasks due in the next two days.  People with nothing to do get nothing.

**Before you start**
- Build it with a service account that has a mailbox, not your own account.  Flows run with the owner's connections, and the emails come from that mailbox.
- Choose between this flow and the **Email overdue reminders** button.  Using both sends people two emails about the same tasks.

**Build it**
1. In Power Automate, choose **Create > Scheduled cloud flow**.  Name it "Onboarding daily task digest", set it to repeat every 1 day, start at 8:00 AM, and set your time zone.  Under **Advanced options**, tick **Monday** to **Friday** only.
2. Add **Initialize variable**: name `today`, type String, value `formatDateTime(utcNow(), 'yyyy-MM-dd')`.  Add a second one, `soon`, type String, value `formatDateTime(addDays(utcNow(), 2), 'yyyy-MM-dd')`.
3. Add **SharePoint > Get items**.  Choose your site and the **Onboarding Tasks** list.  In **Filter Query** enter:
   `TaskStatus ne 'Complete' and AssignedTo ne null and DueDate le '@{variables('soon')}'`
   Set **Top Count** to 5000.  Leave **Limit Columns by View** off.
4. Add **Select**.  From: the `value` of Get items.  Map: `item()?['AssignedTo']?['Email']`.  Switch the map to text mode so it is a plain list of addresses.
5. Add **Compose** with `union(body('Select'), body('Select'))`.  This is the list of distinct assignees.
6. Add **Apply to each** over the Compose output.  Inside it:
   1. **Filter array**.  From: the `value` of Get items.  Condition (advanced mode): `@equals(item()?['AssignedTo']?['Email'], items('Apply_to_each'))`.
   2. **Create HTML table**.  From: the Filter array output.  Choose **Custom columns**, and use these columns:
      - Person: `item()?['HireName']`
      - Task: `item()?['Title']`
      - Due: `formatDateTime(item()?['DueDate'], 'MMM d')`
      - Process: `item()?['Process']`
   3. **Send an email (V2)**.  To: `items('Apply_to_each')`.  Subject: `Your onboarding and offboarding tasks`.  Body: a short greeting, the HTML table output, and a link to your Smart Onboarding page.
7. Save, then choose **Test > Manually** to run it once and check the email.

**Tips**
- To show overdue and upcoming tasks separately, add a second **Filter array** that compares `DueDate` to `variables('today')`, and make two tables.
- The Tasks list's own column names are `Title`, `HireName`, `AssignedTo`, `DueDate`, `TaskStatus` and `Process`.  A finished task has `TaskStatus` of `Complete`.
- If an assignee has no address on their account, their tasks are skipped.  The Admin tab's reminders skip them too.

**Optional second flow: a weekly summary for HR or IT.**  Create another scheduled flow, set to repeat every 1 week.  Use **Get items** on **Onboarding Tasks** with the filter `TaskStatus ne 'Complete' and DueDate lt '@{variables('today')}'`, add a **Create HTML table** from its output, and email the table to your HR or IT mailbox.  It gives them one view of what is overdue across everyone.

## Upgrading an existing site

A site owner does this once after the new package is deployed, in this order:

1. Open the page and go to **Admin**.  If setup shows missing columns, choose **Set up** and let it finish.  This adds any new columns and renames the old **Onboarding Task Owners** group to **Onboarding Task Assignees**, keeping its members.  It also makes each list's default view show every column.  It also gives that group Read on the Onboarding Hires list, so assignees can use **Show details**, without removing any other permission.
2. Choose **Reset list permissions**.  This applies the current layout to the four lists and gives both groups Read on the site so members can open the page.  On a subsite that inherits its permissions, give the two groups Read on the parent site yourself.
3. Check each group's members with the links on the Admin tab.

Until step 1 is done, anyone who isn't a site owner sees a message naming the lists or columns that are missing.

## Troubleshooting

| Symptom | What to do |
|---|---|
| "Onboarding isn't set up on this site yet" | A site owner opens the page and chooses **Set up now**. |
| "Email notifications were not sent" | A tenant admin needs to approve **Microsoft Graph, Mail.Send** in SharePoint admin center > API access (see Email notifications).  Choose **Show details** for the exact reason, such as a missing mailbox.  The tasks still appear in each person's list. |
| Emails did not arrive for one person | That person may have no email address on their account.  The tasks still appear in their list. |
| New hires get no tasks | The starter default tasks are off until reviewed.  In Admin > Default tasks, assign and turn on the ones you want. |
| A hire has no tasks | Open it in **People** and choose **Create missing tasks**. |
| New question missing from the form | Check that **Show on the form** is on. |
