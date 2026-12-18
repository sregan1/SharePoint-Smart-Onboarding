'use strict';
// Generates the docs screenshots as pure HTML/CSS mockups (no SharePoint, no auth).
// Run: node docs/generate-screenshots.js

const puppeteer = require('puppeteer-core');
const path = require('path');
const fs = require('fs');

const CHROME = fs.existsSync('C:\\Program Files\\Google\\Chrome\\Application\\chrome.exe')
  ? 'C:\\Program Files\\Google\\Chrome\\Application\\chrome.exe'
  : 'C:\\Program Files (x86)\\Microsoft\\Edge\\Application\\msedge.exe';

const OUT = path.join(__dirname, 'screenshots');
if (!fs.existsSync(OUT)) fs.mkdirSync(OUT, { recursive: true });

const font = `'Segoe UI', Arial, sans-serif`;

// ── Dummy data (fixed dates so the images are stable) ────────────────────────
const TASKS = [
  { name: 'Ava Martinez', start: 'Starts Jun 15', process: 'Onboarding', items: [
    { t: 'Order laptop and accessories', due: 'Overdue · Jun 8', overdue: true, status: 'In progress' },
    { t: 'Create email and network account', due: 'Due Jun 12' },
    { t: 'Add to team distribution lists', due: 'Due Jun 15' },
  ] },
  { name: 'Noah Kim', start: 'Last day Jun 19', process: 'Offboarding', items: [
    { t: 'Disable accounts and revoke access', due: 'Due Jun 19' },
    { t: 'Collect laptop and badge', due: 'Due Jun 19' },
  ] },
];

// ── Shared primitives ────────────────────────────────────────────────────────
const css = `*{box-sizing:border-box}body{margin:0;font-family:${font};color:#323130;background:#FAF9F8;font-size:14px}
.card{background:#fff;border:1px solid #EDEBE9;border-radius:6px;box-shadow:0 1px 4px rgba(0,0,0,.06)}
.muted{color:#605E5C}.sm{font-size:12px}
.btn{display:inline-block;padding:6px 14px;border-radius:4px;border:1px solid #8A8886;background:#fff;font-size:13px}
.btn.p{background:#0078D4;border-color:#0078D4;color:#fff;font-weight:600}
.badge{display:inline-block;padding:1px 8px;border-radius:10px;font-size:11px;font-weight:600}
.in{border:1px solid #8A8886;border-radius:4px;padding:6px 10px;background:#fff;color:#323130;font-size:13px}
.lbl{font-weight:600;font-size:13px;margin:12px 0 4px}`;

const badge = (txt, bg, fg) => `<span class="badge" style="background:${bg};color:${fg}">${txt}</span>`;
const offBadge = badge('Offboarding', '#FDE7DB', '#A8480C');

function shell(active, body, extra = '', tabs = ['My tasks', 'New request', 'People', 'Admin'], viewAs = 'Actual rights') {
  return `<!DOCTYPE html><html><head><meta charset="utf-8"><style>${css}</style></head><body>
<div style="padding:20px 24px;">
  <div style="display:flex;align-items:flex-start;justify-content:space-between;">
    <div><div style="font-size:20px;font-weight:600">Smart Onboarding</div>
    <div class="muted sm">Submit new hires and departures, and keep every task on track.</div></div>
    <div class="in" style="width:190px">View as: ${viewAs} ▾</div>
  </div>
  <div style="display:flex;gap:22px;border-bottom:1px solid #EDEBE9;margin:14px 0 16px;">
    ${tabs.map((t) => `<div style="padding:8px 2px;${t === active ? 'font-weight:600;border-bottom:2px solid #0078D4' : 'color:#605E5C'}">${t}</div>`).join('')}
  </div>${extra}${body}</div></body></html>`;
}

function myTasksPage() {
  const stat = (n, l, red) => `<div class="card" style="padding:12px 18px;flex:1"><div style="font-size:24px;font-weight:600;${red ? 'color:#D13438' : ''}">${n}</div><div class="muted sm">${l}</div></div>`;
  // The first person's details are open, to show what an assignee sees; the others are collapsed.
  const DETAILS = { 'Ava Martinez': [['Job title', 'Marketing Analyst'], ['Department', 'Marketing'], ['Work location', 'Remote'], ['Equipment needed', 'Laptop, Monitor']] };
  const details = (g) => DETAILS[g.name]
    ? `<div class="sm" style="margin-top:6px;color:#0078D4">▲ Hide details</div><div class="card" style="margin-top:6px;padding:10px 14px;background:#FAF9F8">${DETAILS[g.name].map(([l, v]) => `<div><b>${l}:</b> ${v}</div>`).join('')}</div>`
    : `<div class="sm" style="margin-top:6px;color:#0078D4">▼ Show details</div>`;
  const groups = TASKS.map((g) => `
    <div style="margin-top:18px"><div style="display:flex;align-items:center;gap:10px"><b style="font-size:16px">${g.name}</b>${g.process === 'Offboarding' ? offBadge : ''}<span class="muted sm">${g.start}</span></div>
    ${details(g)}
    ${g.items.map((i) => `<div class="card" style="margin-top:8px;padding:10px 14px;display:flex;align-items:center;gap:12px">
      <div style="width:16px;height:16px;border:1.5px solid #8A8886;border-radius:3px"></div>
      <div style="flex:1"><b>${i.t}</b> ${i.status ? badge(i.status, '#E6F2FB', '#0B5A9C') : ''}</div>
      <div class="sm" style="color:${i.overdue ? '#D13438' : '#605E5C'};font-weight:${i.overdue ? 600 : 400}">${i.due}</div>
      <div class="btn sm">Start</div></div>`).join('')}</div>`).join('');
  return shell('My tasks', `
    <div style="display:flex;gap:12px">${stat(1, 'Overdue', true)}${stat(2, 'Due in the next 7 days')}${stat(5, 'Open')}${stat(3, 'Completed')}</div>
    <div style="display:flex;gap:10px;margin-top:14px;align-items:center">
      ${['Open', 'Overdue', 'Due this week', 'Done', 'All'].map((f, i) => `<span class="btn sm" style="${i === 0 ? 'background:#EFF6FC;border-color:#0078D4' : ''}">${f}</span>`).join('')}
      <div class="in" style="width:220px;margin-left:auto">🔍 Search tasks</div></div>${groups}`);
}

function newRequestPage() {
  const row = (t, who, due) => `<div style="display:flex;padding:6px 0;border-top:1px solid #F3F2F1"><div style="flex:1">${t}</div><div style="width:170px">${who}</div><div style="width:110px" class="muted">${due}</div></div>`;
  return shell('New request', `
    <div style="display:flex;gap:16px;align-items:flex-start">
    <div class="card" style="padding:18px;flex:1.2">
      <div style="display:flex;gap:18px;margin-bottom:6px"><b style="border-bottom:2px solid #0078D4;padding-bottom:4px">New hire</b><span class="muted">Departure</span></div>
      <div class="lbl">Full name *</div><div class="in">Ava Martinez</div>
      <div class="lbl">Start date *</div><div class="in" style="width:200px">6/15/2026</div>
      <div class="lbl">Manager *</div><div class="in">Grace Lee</div>
      <div class="lbl">Department</div><div class="in">Engineering ▾</div>
      <div class="lbl">Needs a laptop</div><div class="in" style="width:120px">Yes ▾</div>
      <div style="margin-top:16px"><span class="btn p">Submit request</span></div></div>
    <div class="card" style="padding:18px;flex:1">
      <b>Tasks that will be created (admin preview)</b><div class="muted sm" style="margin-bottom:8px">5 tasks</div>
      ${row('Order laptop and accessories', 'Grace Lee', 'Jun 8')}${row('Create email and network account', 'Ian IT', 'Jun 12')}
      ${row('Add to team distribution lists', 'Ian IT', 'Jun 15')}${row('Schedule welcome meeting', 'Grace Lee', 'Jun 15')}
      ${row('Badge and building access', 'Frank Facilities', 'Jun 12')}</div></div>`);
}

function peoplePage() {
  const stat = (n, l) => `<div class="card" style="padding:8px 16px"><b style="font-size:18px">${n}</b> <span class="muted sm">${l}</span></div>`;
  const hire = (name, off, sub, done, total, open) => `
    <div class="card" style="padding:12px 16px;margin-top:10px">
      <div style="display:flex;align-items:center;gap:10px"><b style="font-size:15px">${name}</b>${off ? offBadge : ''}<span class="muted sm">${sub}</span>
      <span class="muted sm" style="margin-left:auto">${done} of ${total} tasks done</span></div>
      <div style="height:6px;background:#EDEBE9;border-radius:3px;margin-top:8px"><div style="width:${(done / total) * 100}%;height:6px;background:#107C10;border-radius:3px"></div></div>
      ${open ? `<div style="margin-top:10px">${['Order laptop and accessories · Grace Lee · Due Jun 8', 'Create email and network account · Ian IT · Due Jun 12'].map((r) => `<div class="sm" style="padding:4px 0;border-top:1px solid #F3F2F1">${r}</div>`).join('')}
      <div style="margin-top:8px;display:flex;gap:8px"><span class="btn sm">Edit</span><span class="btn sm">Reassign</span><span class="btn sm">Delete</span></div></div>` : ''}</div>`;
  return shell('People', `
    <div style="display:flex;gap:10px;align-items:center">${stat(6, 'requests')}${stat(2, 'overdue')}${stat(14, 'open tasks')}
    <span class="btn sm" style="margin-left:auto">Export CSV</span></div>
    ${hire('Ava Martinez', false, 'Starts Jun 15 · Engineering', 1, 5, true)}
    ${hire('Noah Kim', true, 'Last day Jun 19', 0, 4, false)}
    ${hire('Priya Shah', false, 'Started Jun 1 · Finance', 5, 5, false)}`);
}

function templatesPage() {
  const tpl = (t, who, due, tag) => `<div class="card" style="padding:10px 14px;margin-top:8px;display:flex;align-items:center;gap:12px">
    <div style="flex:1"><b>${t}</b><div class="muted sm">${who} · ${due}</div></div>${tag || ''}<span class="btn sm">Edit</span></div>`;
  return shell('Admin', `
    <div style="display:flex;gap:18px;margin-bottom:12px"><b style="border-bottom:2px solid #0078D4;padding-bottom:4px">Default tasks</b><span class="muted">Forms</span><span class="muted">Announcements</span><span class="muted">Access and setup</span></div>
    <div style="display:flex;gap:16px;align-items:flex-start"><div style="flex:1.2">
      <div style="display:flex;gap:10px;align-items:center"><span class="btn p">Add default task</span><span class="btn">Copy from Offboarding</span><span class="muted sm" style="margin-left:auto">Onboarding ▾</span></div>
      ${tpl('Order laptop and accessories', "The hire's manager", '5 days before start', badge('Only if Needs a laptop = Yes', '#FFF4CE', '#7A5C00'))}
      ${tpl('Create email and network account', 'Ian IT', '3 weekdays before start')}
      ${tpl('Badge and building access', 'Frank Facilities', '3 days before start')}
      ${tpl('Schedule welcome meeting', "The hire's manager", 'On the start date')}</div>
    <div class="card" style="padding:18px;flex:1">
      <b>Edit default task</b>
      <div class="lbl">Title</div><div class="in">Order laptop and accessories</div>
      <div class="lbl">Assigned to <span class="muted" style="font-weight:400">A named person who always gets this task.</span></div><div class="in">Ian IT</div>
      <div style="margin:10px 0;display:flex;gap:8px;align-items:center"><div style="width:34px;height:18px;background:#0078D4;border-radius:9px;position:relative"><div style="position:absolute;right:3px;top:3px;width:12px;height:12px;background:#fff;border-radius:6px"></div></div>
      Assign to the manager named on the request (the hire's manager)</div>
      <div class="lbl">Also notify (optional) <span class="muted" style="font-weight:400">A team mailbox gets an FYI copy.</span></div><div class="in">it-helpdesk@contoso.com</div>
      <div class="lbl">Due (days from start date)</div><div class="in" style="width:100px">-5</div>
      <div style="margin-top:14px"><span class="btn p">Save</span> <span class="btn">Cancel</span></div></div></div>`);
}

const adminTabs = (active) => `<div style="display:flex;gap:18px;margin-bottom:12px">${['Default tasks', 'Forms', 'Announcements', 'Email', 'Access and setup'].map((t) => t === active ? `<b style="border-bottom:2px solid #0078D4;padding-bottom:4px">${t}</b>` : `<span class="muted">${t}</span>`).join('')}</div>`;

function emailPage() {
  return shell('Admin', `${adminTabs('Email')}
    <div class="card" style="padding:18px;max-width:700px">
      <div class="muted sm" style="margin-bottom:6px">Emails are sent through Microsoft Graph, as the person who triggered them.  A tenant admin approves <b>Microsoft Graph, Mail.Send</b> once in SharePoint admin center.</div>
      <div style="background:#DFF6DD;border:1px solid #BCE3B8;border-radius:4px;padding:8px 14px;margin:10px 0">A test email was sent to sean@contoso.com, from onboarding@contoso.com.  Check your inbox.</div>
      <div class="lbl">Send from a shared mailbox (optional)</div><div class="in">onboarding@contoso.com</div>
      <div class="muted sm" style="margin-top:4px">Leave empty to send as the person who triggered the email.  Needs Mail.Send.Shared approved and Send As permission on the mailbox.</div>
      <div style="margin-top:14px;display:flex;gap:8px"><span class="btn" style="opacity:.5">Save</span><span class="btn p">Send a test email to me</span></div></div>
    <div style="max-width:700px;margin-top:20px">
      <b style="font-size:16px">Email wording</b>
      <div class="muted sm" style="margin:4px 0 10px">Change what each email says.  Onboarding and Offboarding have their own wording.  Placeholders like {name} are filled in when the email is sent.</div>
      <div style="display:flex;gap:18px;margin-bottom:8px"><b style="border-bottom:2px solid #0078D4;padding-bottom:4px">Onboarding</b><span class="muted">Offboarding</span></div>
      <div class="card" style="padding:0">
        <div style="padding:10px 14px;border-bottom:1px solid #F3F2F1"><b>Task assigned</b> <span style="background:#E8EBFA;color:#3B3A8C;border-radius:8px;padding:1px 8px;font-size:11px;margin-left:6px">Customized</span></div>
        <div style="padding:14px">
          <div class="lbl">Subject</div><div class="in">{process}: {tasksPhrase} for {name}</div>
          <div class="lbl" style="margin-top:10px">Message</div>
          <div class="in" style="height:96px;white-space:pre-line">Hi {assignee},\n\n{name} is joining on {date}.  You have {taskCount} {processWord} {taskWord}:\n\n{taskList}</div>
          <div style="display:flex;gap:6px;margin-top:8px;flex-wrap:wrap"><span class="btn sm">{name}</span><span class="btn sm">{date}</span><span class="btn sm">{assignee}</span><span class="btn sm">{taskList}</span><span class="btn sm">{link}</span></div>
          <div style="margin-top:12px;display:flex;gap:8px"><span class="btn p">Save</span><span class="btn">Send a test to me</span><span class="btn">Preview</span><span class="btn">Reset to built-in wording</span></div></div>
        <div style="padding:10px 14px;border-top:1px solid #F3F2F1">Also notify copy</div>
        <div style="padding:10px 14px;border-top:1px solid #F3F2F1">Announcement</div>
        <div style="padding:10px 14px;border-top:1px solid #F3F2F1">All tasks done</div></div></div>`);
}

function visibilityPage() {
  const q = (label, on) => `<div style="display:flex;align-items:center;gap:10px;padding:5px 0"><div style="width:16px;height:16px;border-radius:3px;${on ? 'background:#0078D4;border:1.5px solid #0078D4;color:#fff;font-size:11px;line-height:13px;text-align:center' : 'border:1.5px solid #8A8886'}">${on ? '✔' : ''}</div>${label}</div>`;
  return shell('Admin', `${adminTabs('Forms')}
    <div style="display:flex;gap:18px;margin-bottom:12px"><b style="border-bottom:2px solid #0078D4;padding-bottom:4px">Onboarding</b><span class="muted">Offboarding</span></div>
    <div class="card" style="padding:18px;max-width:700px">
      <b style="font-size:16px">What task assignees can see</b>
      <div class="muted sm" style="margin:6px 0 10px">Task assignees can open the details of a request from My tasks.  Untick a question to hide its answer there.  This only limits what the app shows.  Assignees can read the Onboarding Hires list in SharePoint, so do not rely on it to protect sensitive information.</div>
      ${q('Start date', true)}${q('Job title', true)}${q('Department', true)}${q('Manager', true)}${q('Work location', true)}${q('Employment type', true)}${q('Personal email', false)}${q('Equipment needed', true)}${q('Notes', false)}
      <div style="margin-top:14px"><span class="btn p">Save</span></div></div>`);
}

function adminPage() {
  const link = (l, u) => `<div style="margin-top:10px"><div class="muted sm">${l}</div><div style="display:flex;gap:8px;margin-top:2px"><div class="in" style="flex:1;font-size:12px">${u}</div><span class="btn sm">Copy</span></div></div>`;
  const ok = (t) => `<div style="padding:5px 0;border-top:1px solid #F3F2F1"><span style="color:#107C10">✔</span> ${t}</div>`;
  return shell('Admin', `${adminTabs('Access and setup')}
    <div style="display:flex;gap:16px;align-items:flex-start"><div class="card" style="padding:18px;flex:1">
      <b>Site setup</b><div class="muted sm" style="margin-bottom:8px">Everything is ready.</div>
      ${ok('Onboarding Hires list')}${ok('Onboarding Tasks list')}${ok('Onboarding Task Templates list')}${ok('Onboarding Form Fields list')}${ok('Onboarding Submitters group')}${ok('Onboarding Task Assignees group')}
      <div style="margin-top:12px;display:flex;gap:8px"><span class="btn">Re-run set up</span><span class="btn">Reset list permissions</span><span class="btn">Send overdue reminders</span></div></div>
    <div class="card" style="padding:18px;flex:1"><b>Form links</b><div class="muted sm">Share these so people see only the request form.</div>
      ${link('New hire form', 'https://contoso.sharepoint.com/sites/Onboarding/SitePages/Onboarding.aspx?view=form&amp;process=onboarding')}
      ${link('Departure form', 'https://contoso.sharepoint.com/sites/Onboarding/SitePages/Onboarding.aspx?view=form&amp;process=departure')}
      ${link('Either form', 'https://contoso.sharepoint.com/sites/Onboarding/SitePages/Onboarding.aspx?view=form')}</div></div>`);
}

function previewPage() {
  const bar = `<div style="background:#FFF4CE;border:1px solid #F7E0A3;border-radius:4px;padding:8px 14px;margin-bottom:12px;display:flex;align-items:center">
    <b>Previewing as submitter</b>&nbsp;&nbsp;<span class="muted sm">Screens only; your real permissions are unchanged.</span><span class="btn sm" style="margin-left:auto">Stop previewing</span></div>`;
  return shell('New request', `
    <div class="card" style="padding:18px;max-width:640px">
      <div style="display:flex;gap:18px;margin-bottom:6px"><b style="border-bottom:2px solid #0078D4;padding-bottom:4px">New hire</b><span class="muted">Departure</span></div>
      <div class="lbl">Full name *</div><div class="in">Ava Martinez</div>
      <div class="lbl">Start date *</div><div class="in" style="width:200px">6/15/2026</div>
      <div class="lbl">Manager *</div><div class="in">Grace Lee</div>
      <div style="margin-top:16px"><span class="btn p">Submit request</span></div></div>`, bar, ['New request'], 'Submitter');
}

async function main() {
  const browser = await puppeteer.launch({
    executablePath: CHROME, headless: 'new',
    args: ['--no-sandbox', '--disable-setuid-sandbox', '--font-render-hinting=none'],
  });
  const vp = { width: 1200, height: 640 };
  const shots = [
    ['01_my_tasks.png', myTasksPage, { width: 1200, height: 800 }],
    ['02_new_request.png', newRequestPage, vp],
    ['03_people.png', peoplePage, vp],
    ['04_task_templates.png', templatesPage, { width: 1200, height: 560 }],
    ['05_admin_setup.png', adminPage, { width: 1200, height: 520 }],
    ['06_view_as_preview.png', previewPage, { width: 1200, height: 520 }],
    ['07_admin_email.png', emailPage, { width: 1200, height: 1040 }],
    ['08_assignee_visibility.png', visibilityPage, { width: 1200, height: 640 }],
  ];
  for (const [file, fn, size] of shots) {
    const pg = await browser.newPage();
    await pg.setViewport(size);
    await pg.setContent(fn(), { waitUntil: 'load' });
    await pg.screenshot({ path: path.join(OUT, file) });
    await pg.close();
    console.log('✓', file);
  }
  await browser.close();
  console.log('\nAll screenshots saved to docs/screenshots/');
}

main().catch((e) => { console.error(e); process.exit(1); });
