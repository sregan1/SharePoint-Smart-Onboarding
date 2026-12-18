import { ProcessType } from '../models/types';

/**
 * The wording of every email the app sends.  Each email type has a default subject and body per
 * process; an admin can replace them.  Bodies are plain text: a blank line starts a new paragraph and
 * {placeholders} are filled in.  Everything typed or inserted is HTML-escaped when the email is built.
 */

export type EmailType = 'assignment' | 'alsoNotify' | 'announcement' | 'allDone' | 'reassigned' | 'reminder';

export interface IPlaceholder { name: string; help: string; }

export interface IEmailTypeInfo {
  key: EmailType;
  label: string;
  /** When the email is sent, in a sentence. */
  when: string;
  placeholders: IPlaceholder[];
  /** The words an inserted {link} shows. */
  linkText: string;
}

export interface IEmailWording { subject: string; body: string; }

/** Placeholders that expand to formatted blocks (a list or a link) instead of plain text.  They are not allowed in a subject. */
/** Emails about a request can also use any form answer as {answer_FieldName}, such as {answer_Department}. */
export const ANSWER_PREFIX = 'answer_';
export const ANSWER_TYPES: EmailType[] = ['assignment', 'alsoNotify', 'announcement'];

export const BLOCK_PLACEHOLDERS = ['taskList', 'details', 'link'];

const COMMON: IPlaceholder[] = [
  { name: 'name', help: "The new hire's or departing employee's name" },
  { name: 'date', help: 'The start date, or the last day for a departure' },
  { name: 'manager', help: "The manager's name" },
  { name: 'process', help: 'Onboarding or Offboarding' },
  { name: 'processWord', help: 'onboarding or offboarding' },
];

const TASK_COUNT: IPlaceholder[] = [
  { name: 'taskCount', help: 'How many tasks' },
  { name: 'taskWord', help: 'task or tasks' },
  { name: 'tasksPhrase', help: 'a task, or 3 tasks' },
  { name: 'taskList', help: 'A bulleted list of the tasks' },
];

export const EMAIL_TYPES: IEmailTypeInfo[] = [
  {
    key: 'assignment',
    label: 'Task assigned',
    when: 'Sent to each assignee when a request is submitted and their tasks are created.',
    linkText: 'Open your tasks',
    placeholders: [{ name: 'assignee', help: "The assignee's name" }, ...COMMON, ...TASK_COUNT, { name: 'link', help: 'A link to your tasks' }],
  },
  {
    key: 'alsoNotify',
    label: 'Also notify copy',
    when: 'Sent to the addresses in a default task\'s Also notify field.  One email per address.',
    linkText: 'Open Smart Onboarding',
    placeholders: [...COMMON, ...TASK_COUNT, { name: 'wasWere', help: 'was or were' }, { name: 'link', help: 'A link to the app' }],
  },
  {
    key: 'announcement',
    label: 'Announcement',
    when: 'Sent to the Announcements list when a request is submitted.',
    linkText: 'Open Smart Onboarding',
    placeholders: [...COMMON, { name: 'details', help: 'The answers from the form (set under Announcements)' }, { name: 'link', help: 'A link to the app' }],
  },
  {
    key: 'allDone',
    label: 'All tasks done',
    when: 'Sent to the manager and the submitter when the last task of a request is finished.',
    linkText: 'Open Smart Onboarding',
    placeholders: [
      { name: 'name', help: "The new hire's or departing employee's name" },
      { name: 'process', help: 'Onboarding or Offboarding' },
      { name: 'processWord', help: 'onboarding or offboarding' },
      { name: 'link', help: 'A link to the app' },
    ],
  },
  {
    key: 'reassigned',
    label: 'Task reassigned',
    when: 'Sent to a person when a task is given to them from the People tab.',
    linkText: 'Open your tasks',
    placeholders: [
      { name: 'assignee', help: "The new owner's name" },
      { name: 'name', help: "The new hire's or departing employee's name" },
      { name: 'taskTitle', help: "The task's title" },
      { name: 'dueText', help: 'Ending with ", due" and the date, or nothing when there is no due date' },
      { name: 'process', help: 'Onboarding or Offboarding' },
      { name: 'processWord', help: 'onboarding or offboarding' },
      { name: 'link', help: 'A link to your tasks' },
    ],
  },
  {
    key: 'reminder',
    label: 'Overdue reminder',
    when: 'Sent by Email overdue reminders to each person with overdue tasks.  Someone with only offboarding tasks gets the Offboarding wording; everyone else gets the Onboarding wording.',
    linkText: 'Open your tasks',
    placeholders: [{ name: 'assignee', help: "The person's name" }, { name: 'processWord', help: 'onboarding, offboarding, or onboarding and offboarding' }, ...TASK_COUNT, { name: 'link', help: 'A link to your tasks' }],
  },
];

export const DEFAULT_EMAILS: Record<EmailType, Record<ProcessType, IEmailWording>> = {
  assignment: {
    Onboarding: {
      subject: '{process}: {tasksPhrase} for {name}',
      body: 'Hi {assignee},\n\n{name} is joining on {date}.  You have {taskCount} {processWord} {taskWord}:\n\n{taskList}\n\n{link} to view the details and mark them complete.',
    },
    Offboarding: {
      subject: '{process}: {tasksPhrase} for {name}',
      body: 'Hi {assignee},\n\n{name} is leaving; their last day is {date}.  You have {taskCount} {processWord} {taskWord}:\n\n{taskList}\n\n{link} to view the details and mark them complete.',
    },
  },
  alsoNotify: {
    Onboarding: {
      subject: '{process}: {tasksPhrase} for {name} (FYI)',
      body: '{name} is joining on {date}.  For your information, {taskCount} {processWord} {taskWord} {wasWere} created:\n\n{taskList}\n\n{link}',
    },
    Offboarding: {
      subject: '{process}: {tasksPhrase} for {name} (FYI)',
      body: '{name} is leaving; their last day is {date}.  For your information, {taskCount} {processWord} {taskWord} {wasWere} created:\n\n{taskList}\n\n{link}',
    },
  },
  announcement: {
    Onboarding: { subject: 'New hire: {name}', body: '{name} is joining on {date}.\n\n{details}\n\n{link}' },
    Offboarding: { subject: 'Departure: {name}', body: '{name} is leaving; their last day is {date}.\n\n{details}\n\n{link}' },
  },
  allDone: {
    Onboarding: { subject: 'All {processWord} tasks are done for {name}', body: 'Every {processWord} task for {name} is now complete.\n\n{link}' },
    Offboarding: { subject: 'All {processWord} tasks are done for {name}', body: 'Every {processWord} task for {name} is now complete.\n\n{link}' },
  },
  reassigned: {
    Onboarding: { subject: '{process}: a task for {name}', body: 'Hi {assignee},\n\nThe task {taskTitle} for {name} was assigned to you{dueText}.\n\n{link}' },
    Offboarding: { subject: '{process}: a task for {name}', body: 'Hi {assignee},\n\nThe task {taskTitle} for {name} was assigned to you{dueText}.\n\n{link}' },
  },
  reminder: {
    Onboarding: { subject: 'Overdue {processWord} {taskWord} ({taskCount})', body: 'Hi {assignee},\n\nThese {processWord} tasks are overdue:\n\n{taskList}\n\n{link} to finish them.' },
    Offboarding: { subject: 'Overdue {processWord} {taskWord} ({taskCount})', body: 'Hi {assignee},\n\nThese {processWord} tasks are overdue:\n\n{taskList}\n\n{link} to finish them.' },
  },
};

export function emailTypeInfo(type: EmailType): IEmailTypeInfo {
  return EMAIL_TYPES.filter((t) => t.key === type)[0];
}

function escapeHtml(s: string): string {
  return s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

/** The {placeholders} in a piece of text that this email type does not provide. */
export function unknownPlaceholders(text: string, type: EmailType, inSubject = false, answerNames?: string[]): string[] {
  const allowed = emailTypeInfo(type).placeholders.map((p) => p.name).filter((n) => !(inSubject && BLOCK_PLACEHOLDERS.indexOf(n) >= 0));
  const bad: string[] = [];
  const re = /\{(\w+)\}/g;
  let m: RegExpExecArray | null;
  while ((m = re.exec(text))) {
    const isAnswer = m[1].indexOf(ANSWER_PREFIX) === 0 && ANSWER_TYPES.indexOf(type) >= 0;
    // With a list of the form's questions, a misspelled answer is caught; without one, any answer name passes.
    const ok = allowed.indexOf(m[1]) >= 0 || (isAnswer && (!answerNames || answerNames.indexOf(m[1].substring(ANSWER_PREFIX.length)) >= 0));
    if (!ok && bad.indexOf('{' + m[1] + '}') < 0) bad.push('{' + m[1] + '}');
  }
  return bad;
}

/** A message for an admin if this wording cannot be saved, or '' when it is fine. */
export function validateWording(type: EmailType, wording: IEmailWording, answerNames?: string[]): string {
  if (!wording.subject.trim()) return 'The subject cannot be empty.';
  if (!wording.body.trim()) return 'The message cannot be empty.';
  if (wording.subject.length > 255) return 'The subject is too long.  Keep it under 255 characters.';
  if (wording.body.length > 20000) return 'The message is too long.';
  const badSubject = unknownPlaceholders(wording.subject, type, true, answerNames);
  if (badSubject.length > 0) return `The subject cannot use ${badSubject.join(', ')}.  Lists and links only work in the message.`;
  const badBody = unknownPlaceholders(wording.body, type, false, answerNames);
  if (badBody.length > 0) return `${badBody.join(', ')} ${badBody.length === 1 ? 'is' : 'are'} not available in this email.  Use the placeholder buttons.`;
  return '';
}

/**
 * Fills a wording in.  `text` values are plain text and get escaped; `blocks` values are HTML the app
 * built itself (a task list, a link).  A placeholder with no value is left as typed so a mistake is visible.
 */
export function renderEmail(
  wording: IEmailWording,
  text: Record<string, string>,
  blocks: Record<string, string>
): { subject: string; html: string } {
  const fill = (escaped: string): string => escaped.replace(/\{(\w+)\}/g, (m, key: string) => {
    if (Object.prototype.hasOwnProperty.call(blocks, key)) return blocks[key];
    if (Object.prototype.hasOwnProperty.call(text, key)) return escapeHtml(text[key]);
    return m;
  });
  const paragraphs = wording.body.replace(/\r\n?/g, '\n').split(/\n{2,}/);
  const html = paragraphs
    .map((p) => p.trim())
    .filter((p) => p.length > 0)
    .map((p) => {
      // A paragraph that is only a list goes out as the list, not wrapped in <p>.
      if (/^\{(taskList|details)\}$/.test(p)) return fill(p);
      const filled = fill(escapeHtml(p));
      return filled.trim() ? '<p>' + filled.replace(/\n/g, '<br>') + '</p>' : '';
    })
    .join('');
  const subject = wording.subject
    .replace(/\r?\n/g, ' ')
    .replace(/\{(\w+)\}/g, (m, key: string) => (Object.prototype.hasOwnProperty.call(text, key) ? text[key] : BLOCK_PLACEHOLDERS.indexOf(key) >= 0 ? '' : m))
    .replace(/\s+/g, ' ')
    .trim();
  return { subject, html };
}

/** Example values for the preview and the test email. */
export function sampleValues(type: EmailType, process: ProcessType, answers: { fieldName: string; label: string }[] = []): { text: Record<string, string>; blocks: Record<string, string> } {
  const off = process === 'Offboarding';
  const info = emailTypeInfo(type);
  const text: Record<string, string> = {
    assignee: 'Alex Rivera',
    name: off ? 'Jordan Lee' : 'Taylor Morgan',
    date: 'Jan 15, 2027',
    manager: 'Sam Patel',
    process,
    processWord: off ? 'offboarding' : 'onboarding',
    taskCount: '2',
    taskWord: 'tasks',
    tasksPhrase: '2 tasks',
    wasWere: 'were',
    taskTitle: off ? 'Disable accounts' : 'Set up laptop',
    dueText: ', due Jan 12, 2027',
  };
  answers.forEach((a) => { text[ANSWER_PREFIX + a.fieldName] = 'Example ' + a.label.toLowerCase(); });
  const rows = off
    ? [['Disable accounts', 'Jan 15, 2027'], ['Collect equipment', 'Jan 15, 2027']]
    : [['Set up laptop', 'Jan 8, 2027'], ['Create accounts', 'Jan 11, 2027']];
  const blocks: Record<string, string> = {
    taskList: '<ul>' + rows.map((r) => `<li><strong>${escapeHtml(r[0])}</strong> &mdash; ${escapeHtml(text.name)}, due ${escapeHtml(r[1])}</li>`).join('') + '</ul>',
    details: `<ul><li><strong>Job title:</strong> ${off ? 'Analyst' : 'Marketing Analyst'}</li><li><strong>Department:</strong> Marketing</li><li><strong>Manager:</strong> ${escapeHtml(text.manager)}</li></ul>`,
    link: `<a href="#">${escapeHtml(info.linkText)}</a>`,
  };
  return { text, blocks };
}
