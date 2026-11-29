import type { DocumentBlock, DocumentPalette } from './docx';

type TemplateCategory = 'Planning' | 'Reporting' | 'Writing' | 'Operations';
export type DocumentTemplate = {
  id: string;
  name: string;
  category: TemplateCategory;
  description: string;
  palette: DocumentPalette;
  blocks: readonly DocumentBlock[];
};

const ocean = { title: '143B58', accent: '22587B', tint: 'E8F2F8', headingFont: 'Calibri', titleSize: 70 } as const;
const ink = { title: '302340', accent: '664982', tint: 'F1EBF5', headingFont: 'Georgia', titleSize: 68 } as const;
const forest = { title: '1B3D35', accent: '376454', tint: 'E8F1EA', headingFont: 'Calibri', titleSize: 70 } as const;
const rust = { title: '582D22', accent: '804638', tint: 'F7EEE6', headingFont: 'Georgia', titleSize: 66 } as const;
const slate = { title: '27344A', accent: '435675', tint: 'EAF0F7', headingFont: 'Calibri', titleSize: 66 } as const;
const plum = { title: '4C233A', accent: '834869', tint: 'F7EEF4', headingFont: 'Georgia', titleSize: 64 } as const;

export const templates: readonly DocumentTemplate[] = [
  {
    id: 'project-brief', name: 'Project brief', category: 'Planning',
    description: 'Define the outcome, scope, and milestones for a new project.', palette: ocean,
    blocks: [
      ['TemplateMeta', '[Team]   /   [Owner]   /   [Date]'],
      ['Title', 'Project brief'], ['Subtitle', '[Project name and the outcome it will deliver]'],
      ['Heading1', 'The opportunity'], ['Normal', '[Describe the problem, who it affects, and why it matters now.]'],
      ['Heading1', 'What success looks like'], ['Normal', '[Name the measurable result and how the team will verify it.]'],
      ['Heading1', 'Scope'], ['Normal', 'Included — [Deliverables and responsibilities.]'],
      ['Normal', 'Excluded — [Related work that belongs in a separate project.]'],
      ['Heading1', 'Milestones'], { widths: [52, 24, 24], rows: [['Milestone', 'Owner', 'Target date'], ['[Milestone]', '[Name]', '[Date]'], ['[Milestone]', '[Name]', '[Date]']] },
      ['Heading1', 'Risks and dependencies'], ['Normal', '[Name the first dependency, its owner, and when it affects the plan.]'],
    ],
  },
  {
    id: 'decision-memo', name: 'Decision memo', category: 'Planning',
    description: 'Make a recommendation with evidence, trade-offs, and a decision date.', palette: ink,
    blocks: [
      ['TemplateMeta', '[Decision owner]   /   [Decision date]'],
      ['Title', 'Decision memo'], ['Subtitle', '[The question that needs a decision]'],
      ['Heading1', 'Recommendation'], ['TemplateNote', '[State the proposed decision and the main reason in one sentence.]'],
      ['Heading1', 'Options considered'], { widths: [34, 33, 33], rows: [['Option', 'Benefit', 'Trade-off'], ['[Recommended option]', '[Benefit]', '[Trade-off]'], ['[Alternative]', '[Benefit]', '[Trade-off]']] },
      ['Heading1', 'Evidence'], ['Normal', '[Summarize the strongest evidence and identify what is still uncertain.]'],
      ['Heading1', 'Follow-through'], ['Normal', '[Name the next action, the person responsible, and when to revisit the decision.]'],
    ],
  },
  {
    id: 'meeting-decisions', name: 'Meeting decisions', category: 'Planning',
    description: 'Capture what was decided, who owns the actions, and what stays open.', palette: forest,
    blocks: [
      ['TemplateMeta', '[Meeting date]   /   [Attendees]'], ['Title', 'Meeting decisions'],
      ['Subtitle', '[Meeting name and purpose]'],
      ['Heading1', 'Decisions made'], ['Normal', '[Decision] — [Reason and decision owner]'],
      ['Heading1', 'Actions'], { widths: [52, 24, 24], rows: [['Action', 'Owner', 'Due'], ['[Action]', '[Name]', '[Date]'], ['[Action]', '[Name]', '[Date]']] },
      ['Heading1', 'Open questions'], ['Normal', '[Question] — [Who will resolve it and by when?]'],
      ['Heading1', 'Next meeting'], ['Normal', '[Date and the decisions or materials needed for that meeting.]'],
    ],
  },
  {
    id: 'client-proposal', name: 'Client proposal', category: 'Planning',
    description: 'Present a client’s goals, planned deliverables, pricing, and next steps.', palette: rust,
    blocks: [
      ['TemplateMeta', 'Prepared for [Client]   /   [Date]'], ['Title', 'Client proposal'], ['Subtitle', '[Engagement name]'],
      ['Heading1', 'Your goals'], ['Normal', '[Summarize the client’s objectives and the constraints that shape the work.]'],
      ['Heading1', 'Proposed work'], { widths: [33, 45, 22], rows: [['Deliverable', 'Acceptance criteria', 'Timing'], ['[Deliverable]', '[How it will be approved]', '[Date]'], ['[Deliverable]', '[How it will be approved]', '[Date]']] },
      ['Heading1', 'Fees and assumptions'], ['Normal', '[Price, billing schedule, and assumptions the estimate depends on.]'],
      ['Heading1', 'Next steps'], ['TemplateNote', '[State how to approve the work and whom to contact.]'],
    ],
  },
  {
    id: 'site-report', name: 'Site visit report', category: 'Reporting',
    description: 'Record field observations, evidence references, and follow-up actions.', palette: forest,
    blocks: [
      ['TemplateMeta', '[Site]   /   [Visit date]   /   [Author]'], ['Title', 'Site visit report'],
      ['Subtitle', '[Purpose of the visit]'], ['Heading1', 'Visit summary'],
      ['Normal', '[Areas visited, people present, conditions, and any scope limits.]'],
      ['Heading1', 'Observations'], { widths: [23, 43, 34], rows: [['Location', 'Observation', 'Evidence'], ['[Area]', '[Observed condition]', '[Photo or video filename]'], ['[Area]', '[Observed condition]', '[Photo or video filename]']] },
      ['TemplateNote', 'Use Document → Attachments to include original photos, videos, and supporting notes.'],
      ['Heading1', 'Follow-up'], ['Normal', '[Action] — [Owner] — [Due date]'],
    ],
  },
  {
    id: 'research-brief', name: 'Research brief', category: 'Reporting',
    description: 'Present a research question, findings, source notes, and uncertainty.', palette: ink,
    blocks: [
      ['TemplateMeta', '[Author]   /   [Publication date]'], ['Title', 'Research brief'], ['Subtitle', '[The research question]'],
      ['Heading1', 'Main finding'], ['TemplateNote', '[Summarize the result in a sentence a reader can understand on its own.]'],
      ['Heading1', 'Methods'], ['Normal', '[Describe data sources, how they were selected, and how you analyzed them.]'],
      ['Heading1', 'Findings'], ['Normal', '[Present each finding with the evidence needed to assess it.]'],
      ['Heading1', 'Limitations'], ['Normal', '[Distinguish observed results from inferences. Identify missing evidence.]'],
      ['Heading1', 'Sources'], ['Normal', '[Record author, date, title, and a link for each source.]'],
    ],
  },
  {
    id: 'professional-letter', name: 'Professional letter', category: 'Writing',
    description: 'Write a clear letter with formatted sender, recipient, subject, and signature.', palette: ocean,
    blocks: [
      ['Title', '[Sender name or organization]'], ['Subtitle', '[Address]   /   [Email or phone]'],
      ['TemplateMeta', '[Date]'], ['Normal', '[Recipient name]'], ['Normal', '[Recipient title and address]'],
      ['Heading1', '[Subject]'], ['Normal', 'Dear [Recipient name],'],
      ['Normal', '[State the purpose of the letter and the most important information in the opening paragraph.]'],
      ['Normal', '[Add the context needed to make a decision or respond.]'],
      ['Normal', '[Close with the requested action, a date if relevant, and your contact information.]'],
      ['Normal', 'Sincerely,'], ['Normal', '[Your name and title]'],
    ],
  },
  {
    id: 'one-page-resume', name: 'One-page résumé', category: 'Writing',
    description: 'Show accomplishments, experience, education, and skills in a simple layout.', palette: rust,
    blocks: [
      ['Title', '[Your name]'], ['Subtitle', '[Role or specialty]'], ['TemplateMeta', '[Email]   /   [Location]   /   [Portfolio link]'],
      ['Heading1', 'Profile'], ['Normal', '[Summarize your relevant experience and the work you want to do.]'],
      ['Heading1', 'Experience'], ['TemplateMeta', '[Role]   /   [Organization]   /   [Dates]'],
      ['Normal', '[Describe an accomplishment with a measurable outcome.]'],
      ['Normal', '[Describe the work you owned, who it helped, and the result.]'],
      ['TemplateMeta', '[Previous role]   /   [Organization]   /   [Dates]'],
      ['Normal', '[Give one relevant accomplishment from this role.]'],
      ['Heading1', 'Education and skills'], ['Normal', '[Degree or credential] — [Institution]'], ['Normal', '[Skills relevant to the position]'],
    ],
  },
  {
    id: 'product-launch', name: 'Product launch plan', category: 'Planning',
    description: 'Coordinate readiness, communications, and launch-day ownership.', palette: slate,
    blocks: [
      ['TemplateMeta', '[Product]   /   [Launch lead]   /   [Launch date and time zone]'],
      ['Title', 'Product launch plan'], ['Subtitle', '[Who this release serves and what will change for them]'],
      ['Heading1', 'Launch decision'], ['TemplateNote', '[State the conditions for going live and who makes the call.]'],
      ['Heading1', 'Readiness checks'],
      { widths: [32, 36, 17, 15], rows: [['Workstream', 'Evidence required', 'Owner', 'Due'], ['Product', '[Acceptance check or test link]', '[Name]', '[Date]'], ['Support', '[Prepared answers and escalation route]', '[Name]', '[Date]'], ['Communications', '[Approved announcement and channels]', '[Name]', '[Date]']] },
      ['Heading1', 'Launch sequence'], ['Normal', '[Time and zone] — [Action] — [Owner]'],
      ['Heading1', 'Monitor and respond'], ['Normal', '[Metric and threshold] — [Where to watch] — [When to pause or roll back]'],
    ],
  },
  {
    id: 'event-run-of-show', name: 'Event run of show', category: 'Planning',
    description: 'Give hosts and crew a shared schedule for live events.', palette: plum,
    blocks: [
      ['TemplateMeta', '[Event date]   /   [Venue or meeting link]   /   [Time zone]'],
      ['Title', 'Event run of show'], ['Subtitle', '[Event name and audience]'],
      ['Heading1', 'Schedule and cues'],
      { widths: [15, 34, 33, 18], rows: [['Time', 'Moment', 'Cue or handoff', 'Lead'], ['[Time]', 'Crew check-in', '[Comms channel and audio check]', '[Name]'], ['[Time]', 'Doors open', '[Check-in and accessibility arrangements]', '[Name]'], ['[Time]', 'Program starts', '[First speaker and slide cue]', '[Name]'], ['[Time]', 'Close', '[Exit, recording, and room reset]', '[Name]']] },
      ['Heading1', 'Crew contacts'], ['Normal', '[Role] — [Primary contact] — [Backup contact]'],
      ['Heading1', 'If plans change'], ['TemplateNote', '[Name the decision maker and how the crew will be notified.]'],
    ],
  },
  {
    id: 'incident-review', name: 'Incident review', category: 'Reporting',
    description: 'Document impact, the response timeline, and accountable follow-up.', palette: rust,
    blocks: [
      ['TemplateMeta', '[Incident ID]   /   [Review owner]   /   [Review date]'],
      ['Title', 'Incident review'], ['Subtitle', '[What happened and which people or systems were affected]'],
      ['Heading1', 'Impact'], ['TemplateNote', '[State the known duration, affected group, and how impact was measured.]'],
      ['Heading1', 'Timeline'],
      { widths: [19, 41, 40], rows: [['Time and zone', 'Observation or action', 'Evidence'], ['[Timestamp]', '[First detectable symptom]', '[Alert, message, or log reference]'], ['[Timestamp]', '[Recovery or mitigation]', '[Verification reference]']] },
      ['Heading1', 'Contributing factors'], ['Normal', '[Describe the conditions that made the incident possible or prolonged it.]'],
      ['Heading1', 'Follow-up actions'],
      { widths: [35, 33, 17, 15], rows: [['Action', 'How to verify', 'Owner', 'Due'], ['[Change]', '[Test or outcome]', '[Name]', '[Date]']] },
    ],
  },
  {
    id: 'evaluation-report', name: 'Program evaluation', category: 'Reporting',
    description: 'Show which outcomes a program achieved and support funding decisions.', palette: forest,
    blocks: [
      ['TemplateMeta', '[Program]   /   [Reporting period]   /   [Evaluator]'],
      ['Title', 'Program evaluation'], ['Subtitle', '[The decision this evaluation will inform]'],
      ['Heading1', 'Who the program served'], ['Normal', '[Describe the participants, delivery locations, and evaluation sample.]'],
      ['Heading1', 'Outcomes and measures'],
      { widths: [32, 18, 18, 32], rows: [['Measure', 'Baseline', 'Result', 'Source'], ['[Indicator and unit]', '[Value]', '[Value]', '[Dataset or feedback]'], ['[Indicator and unit]', '[Value]', '[Value]', '[Dataset or feedback]']] },
      ['Heading1', 'Participant experience'], ['Normal', '[Summarize a repeated theme and note which perspectives are missing.]'],
      ['Heading1', 'Recommendation'], ['TemplateNote', '[State what to continue, adapt, or end and how to check the outcome.]'],
    ],
  },
  {
    id: 'service-handoff', name: 'Service handoff', category: 'Operations',
    description: 'Transfer ownership of a service, including open work and escalation contacts.', palette: ocean,
    blocks: [
      ['TemplateMeta', '[Service or account]   /   [Effective date]   /   [Incoming owner]'],
      ['Title', 'Service handoff'], ['Subtitle', '[Responsibility being transferred and its boundaries]'],
      ['Heading1', 'Responsibility map'],
      { widths: [32, 23, 23, 22], rows: [['Responsibility', 'Primary', 'Backup', 'Next check'], ['[Task]', '[Name]', '[Name]', '[Date]'], ['[Task]', '[Name]', '[Name]', '[Date]']] },
      ['Heading1', 'Open commitments'], ['Normal', '[Commitment] — [Current state] — [Next action and due date]'],
      ['Heading1', 'Access and escalation'], ['Normal', '[Request channel] — [Approver] — [Escalation contact]'],
      ['Heading1', 'Handoff sign-off'], ['TemplateNote', '[Record who accepted ownership and what still needs confirmation.]'],
    ],
  },
  {
    id: 'new-hire-onboarding', name: 'New hire onboarding', category: 'Operations',
    description: 'Plan a new colleague’s first day, first week, and first-month milestones.', palette: forest,
    blocks: [
      ['TemplateMeta', '[New colleague]   /   [Start date]   /   [Manager and onboarding partner]'],
      ['Title', 'New hire onboarding'], ['Subtitle', '[Role, team, and what a successful first month looks like]'],
      ['Heading1', 'Before day one'], ['Normal', '[Owner] — [Equipment, account access, and welcome note] — [Due date]'],
      ['Heading1', 'First week'],
      { widths: [19, 44, 21, 16], rows: [['When', 'Activity', 'Owner', 'Status'], ['Day 1', 'Meet the team and verify access', '[Name]', '[Status]'], ['Day 2–3', 'Shadow a core workflow', '[Name]', '[Status]'], ['Day 4–5', 'Complete a small task and reflect', '[Name]', '[Status]']] },
      ['Heading1', 'First-month milestone'], ['Normal', '[Outcome] — [Support available] — [Review date]'],
      ['Heading1', 'Check-in questions'], ['TemplateNote', '[What is clear? What is blocked? Who can help next?]'],
    ],
  },
  {
    id: 'oral-history-guide', name: 'Oral history interview guide', category: 'Writing',
    description: 'Prepare an interview, record consent, and organize follow-up notes.', palette: ink,
    blocks: [
      ['TemplateMeta', '[Narrator]   /   [Interviewer]   /   [Date and location]'],
      ['Title', 'Oral history interview'], ['Subtitle', '[Interview theme, community, or collection]'],
      ['Heading1', 'Before recording'], ['TemplateNote', '[Confirm recording consent, how the interview can be used, and any agreed restrictions.]'],
      ['Heading1', 'Opening prompts'], ['Normal', 'Where would you start the story, and what was happening around you at the time?'],
      ['Heading1', 'Story prompts'], ['Normal', 'Can you describe a moment when things changed? What do you remember seeing or hearing?'],
      ['Heading1', 'Timestamps and follow-up'],
      { widths: [21, 39, 40], rows: [['Timestamp', 'Topic', 'Follow-up or permissions'], ['[Time]', '[Topic]', '[Action]'], ['[Time]', '[Topic]', '[Action]']] },
      ['Heading1', 'After the interview'], ['Normal', '[Recording filename] — [Agreed next step and contact]'],
    ],
  },
  {
    id: 'public-announcement', name: 'Public announcement', category: 'Writing',
    description: 'Draft an announcement with verified details and clear next steps for readers.', palette: slate,
    blocks: [
      ['TemplateMeta', '[Publishing organization]   /   [Publish date and time zone]'],
      ['Title', '[Announcement headline]'], ['Subtitle', '[What changes for the people reading it]'],
      ['Heading1', 'Announcement'], ['Normal', '[State what is happening, when it starts, and who is affected.]'],
      ['Heading1', 'What people need to know'], ['Normal', '[Include eligibility, dates, locations, and links readers need.]'],
      ['Heading1', 'What to do next'], ['TemplateNote', '[Give a specific action, its deadline, and where to get help.]'],
      ['Heading1', 'Contact'], ['Normal', '[Named team or person] — [Contact details and hours]'],
    ],
  },
];
