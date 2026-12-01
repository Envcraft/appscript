const DAY_NAMES = ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'];
const OFF_DAY_INDICES = [0, 6]; // Sunday (0) and Saturday (6) are off days

const HEADERS = ['Date', 'Day', 'Task Name', 'Project Name', 'Notes', 'Status'];
const COLUMN_WIDTHS = [120, 60, 360, 120, 120, 120];

const STATUS_OPTIONS = [
  { label: 'Not Started', bg: '#E5E7EB' },
  { label: 'Pending',     bg: '#FEF3C7' },
  { label: 'In Progress', bg: '#DBEAFE' },
  { label: 'On Hold',     bg: '#FCE7F3' },
  { label: 'Completed',   bg: '#DCFCE7' },
  { label: 'Cancelled',   bg: '#FEE2E2' }
];

const COLORS = {
  navy: '#243B53',
  white: '#FFFFFF',
  mutedText: '#52606D',
  border: '#D9E2EC',
  weekendBg: '#F1F5F9'
};

const FONT_FAMILY = 'Roboto Mono';
const FONT_SIZE = 10;
const LISTS_SHEET_NAME = 'Lists';
const TASKS_SHEET_NAME = 'Tasks Ledger';

const NAMED_RANGES = {
  statuses: 'StatusList',
  projects: 'ProjectList'
};

const DEFAULT_PROJECTS = [
  'Automatted Dispatch',
  'Clinikio',
  'XI Members',
  'Flexscan'
];
