/* ==========================================================================
   Faculty PD Achievement Dashboard  |  Ajman University TLC
   Vanilla JS. Libraries: Chart.js, SheetJS (XLSX), jsPDF.
   Everything runs in the browser; no data leaves the page.

   SECTIONS
   1. Configuration (themes, badge-to-theme map, tier rules)  <- edit here
   2. Utilities
   3. File reading and row normalisation
   4. Model building and tier engine
   5. Rendering helpers
   6. Individual view
   7. College view
   8. Charts
   9. Exports (PDF, Excel, print)
   10. App wiring
   ========================================================================== */
(function () {
'use strict';

/* ==========================================================================
   1. CONFIGURATION
   ========================================================================== */

const THEMES = [
  { id: 'LD', name: 'Learning Design', short: 'Learning Design' },
  { id: 'AF', name: 'Assessment & Feedback for Learning', short: 'Assessment & Feedback' },
  { id: 'IT', name: 'Inclusive Teaching & Learner Support', short: 'Inclusive Teaching' },
  { id: 'DP', name: 'Digital Pedagogy & Information Literacy in Teaching', short: 'Digital Pedagogy' },
  { id: 'RP', name: 'Reflective Practice, Innovation & Professional Growth', short: 'Reflective Practice' }
];

/* COURSE_CATALOG: generated from the TLC Course Report (Moodle course categories).
   Row = [canonical key, course name, category code, CPD points, provider, delivery].
   Category codes: LD, AF, IT, DP, RP = the five PD themes; SP Self-Paced Courses;
   AI AI Certificate; EH Evidence Hub; ST Silver Tier Recognition. */
const COURSE_CATALOG = [
  ["dec certificate in ai for higher education", "DEC Certificate in AI for Higher Education", "AI", 0, "", "Online"],
  ["dec certificate in ai for higher education - for leaders", "DEC Certificate in AI for Higher Education - For Leaders", "AI", 0, "External", "Online"],
  ["designing ai-responsive assessments: protecting judgment, strengthening learning", "Designing AI-Responsive Assessments: Protecting Judgment, Strengthening Learning", "AF", 2, "Internal", "Face to Face"],
  ["pedagogy and assessment redesign", "Pedagogy and Assessment Redesign", "AF", 3, "Internal", "Online"],
  ["the 5-phase journey of moodle workshops", "The 5-Phase Journey of Moodle Workshops", "DP", 2, "Internal", "Online"],
  ["beyond mcqs: design moodle quizzes using multimedia", "Beyond MCQs: Design Moodle Quizzes using Multimedia", "DP", 2, "Internal", "Online"],
  ["create and grade quizzes in moodle", "Create and Grade Quizzes in Moodle", "DP", 2, "Internal", "Face to Face"],
  ["digital teaching with moodle: essential skills for new faculty", "Digital Teaching with Moodle: Essential Skills for New Faculty", "DP", 0, "", ""],
  ["emc 1 - introduction to moodle", "EMC 1 - Introduction to Moodle", "DP", 0, "Internal", "Face to Face"],
  ["emc 2 - create and manage content", "EMC 2 - Create and Manage Content", "DP", 0, "Internal", "Face to Face"],
  ["emc 3 - create assessments and quizzes", "EMC 3 - Create Assessments and Quizzes", "DP", 0, "Internal", "Face to Face"],
  ["emc 4 - manage students grades and progress", "EMC 4 - Manage Students Grades and Progress", "DP", 0, "Internal", "Face to Face"],
  ["emc 5 - create interactive activities", "EMC 5 - Create Interactive Activities", "DP", 0, "Internal", "Face to Face"],
  ["essentials of moodle certification program", "Essentials of Moodle Certification Program", "DP", 0, "Internal", "Face to Face"],
  ["essentials of moodle certification - gate", "Essentials of Moodle Certification - Gate", "DP", 0, "", ""],
  ["gemini academy for educators", "Gemini Academy for Educators", "DP", 0, "External", "Face to Face"],
  ["getting started with nearpod", "Getting Started with Nearpod", "DP", 0, "Internal", "Face to Face"],
  ["imaging-based h5p interactive content in moodle", "Imaging-Based H5P Interactive Content in Moodle", "DP", 0, "Internal", "Face to Face"],
  ["manage students grades in moodle", "Manage Students Grades in Moodle", "DP", 2, "Internal", "Face to Face"],
  ["teaching better with moodle book", "Teaching Better with Moodle Book", "DP", 2, "Internal", "Face to Face"],
  ["using nearpod to strengthen engagement in live online teaching", "Using Nearpod to Strengthen Engagement in live Online Teaching", "DP", 2, "Internal", "Online"],
  ["nearpod essentials: build your first interactive lesson", "Nearpod Essentials: Build Your First Interactive Lesson", "DP", 4, "Internal", "Face to Face"],
  ["your new teaching partner: notebook lm", "Your New Teaching Partner: Notebook LM", "DP", 2, "Internal", "Face to Face"],
  ["power up your teaching: creating impactful lessons with ms - powerpoint", "Power Up Your Teaching: Creating Impactful Lessons with MS - PowerPoint", "DP", 2, "Internal", "Face to Face"],
  ["unlocking research intelligence with scopus ai", "Unlocking Research Intelligence with Scopus AI", "DP", 1, "External", "Online"],
  ["enhancing engagement with task-segmented learning via moodle database activity", "Enhancing Engagement with Task-Segmented Learning via Moodle Database Activity", "DP", 3, "Internal", "Face to Face"],
  ["teaching effectively on zoom: practical techniques for engaging online classes", "Teaching Effectively on Zoom: Practical Techniques for Engaging Online Classes", "DP", 2, "Internal", "Online"],
  ["discipline specific certificates submission", "Discipline Specific Certificates Submission", "EH", 0, "", ""],
  ["self-paced course - certificate submission", "Self-Paced Course - Certificate Submission", "EH", 0, "", ""],
  ["silver tier evidence hub - applied teaching practice", "Silver Tier Evidence Hub - Applied Teaching Practice", "EH", 0, "Internal", "Online"],
  ["enhancing academic advising for student success workshop", "Enhancing Academic Advising for Student Success Workshop", "IT", 3, "Internal", "Face to Face"],
  ["case study teaching and writing", "Case Study Teaching and Writing", "IT", 0, "Internal", "Face to Face"],
  ["the heart of teaching", "The Heart of Teaching", "IT", 10, "External", "Online"],
  ["inclusive learning with moodle tools", "Inclusive Learning with Moodle Tools", "IT", 2, "Internal", "Face to Face"],
  ["not all barriers are visible: teaching with inclusion in mind", "Not All Barriers Are Visible: Teaching with Inclusion in Mind", "IT", 3, "Internal", "Face to Face"],
  ["embedding education for sustainable development in the curriculum", "Embedding Education for Sustainable Development in the Curriculum", "LD", 2, "External", "Online"],
  ["make employability visible to your students", "Make Employability Visible to Your Students", "LD", 0, "External", "Online"],
  ["learning battle cards", "Learning Battle Cards", "LD", 0, "External", "Face to Face"],
  ["from prompt to practice: using ai to design engaging learning materials", "From Prompt to Practice: Using AI to Design Engaging Learning Materials", "LD", 0, "Internal", "Face to Face"],
  ["creating engaging learning content using pro.play", "Creating Engaging Learning Content Using Pro.Play", "LD", 3, "External", "Face to Face"],
  ["the scalable blueprint: designing engaging learning experiences at every level", "The Scalable Blueprint: Designing Engaging Learning Experiences at Every Level", "LD", 0, "Internal", "Face to Face"],
  ["ai and the future of learning at ajman university", "AI and the Future of Learning at Ajman University", "RP", 0, "External", ""],
  ["beyond good teaching: is fellowship or senior fellowship right for you?", "Beyond Good Teaching: Is Fellowship or Senior Fellowship Right for You?", "RP", 2, "Internal", "Face to Face"],
  ["automation of workflow using claude", "Automation of Workflow using Claude", "RP", 0, "", "Face to Face"],
  ["drg briefing on a few research-related matters", "DRG Briefing on a Few Research-Related Matters", "RP", 0, "Internal", "Face to Face"],
  ["fellowship focus - cohort 2", "Fellowship Focus - Cohort 2", "RP", 0, "Internal", "Face to Face"],
  ["fellowship sprint", "Fellowship Sprint", "RP", 40, "Internal", ""],
  ["innovative teaching: engaging adult learners with active learning", "Innovative Teaching: Engaging Adult Learners with Active Learning", "RP", 0, "External", "Online"],
  ["your pathway to international teaching recognition: understanding psf 2023 and advance he fellowships", "Your Pathway to International Teaching Recognition: Understanding PSF 2023 and Advance HE Fellowships", "RP", 2, "Internal", "Online"],
  ["maximizing your research visibility with pure: faculty profile management and best practices", "Maximizing Your Research Visibility with Pure: Faculty Profile Management and Best Practices", "RP", 0, "Internal", "Online"],
  ["using the pro.play for exploring the role of ai in improving the student experience", "Using the Pro.Play for Exploring the Role of AI in Improving the Student Experience", "RP", 0, "External", "Face to Face"],
  ["measuring and showcasing research impact: leveraging scopus metrics and pure", "Measuring and Showcasing Research Impact: Leveraging Scopus Metrics and Pure", "RP", 0, "", ""],
  ["essential skills for your career development", "Essential Skills for Your Career Development", "SP", 0, "External", "Online"],
  ["introduction to teaching creative writing", "Introduction to Teaching Creative Writing", "SP", 0, "External", "Online"],
  ["digital skills: enhancing digital technology", "Digital Skills: Enhancing Digital Technology", "SP", 0, "External", "Online"],
  ["measuring what matters: transforming assessment and recognition of complex learning competencies", "Measuring What Matters: Transforming Assessment and Recognition of Complex Learning Competencies", "SP", 0, "External", "Online"],
  ["the heart of teaching: reflective practice in teaching and learning", "The Heart of Teaching: Reflective Practice in Teaching and Learning", "SP", 0, "External", "Online"],
  ["au lift", "AU LIFT", "ST", 0, "Internal", "Face to Face"],
  ["au lift - cohort 1", "AU LIFT - Cohort 1", "ST", 0, "Internal", "Face to Face"],
  ["fellowship focus - cohort 1", "Fellowship Focus - Cohort 1", "ST", 0, "Internal", "Face to Face"],
  ["fellowship focus - cohort 3", "Fellowship Focus - Cohort 3", "ST", 0, "Internal", "Face to Face"],
  ["certificate in evidence-informed digital pedagogy and ai", "Certificate in Evidence-Informed Digital Pedagogy and AI", "ST", 0, "", ""]
];
/* Category code -> theme. AI Certificate counts under Digital Pedagogy (matches the Bronze rule). */
const CATEGORY_TO_THEME = { LD: 'LD', AF: 'AF', IT: 'IT', DP: 'DP', RP: 'RP', AI: 'DP' };
const COURSE_BY_KEY = {};
const SERIES_THEME_BADGES = {
  'self-paced course - learning design': 'LD',
  'self-based course - learning design - other course': 'LD',
  'self-paced courses - assessment & feedback for learning': 'AF',
  'inclusive teaching and learner support': 'IT',
  'digital pedagogy & information literacy in teaching': 'DP',
  'reflective practice, innovation and professional growth': 'RP',
  'reflective practice, innovation and professional growth - instructor approved': 'RP'
};
const HEART_RE = /heart of teaching/;   // see the Heart of Teaching note under SESSION_WEIGHT
function setCatalog(list) {
  Object.keys(COURSE_BY_KEY).forEach(k => delete COURSE_BY_KEY[k]);
  list.forEach(c => { COURSE_BY_KEY[c[0]] = { name: c[1], cat: c[2], points: c[3], provider: c[4], delivery: c[5] }; });
  const m = Object.assign({}, SERIES_THEME_BADGES);
  list.forEach(c => { if (CATEGORY_TO_THEME[c[2]]) m[c[0]] = CATEGORY_TO_THEME[c[2]]; if (HEART_RE.test(c[0])) m[c[0]] = 'IT'; });
  return m;
}
/* Theme map: category from the Course Report, plus the theme-level series badges that carry the theme in their name. */
const DEFAULT_THEME_MAP = setCatalog(COURSE_CATALOG);

/* Tier rules (AU Faculty PD Framework). */
const RULES = {
  bronzeThemes: 3,            // engage with at least 3 themes ...
  bronzeSessionsPerTheme: 2,  // ... with at least 2 approved sessions in each
  disciplinePointsMax: 5      // not in the badge report: shown as a placeholder
};
/* BRONZE TIER ELIGIBILITY (3 themes x 2 sessions + discipline). Badge keys are canonical names (see canon()),
   themes come from the Course Report. A badge counts once however many times it was issued. */
const BRONZE_DISCIPLINE_NAME = 'Discipline Specific Certificates Submission';
const isDisciplineKey = k => /discipline[\s-]*specific\s+certificate/.test(k);
/* Some courses issue more than one session credit. Case Study Teaching and Writing carries 2 badges' worth,
   so completing it alone completes the Inclusive Teaching & Learner Support theme (2 sessions). */
const SESSION_WEIGHT = { 'case study teaching and writing': 2 };
/* The Heart of Teaching has a main badge and a Bonus Badge. Any badge whose name contains "Heart of Teaching" belongs to the
   Inclusive Teaching & Learner Support theme, and each distinct one counts as 1 badge, so a participant holding both has 2
   badges there (and that completes the theme). One badge on its own still counts as 1. */

const sessionWeight = k => SESSION_WEIGHT[k] || 1;
const BRONZE_NEED = 7; // 2 + 2 + 2 + 1 discipline badge

/* Manual Silver awards present in the Moodle report. */
/* Silver is awarded only through these badges. The AU LIFT programme issues its own Silver Tier badge, which counts the same way. */
const SILVER_AWARD_KEYS = ['silver tier engagement', 'silver tier recognition', 'au lift - silver tier engagement', 'au lift - silver tier recognition'];
/* New faculty (anyone with a badge from a "New Faculty" course offering, e.g. EMC1NewFaculty1/26) are not eligible for Bronze Tier. */
const NEWFAC_RE = /new[\s_-]*faculty/i;
const isNewFaculty = a => !!(a && a.p && a.p.newFaculty);
/* Essentials of Moodle Certificate = EMC 1-5. Completing all five awards Bronze Tier. */
const EMC_KEYS = [
  'emc 1 - introduction to moodle', 'emc 2 - create and manage content', 'emc 3 - create assessments and quizzes',
  'emc 4 - manage students grades and progress', 'emc 5 - create interactive activities'
];
const SPECIAL_BADGES = [
  { key: 'dec certificate in ai for higher education', name: 'DEC Certificate in AI for Higher Education' }
];
/* Test accounts and test badges removed on load. */
const EXCLUDE_EMAIL_DOMAINS = ['eummena.org'];
const EXCLUDE_BADGE_KEYS = ['test'];

const COLLEGE_RULES = [
  [/dentistry/i, 'College of Dentistry'],
  [/humanities/i, 'College of Humanities and Sciences'],
  [/medicine|medical/i, 'College of Medicine'],
  [/business/i, 'College of Business Administration'],
  [/engineering|eng and it|information technology/i, 'College of Engineering and Information Technology'],
  [/pharmacy/i, 'College of Pharmacy and Health Sciences'],
  [/\blaw\b/i, 'College of Law'],
  [/mass comm/i, 'College of Mass Communication'],
  [/architecture/i, 'College of Architecture, Art and Design'],
  [/research and graduate/i, 'Deanship of Research and Graduate Studies']
];
const TLC_NAME = 'Teaching & Learning Center';
const UNMAPPED_COLLEGE = 'Other (unmapped)';

const HEADER_ALIASES = {
  badge: ['name', 'badge name', 'badge'],
  email: ['email address', 'email', 'e-mail'],
  fullname: ['full name', 'fullname', 'user full name', 'faculty name'],
  date: ['date issued', 'issued', 'date'],
  criteria: ['criteria'],
  delivery: ['type of delivery', 'delivery'],
  college: ['college'],
  course: ['course short name with link', 'course short name', 'course shortname'],
  start: ['course start date', 'start date', 'course start'],
  empId: ['employee id', 'employee number', 'employee no', 'staff id', 'staff number'],
  status: ['badge status', 'status']
};

/* ==========================================================================
   2. UTILITIES
   ========================================================================== */
const $ = (s, r) => (r || document).querySelector(s);
const $$ = (s, r) => Array.from((r || document).querySelectorAll(s));
const esc = s => String(s == null ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const pct = x => Math.round(x * 100);
const MONTH_NAMES = ['january', 'february', 'march', 'april', 'may', 'june', 'july', 'august', 'september', 'october', 'november', 'december'];
const genDate = () => new Date().toLocaleDateString('en-GB', { day: '2-digit', month: 'short', year: 'numeric' });
const nz = n => (n ? n : '');   // zero counts are left blank
const BRONZE_RULE_TEXT = 'Bronze Tier = 6 + 1. Six badges come from 3 different themes (at least 2 approved badges in each), plus 1 badge for the Discipline Specific Certificate submission.';
const fmtDate = d => d ? d.toLocaleDateString('en-GB', { day: '2-digit', month: 'short', year: 'numeric' }) : 'Date not recorded';
const monthKey = d => d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0');
const monthLabel = k => { const [y, m] = k.split('-'); return new Date(+y, +m - 1, 1).toLocaleDateString('en-GB', { month: 'short', year: 'numeric' }); };
const plural = (n, a, b) => n + ' ' + (n === 1 ? a : b);
const latinOnly = s => String(s || '').replace(/[^\x20-\x7E]/g, '').replace(/\s+/g, ' ').trim();
const ucfirst = s => s.charAt(0).toUpperCase() + s.slice(1);
function safeStore(k, v) { try { if (v === undefined) return localStorage.getItem(k); localStorage.setItem(k, v); } catch (e) { return null; } return null; }
function mulberry32(a) { return function () { a |= 0; a = a + 0x6D2B79F5 | 0; let t = Math.imul(a ^ a >>> 15, 1 | a); t = t + Math.imul(t ^ t >>> 7, 61 | t) ^ t; return ((t ^ t >>> 14) >>> 0) / 4294967296; }; }

function tidyName(n) {
  const base = String(n || '').replace(/[–—]/g, '-').replace(/®/g, '').replace(/\s+/g, ' ').trim();
  // Reflective Practice, Innovation and Professional Growth: the Instructor Approved badge is a SEPARATE badge from the submission badge.
  if (/^reflective practice, innovation (and|&) professional growth\s*-\s*instructor approved( badge)?$/i.test(base)) return 'Reflective Practice, Innovation and Professional Growth - Instructor Approved';
  return String(n || '').replace(/[–—]/g, '-').replace(/®/g, '').replace(/\s+/g, ' ')
    .replace(/\s*-\s*Instructor Approved$/i, '')
    .replace(/^copy of\s+(the heart of teaching.*)$/i, '$1 - Bonus Badge')   // Moodle names the bonus badge "Copy of The Heart of Teaching"
    .trim();
}
const CANON_ALIASES = {
  'designing engaging moodle quizzes using multimedia': 'design moodle quizzes using multimedia',
  'beyond mcqs: designing engaging moodle quizzes using multimedia': 'beyond mcqs: design moodle quizzes using multimedia',
  'emc - 3 create assessments and quizzes': 'emc 3 - create assessments and quizzes',
  'emc 4 - manage student grades': 'emc 4 - manage students grades and progress',   // shorter title used by the New Faculty offering
  'emc 5 - create interactive activities - instructor approved badge': 'emc 5 - create interactive activities'   // Instructor Approved variant of EMC 5
};
function canon(n) {
  let k = tidyName(n).toLowerCase().replace(/\u2011|\u2010/g, '-');
  k = k.replace('designing engaging moodle quizzes using multimedia', 'design moodle quizzes using multimedia');
  return CANON_ALIASES[k] || k;
}
function cleanCollege(raw) {
  const s = String(raw || '').trim();
  if (!s) return 'Unassigned';
  if (/^teaching\s*(and|&)?\s*learning/i.test(s)) return TLC_NAME;
  for (const [re, name] of COLLEGE_RULES) if (re.test(s)) return name;
  return UNMAPPED_COLLEGE;
}

/* ==========================================================================
   3. FILE READING AND ROW NORMALISATION
   ========================================================================== */
function parseHtmlTable(text) {
  const doc = new DOMParser().parseFromString(text, 'text/html');
  const table = doc.querySelector('table');
  if (!table) throw new Error('No table found in the HTML file.');
  const trs = Array.from(table.querySelectorAll('tr'));
  const head = Array.from(trs[0].children).map(c => c.textContent.trim());
  return trs.slice(1).map(tr => {
    const o = {}; const cells = Array.from(tr.children);
    head.forEach((h, i) => { o[h] = cells[i] ? cells[i].textContent.replace(/\s+/g, ' ').trim() : ''; });
    return o;
  });
}
async function readRowsFromFile(file) {
  const buf = await file.arrayBuffer();
  const head = new TextDecoder().decode(new Uint8Array(buf.slice(0, 400))).trim().toLowerCase();
  if (head.startsWith('<')) return parseHtmlTable(new TextDecoder().decode(buf));
  if (typeof XLSX === 'undefined') throw new Error('The Excel library did not load. Check your connection and reload.');
  const wb = XLSX.read(buf, { type: 'array', cellDates: true });
  const ws = wb.Sheets[wb.SheetNames[0]];
  return XLSX.utils.sheet_to_json(ws, { defval: '', raw: true });
}
const cell = v => (v instanceof Date ? v : (v == null ? '' : String(v).trim()));

function normalizeRows(raw) {
  if (!raw.length) throw new Error('The file has no data rows.');
  const lk = {}; Object.keys(raw[0]).forEach(k => { lk[String(k).trim().toLowerCase()] = k; });
  const map = {};
  Object.keys(HEADER_ALIASES).forEach(f => { map[f] = HEADER_ALIASES[f].map(a => lk[a]).find(Boolean) || null; });
  if (!map.badge || !map.email) {
    throw new Error('Could not find the "Name" and "Email address" columns. Found: ' + Object.keys(raw[0]).join(', '));
  }
  return raw.map(r => {
    const o = {};
    Object.keys(map).forEach(f => { o[f] = map[f] ? cell(r[map[f]]) : ''; });
    return o;
  });
}
function parseDate(v) {
  if (v instanceof Date) return isNaN(v) ? null : v;
  if (typeof v === 'number') return new Date(Math.round((v - 25569) * 86400000));
  const s = String(v || '').trim(); if (!s) return null;
  const m = s.match(/(\d{1,2})\s+([A-Za-z]+)\s+(\d{4})(?:,?\s*(\d{1,2}):(\d{2})\s*(AM|PM)?)?/i);
  if (m) {
    const mi = MONTH_NAMES.findIndex(x => x.startsWith(m[2].slice(0, 3).toLowerCase()));
    if (mi >= 0) {
      let h = +m[4] || 0;
      if (m[6]) h = (h % 12) + (m[6].toUpperCase() === 'PM' ? 12 : 0);
      return new Date(+m[3], mi, +m[1], h, +(m[5] || 0));
    }
  }
  const d = new Date(s); return isNaN(d) ? null : d;
}

/* ==========================================================================
   4. MODEL BUILDING AND TIER ENGINE
   ========================================================================== */
const S = {
  rows: [], people: new Map(), catalog: new Map(), catalogList: [], notes: {},
  roster: new Map(), themeMap: Object.assign({}, DEFAULT_THEME_MAP),
  activeDays: 60, year: null, years: [],
  view: 'individual', selected: null, fileName: '', loaded: false,
  filters: { college: 'all', status: 'all' },
  attendance: null, attendanceFile: '',
  analyses: [], charts: {}
};

/* Years. Only 2026 for now; it has no start date so it also covers earlier badges already in the report.
   To add next year: give 2026 an end date ('2026-12-31') and append { id: '2027', from: '2027-01-01', to: null }.
   The year selector then offers both years, and each year can be viewed (and compared) separately. */
const ACADEMIC_YEARS = [
  { id: '2026', from: null, to: null }
];
const latestYear = () => ACADEMIC_YEARS[ACADEMIC_YEARS.length - 1].id;
function academicYear(d) {
  if (!d) return null;
  const t = d.getTime();
  const hit = ACADEMIC_YEARS.find(y => (!y.from || t >= new Date(y.from).getTime()) && (!y.to || t <= new Date(y.to + 'T23:59:59').getTime()));
  return hit ? hit.id : null;
}

function buildModel(rows) {
  const notes = { rowsRead: rows.length, definitions: 0, excluded: 0, duplicates: 0, unmappedColleges: new Map(), unmappedBadges: new Map(), undated: 0 };
  const people = new Map();
  const catalog = new Map();
  const nameVotes = new Map();

  const heartMain = new Map();   // email -> issuances of the main Heart of Teaching badge already read
  rows.forEach(r => {
    let rawName = String(r.badge || '').trim();
    if (!rawName) return;
    // The Heart of Teaching issues two badges per participant. When the second one carries the same title as the first
    // (instead of "Copy of ..."), it is the Bonus Badge and is counted as its own badge.
    if (/^the heart of teaching$/i.test(tidyName(rawName))) {
      const em = String(r.email || '').trim().toLowerCase();
      if (em) { const n = heartMain.get(em) || 0; heartMain.set(em, n + 1); if (n >= 1) rawName = 'Copy of ' + rawName; }
    }
    const key = canon(rawName);
    if (EXCLUDE_BADGE_KEYS.includes(key)) { if (r.email) notes.excluded++; return; }
    const status = String(r.status || '');
    // catalogue entry (definitions and issuances)
    let c = catalog.get(key);
    if (!c) { c = { key, name: tidyName(rawName), count: 0, availableRow: false, theme: null }; catalog.set(key, c); }
    if (/^available/i.test(status) && !/not available/i.test(status)) c.availableRow = true;
    const vk = key + '||' + tidyName(rawName);
    nameVotes.set(vk, (nameVotes.get(vk) || 0) + 1);

    const email = String(r.email || '').trim().toLowerCase();
    if (!email) { notes.definitions++; return; }
    if (EXCLUDE_EMAIL_DOMAINS.some(d => email.endsWith('@' + d))) { notes.excluded++; return; }

    let p = people.get(email);
    if (!p) {
      p = { email, name: String(r.fullname || '').trim() || email, collegeRaw: String(r.college || '').trim(), badges: new Map() };
      p.college = cleanCollege(p.collegeRaw);
      if (p.college === UNMAPPED_COLLEGE) notes.unmappedColleges.set(p.collegeRaw, (notes.unmappedColleges.get(p.collegeRaw) || 0) + 1);
      people.set(email, p);
    }
    // New faculty = more badges from New Faculty course offerings than EMC badges from regular offerings.
    // (Someone who completed EMC 1-4 in the regular offering and only EMC 5 in the New Faculty offering is not new faculty.)
    if (NEWFAC_RE.test(String(r.course || ''))) p.nfBadges = (p.nfBadges || 0) + 1;
    else if (/^\s*emc\s*[1-5]\b/i.test(rawName)) p.otherEmc = (p.otherEmc || 0) + 1;
    if (!p.empId && r.empId != null && String(r.empId).trim()) p.empId = String(r.empId).trim();
    const date = parseDate(r.date);
    const start = r.start ? parseDate(r.start) : null;
    if (!date) notes.undated++;
    const prev = p.badges.get(key);
    if (prev) {
      notes.duplicates++;
      if (!prev.course && r.course) prev.course = String(r.course).trim();
      if (date && (!prev.date || date < prev.date)) { prev.date = date; }
      if (start && (!prev.start || start < prev.start)) prev.start = start;
      return;
    }
    c.count++;
    p.badges.set(key, { key, name: c.name, date, delivery: String(r.delivery || '').trim(), course: String(r.course || '').trim(), start });
  });

  // best display name per badge
  const best = new Map();
  nameVotes.forEach((n, vk) => {
    const [k, nm] = vk.split('||'); const cur = best.get(k);
    if (!cur || n > cur.n) best.set(k, { n, nm });
  });
  catalog.forEach((c, k) => { if (best.has(k)) c.name = best.get(k).nm; });
  people.forEach(p => p.badges.forEach(b => { const c = catalog.get(b.key); if (c) b.name = c.name; }));

  S.people = people; S.catalog = catalog; S.notes = notes;
  applyThemeMap(); applyRoster(); computeYears();
  S.loaded = true;
}

/* Courses placed in a theme by the TLC before they appear in a Course Report. A category from the Course Report always wins:
   these entries are used only while the loaded Course Report has no theme for the badge. */
const MANUAL_THEME = {
  'ai driven strategies for personalized, engaging, and inclusive online course design in higher education': 'LD',
  'essential skills for your career development': 'RP'     // FutureLearn self-paced course; its Moodle badge carries the Reflective Practice design
};
function applyThemeMap() {
  Object.keys(MANUAL_THEME).forEach(k => { if (!THEMES.some(t => t.id === S.themeMap[k])) S.themeMap[k] = MANUAL_THEME[k]; });
  S.catalog.forEach(c => { if (HEART_RE.test(c.key)) S.themeMap[c.key] = 'IT'; });   // main and Bonus Badge of The Heart of Teaching
  S.catalog.forEach(c => { c.theme = S.themeMap[c.key] || null; });
  const un = new Map();
  S.catalog.forEach(c => { if (!c.theme && c.count > 0 && !SILVER_AWARD_KEYS.includes(c.key) && !isDisciplineKey(c.key)) un.set(c.name, c.count); });
  S.notes.unmappedBadges = un;
  S.catalogList = Array.from(S.catalog.values())
    .filter(c => c.theme && c.count > 0 && c.availableRow)
    .sort((a, b) => b.count - a.count);
}
function applyRoster() {
  S.people.forEach(p => {
    const r = S.roster.get(p.email);
    p.dept = r && r.dept ? r.dept : null;
    p.rank = r && r.rank ? r.rank : null;
    p.hire = r && r.hire ? r.hire : null;
  });
}
function computeYears() {
  S.years = ACADEMIC_YEARS.map(y => y.id);
  if (!S.years.includes(S.year)) S.year = latestYear();
}

/* ---- tier evaluation for one person over a set of badges ---- */
/* Bronze (AU Faculty PD Framework): engage with at least 3 competency themes, with at least 2 approved
   sessions (unique badges) in each selected theme, plus the discipline-specific requirement (up to 5 points,
   evidenced by the Discipline Specific Certificates Submission badge). Progress = 2 + 2 + 2 + 1 = 7. */
function bronzeCheck(keys, hasDisciplineBadge) {
  const need = RULES.bronzeSessionsPerTheme;
  const themeCounts = {}; THEMES.forEach(t => { themeCounts[t.id] = 0; });
  keys.forEach(k => { const t = S.themeMap[k]; if (t && themeCounts[t] !== undefined) themeCounts[t] += sessionWeight(k); });
  let disciplineCount = 0; keys.forEach(k => { if (isDisciplineKey(k)) disciplineCount++; });
  const ranked = THEMES.map((t, i) => ({ id: t.id, name: t.name, short: t.short, count: themeCounts[t.id], i }))
    .sort((a, b) => b.count - a.count || a.i - b.i);
  const slots = ranked.slice(0, RULES.bronzeThemes);          // the three strongest themes are the "selected" ones
  const shown = ranked.filter(t => t.count > 0);               // themes with no badges are never displayed
  const themesMet = ranked.filter(t => t.count >= need).length;
  const themePts = slots.reduce((n, t) => n + Math.min(t.count, need), 0);   // out of 6
  const discPts = hasDisciplineBadge ? 1 : 0;                                   // out of 1
  const totalBronzeProgress = themePts + discPts;
  const bronzeEligible = themesMet >= RULES.bronzeThemes && hasDisciplineBadge === true;
  const missing = [];
  if (themesMet < RULES.bronzeThemes) {
    const left = RULES.bronzeThemes - themesMet;
    missing.push(themesMet ? `Themes: ${themesMet} of ${RULES.bronzeThemes} complete (${need} approved sessions each); ${left} more needed` : `Themes: complete ${need} approved sessions in each of ${RULES.bronzeThemes} different themes`);
    const partial = ranked.filter(t => t.count > 0 && t.count < need).slice(0, left);
    partial.forEach(t => missing.push(`${t.short}: ${t.count} of ${need} sessions (${need - t.count} more needed)`));
    const rest = left - partial.length;
    if (rest > 0) missing.push(`${rest} more theme${rest > 1 ? 's' : ''} with ${need} approved sessions each`);
  }
  if (!hasDisciplineBadge) missing.push(`Discipline Specific Certificate submission: 1 required (not yet submitted)`);
  return { themeCounts, ranked, slots, shown, themesMet, themePts, discPts, disciplineCount, hasDisciplineBadge, totalBronzeProgress, bronzeEligible, missing };
}

function evaluate(p, badgeList) {
  const badges = badgeList.slice().sort((a, b) => (a.date ? a.date.getTime() : 0) - (b.date ? b.date.getTime() : 0));
  const keys = new Set(badges.map(b => b.key));
  const themes = THEMES.map(t => ({ id: t.id, name: t.name, short: t.short, badges: [], count: 0, done: false }));
  const themeById = {}; themes.forEach(t => { themeById[t.id] = t; });
  const unmapped = [];
  badges.forEach(b => {
    const tid = S.themeMap[b.key];
    if (tid && themeById[tid]) themeById[tid].badges.push(b); else if (!SILVER_AWARD_KEYS.includes(b.key) && !isDisciplineKey(b.key)) unmapped.push(b);
  });
  themes.forEach(t => { t.count = t.badges.reduce((n, b) => n + sessionWeight(b.key), 0); t.done = t.count >= RULES.bronzeSessionsPerTheme; });

  // Essentials of Moodle Certificate (EMC 1-5): completing all five awards Bronze directly
  const emcHave = EMC_KEYS.filter(k => keys.has(k));
  const emcDone = emcHave.length === EMC_KEYS.length;
  const emcDate = emcDone ? badges.filter(b => EMC_KEYS.includes(b.key)).map(b => b.date).filter(Boolean).sort((a, b) => b - a)[0] || null : null;
  // Bronze: 3 themes x 2 sessions + discipline (unique badges only; keys is already de-duplicated)
  const bc = bronzeCheck(keys, badges.some(b => isDisciplineKey(b.key)));
  let bronzeDate = null;
  if (bc.bronzeEligible) { // replay in date order to find the day the last requirement was met
    const seen = new Set(); let disc = false;
    for (const b of badges) {
      seen.add(b.key); if (isDisciplineKey(b.key)) disc = true;
      if (bronzeCheck(seen, disc).bronzeEligible) { bronzeDate = b.date; break; }
    }
  }
  const bronze = Object.assign({ need: BRONZE_NEED, pts: bc.totalBronzeProgress, progress: bc.totalBronzeProgress / BRONZE_NEED, earned: bc.bronzeEligible, eligible: bc.bronzeEligible, date: bronzeDate, via: bc.bronzeEligible ? 'criteria' : null }, bc);
  if (emcDone) {   // EMC 1-5 complete = Bronze, even when the theme and discipline route is not finished
    const viaCriteria = bc.bronzeEligible;
    Object.assign(bronze, { earned: true, eligible: true, bronzeEligible: true, via: viaCriteria ? 'criteria+emc' : 'emc', pts: BRONZE_NEED, totalBronzeProgress: BRONZE_NEED, themePts: 6, discPts: 1, progress: 1, missing: [] });
    bronze.date = [bronzeDate, emcDate].filter(Boolean).sort((x, y) => x - y)[0] || null;
  }

  if (p.newFaculty) {   // new faculty members are not eligible for Bronze Tier, whatever badges they hold
    Object.assign(bronze, { earned: false, eligible: false, bronzeEligible: false, via: null, pts: 0, totalBronzeProgress: 0, themePts: 0, discPts: 0, progress: 0, missing: [], date: null, notEligible: true });
  }

  // Silver
  const awardBadges = badges.filter(b => SILVER_AWARD_KEYS.includes(b.key));
  const silverVia = awardBadges.length ? 'award' : null;
  const silverDates = [awardBadges.map(b => b.date).filter(Boolean).sort((a, b) => a - b)[0]].filter(Boolean).sort((a, b) => a - b);
  const silverEarned = !!silverVia;
  const silverProg = silverEarned ? 1 : bronze.progress * 0.5;
  const silver = { earned: silverEarned, via: silverVia, progress: silverProg, emcHave: emcHave.length, emcMissing: EMC_KEYS.filter(k => !keys.has(k)), date: silverDates[0] || null };

  // Confirmed Silver achievers are not shown Bronze missing requirements anywhere.
  if (silverEarned && !bronze.earned) { bronze.missing = []; bronze.silverConfirmed = true; }
  const status = (t, lockedWhen) => t.earned ? 'earned' : (lockedWhen || t.progress <= 0 ? 'locked' : 'progress');
  bronze.status = status(bronze);
  silver.status = status(silver);

  const tier = silverEarned ? 'silver' : bronze.earned ? 'bronze' : 'none';
  const dated = badges.filter(b => b.date);
  return {
    p, badges, themes, unmapped, bronze, silver, tier,
    tierRank: { none: 0, bronze: 1, silver: 2 }[tier],
    progress: silverEarned ? 1 : bronze.progress * 0.5,
    totalCourses: badges.filter(b => !SILVER_AWARD_KEYS.includes(b.key) && !isDisciplineKey(b.key)).reduce((n, b) => n + sessionWeight(b.key), 0),
    lastDate: dated.length ? dated[dated.length - 1].date : null,
    firstDate: dated.length ? dated[0].date : null
  };
}

function runAnalyses() {
  const out = [];
  const nfRoster = nfEmailSet();
  S.people.forEach(p => {
    p.newFaculty = (p.nfBadges || 0) > (p.otherEmc || 0) || nfRoster.has(p.email);
    let list = Array.from(p.badges.values());
    list = list.filter(b => b.date ? academicYear(b.date) === S.year : S.year === latestYear());   // undated badges sit in the latest year
    if (!list.length) return;
    out.push(evaluate(p, list));
  });
  S.analyses = out;
  S.maxDate = out.reduce((m, a) => (a.lastDate && (!m || a.lastDate > m) ? a.lastDate : m), null);
  out.forEach(a => {
    a.active = !!(a.lastDate && S.maxDate && (S.maxDate - a.lastDate) / 86400000 <= S.activeDays);
  });
}

/* ---- aggregations ---- */
const countTiers = list => list.reduce((c, a) => { c[a.tier]++; return c; }, { none: 0, bronze: 0, silver: 0 });
function groupBy(list, fn) {
  const m = new Map();
  list.forEach(a => { const k = fn(a); if (!m.has(k)) m.set(k, []); m.get(k).push(a); });
  return Array.from(m, ([name, items]) => {
    const t = countTiers(items); const n = items.length;
    return {
      name, items, n, tiers: t, bronzePlus: n - t.none, silverPlus: t.silver,
      rate: n ? (n - t.none) / n : 0, avgPts: n ? items.reduce((s, a) => s + a.bronze.totalBronzeProgress, 0) / n : 0, avg: n ? items.reduce((s, a) => s + a.progress, 0) / n : 0,
      active: items.filter(a => a.active).length
    };
  });
}
/* Participation month: the course start date, taken from the Course Report (matched on the course short name), then from the
   Badge Report's own start-date column. If neither gives a date in the report year (blank, or a typing error such as 2035),
   the badge issue date is used instead. */
const courseKey = c => String(c || '').replace(/\s+/g, '').toLowerCase();
const inYear = d => d && d.getFullYear() === +S.year ? d : null;
const participationDate = b => inYear(S.courseStarts && S.courseStarts[courseKey(b.course)]) || inYear(b.start) || b.date || null;
/* ---- Attendance report: sessions actually attended (status P). Used for participation only; tiers are unchanged. ---- */
const attDate = r => inYear(r.start) || inYear(r.session) || null;
/* Attendance rows in scope for a faculty list: everyone in the list, plus attendees with no badge yet when the
   College filter matches their college (only when the Status filter is "all"). */
function attendanceScope(list) {
  if (!S.attendance) return [];
  const emails = new Set(list.map(a => a.p.email));
  const col = S.filters.college, all = S.filters.status === 'all';
  return S.attendance.rows.filter(r => attDate(r) && (emails.has(r.email) || (all && !S.people.has(r.email) && (col === 'all' || r.collegeClean === col))));
}
function attendanceSummary(list) {
  const rows = attendanceScope(list); const who = new Set(rows.map(r => r.email)); const inList = new Set(list.map(a => a.p.email));
  const inReport = Array.from(who).filter(e => inList.has(e)).length;
  return { total: who.size, inReport, noBadge: who.size - inReport, sessions: rows.length };
}
function monthRange(list) {
  const ds = []; list.forEach(a => a.badges.forEach(b => { const d = participationDate(b); if (d) ds.push(d); }));
  attendanceScope(list).forEach(r => ds.push(attDate(r)));
  const y0 = /^\d{4}$/.test(String(S.year)) ? +S.year : (ds.length ? new Date(Math.min.apply(null, ds)).getFullYear() : new Date().getFullYear());
  const lo = new Date(y0, 0, 1);                                  // always from January of the report year
  const hi = ds.length ? new Date(Math.max.apply(null, ds)) : lo;
  const out = []; let y = lo.getFullYear(), m = 0;
  while (y < hi.getFullYear() || (y === hi.getFullYear() && m <= hi.getMonth())) {
    out.push(y + '-' + String(m + 1).padStart(2, '0')); m++; if (m > 11) { m = 0; y++; }
  }
  return out;
}
function monthlyStats(list) {
  const months = monthRange(list); const idx = {}; months.forEach((k, i) => { idx[k] = i; });
  const issued = months.map(() => 0), faculty = months.map(() => new Set());
  list.forEach(a => a.badges.forEach(b => { const d = participationDate(b); if (d) { const i = idx[monthKey(d)]; if (i !== undefined) { issued[i]++; faculty[i].add(a.p.email); } } }));
  let attendees = null;
  if (S.attendance) { const sets = months.map(() => new Set()); attendanceScope(list).forEach(r => { const k = idx[monthKey(attDate(r))]; if (k !== undefined) sets[k].add(r.email); }); attendees = sets.map(x => x.size); }
  let sessions = null;
  if (S.attendance) { sessions = months.map(() => 0); attendanceScope(list).forEach(r => { const k = idx[monthKey(attDate(r))]; if (k !== undefined) sessions[k]++; }); }
  return { months, issued, faculty: faculty.map(s => s.size), attendees, sessions };
}
const tierName = t => ({ none: 'No tier yet', bronze: 'Bronze', silver: 'Silver' }[t]);
const hasRoster = () => S.roster.size > 0;

/* ---- individual guidance ---- */
function suggestions(a) {
  const owned = new Set(a.badges.map(b => b.key));
  const gain = 1 / BRONZE_NEED; const picks = [];
  const need = RULES.bronzeSessionsPerTheme;
  a.bronze.slots.forEach(t => {
    if (t.count >= need) return;
    const cands = Object.keys(S.themeMap).filter(k => S.themeMap[k] === t.id && !owned.has(k) && (COURSE_BY_KEY[k] || (S.catalog.get(k) || {}).count))
      .sort((x, y) => ((S.catalog.get(y) || {}).count || 0) - ((S.catalog.get(x) || {}).count || 0));
    cands.slice(0, need - t.count).forEach(k => picks.push({ badge: { key: k, name: (COURSE_BY_KEY[k] || S.catalog.get(k) || {}).name || k }, theme: { id: t.id, short: t.short }, gain }));
  });
  if (!a.bronze.hasDisciplineBadge) picks.push({ badge: { key: 'discipline', name: BRONZE_DISCIPLINE_NAME }, theme: { id: null, short: 'Discipline requirement' }, gain });
  return { picks, needs: [], remaining: a.bronze.need - a.bronze.pts };
}
function bronzeMissing(a) {
  return a.bronze.missing.map(text => ({ text }));
}
function bronzeStatusHtml(a) {
  if (a.silver.earned && !a.bronze.earned) return '<span class="chip locked" title="Silver Tier achieved, so Bronze requirements do not apply">N/A</span>';
  if (a.bronze.notEligible) return '<span class="chip locked" title="New faculty members are not eligible for Bronze Tier">New faculty</span>';
  if (a.bronze.bronzeEligible) return '<span class="chip earned"' + (a.bronze.via === 'emc' ? ' title="Earned by completing EMC 1-5"' : '') + '>Eligible \u2705</span>';
  const tip = 'Missing: ' + a.bronze.missing.join('; ');
  return `<span class="chip progress" tabindex="0" title="${esc(tip)}" aria-label="Not Yet Eligible. ${esc(tip)}">Not Yet Eligible</span>`;
}
const bronzeProgressText = a => a.bronze.totalBronzeProgress + '/' + BRONZE_NEED;
const bronzeBreakdown = a => `${a.bronze.themePts}/6 + ${a.bronze.discPts}/1`;                       // themes + discipline
const bronzeProgressFull = a => `${bronzeProgressText(a)} (${bronzeBreakdown(a)})`;
function silverMissing(a) {
  const items = [];
  if (a.silver.earned) return items;
  if (!a.bronze.earned && !a.bronze.notEligible) items.push({ text: 'Complete Bronze first (see above)' });
  items.push({ text: 'Application example and reflective statement, submitted to the TLC (awarded as the Silver Tier badge)', pending: true });
  return items;
}
/* ==========================================================================
   5. RENDERING HELPERS
   ========================================================================== */
function themeColor(id) { return `var(--theme-${THEMES.findIndex(t => t.id === id) + 1})`; }
function tierColor(t) { return `var(--tier-${t})`; }

function ring(p, color, label, text) {
  const r = 40, c = 2 * Math.PI * r, v = Math.max(0, Math.min(1, p));
  return `<svg class="ring" viewBox="0 0 100 100" role="img" aria-label="${esc(label)}${text ? ': ' + esc(text) : ''}">
    <circle class="ring-bg" cx="50" cy="50" r="${r}"></circle>
    <circle class="ring-fg" cx="50" cy="50" r="${r}" stroke="${color}" stroke-dasharray="${c.toFixed(2)}" stroke-dashoffset="${(c * (1 - v)).toFixed(2)}" transform="rotate(-90 50 50)"></circle>
    <text class="ring-text" x="50" y="57">${esc(text || '')}</text></svg>`;
}
function bar(p, color, label) {
  return `<div class="bar" role="progressbar" aria-valuemin="0" aria-valuemax="100" aria-valuetext="${esc(label)}" aria-valuenow="${pct(p)}" aria-label="${esc(label)}"><span style="width:${pct(p)}%;background:${color}"></span></div>`;
}
function medal(color, locked) {
  const c = locked ? 'var(--tier-none)' : color;
  return `<svg viewBox="0 0 64 64" aria-hidden="true" focusable="false">
    <path d="M20 4h10l4 18H24z" fill="${c}" opacity=".55"></path><path d="M44 4H34l-4 18h10z" fill="${c}" opacity=".85"></path>
    <circle cx="32" cy="40" r="19" fill="${c}"></circle><circle cx="32" cy="40" r="13" fill="none" stroke="var(--surface)" stroke-width="2.5" opacity=".8"></circle>
    ${locked ? '<rect x="26" y="38" width="12" height="9" rx="2" fill="var(--surface)"></rect><path d="M28.5 38v-3a3.5 3.5 0 0 1 7 0v3" fill="none" stroke="var(--surface)" stroke-width="2.4"></path>'
      : '<path d="M24 40l5.5 5.5L41 34" fill="none" stroke="var(--surface)" stroke-width="3.4" stroke-linecap="round" stroke-linejoin="round"></path>'}</svg>`;
}
const chip = (status, text) => `<span class="chip ${status}">${esc(text || ({ earned: 'Earned', progress: 'In progress', locked: 'Locked' }[status]))}</span>`;
const kpi = (label, value, sub, cls) => `<div class="card kpi ${cls || ''}"><span class="label">${esc(label)}</span><span class="value">${esc(value)}</span>${sub ? `<span class="sub">${esc(sub)}</span>` : ''}</div>`;
function table(cols, rows, opts) {
  opts = opts || {};
  return `<div class="table-wrap"><table class="data">${opts.caption ? `<caption>${esc(opts.caption)}</caption>` : ''}<thead><tr>${cols.map(c => `<th scope="col" class="${c.num ? 'num' : ''}">${esc(c.h)}</th>`).join('')}</tr></thead><tbody>${rows.map(r => `<tr>${r.map((v, i) => `<td class="${cols[i].num ? 'num' : ''}"${cols[i].dir ? ' dir="auto"' : ''}>${v}</td>`).join('')}</tr>`).join('')}</tbody></table></div>`;
}
function setStatus(msg, isError) {
  const el = $('#status'); el.textContent = msg || ''; el.classList.toggle('error', !!isError);
}
function initials(name) {
  const words = latinOnly(name).replace(/^(dr|prof|professor|mr|mrs|ms|eng)\.?\s+/i, '').split(' ').filter(Boolean);
  return ((words[0] || '?')[0] + (words.length > 1 ? words[words.length - 1][0] : '')).toUpperCase();
}
function passFilter(a, college, status) {
  if (college && college !== 'all' && a.p.college !== college) return false;
  if (status === 'bronzeDone') return !!a.bronze.earned;                                     // Bronze requirements met (any tier)
  if (status === 'newFaculty') return !!a.p.newFaculty;
  if (status === 'none' && a.p.newFaculty && a.tier === 'none') return false;                  // new faculty are not 'in progress' for Bronze
  if (status === 'bronzeProgress') return !a.bronze.earned && a.bronze.totalBronzeProgress > 0;   // started Bronze, not yet met
  if (status && status !== 'all' && a.tier !== status) return false;
  return true;
}

/* ==========================================================================
   6. INDIVIDUAL VIEW
   ========================================================================== */
function renderSearchResults() {
  const q = $('#q').value.trim().toLowerCase();
  const ul = $('#results'); ul.innerHTML = '';
  if (!q || !S.loaded) return;
  const hits = Array.from(S.people.values()).filter(p => p.name.toLowerCase().includes(q) || p.email.includes(q)).slice(0, 8);
  if (!hits.length) { ul.innerHTML = '<li class="placeholder">No faculty match that name or email.</li>'; return; }
  ul.innerHTML = hits.map(p => `<li><button type="button" data-email="${esc(p.email)}"><strong dir="auto">${esc(p.name)}</strong><span class="sub">${esc(p.email)}</span><span class="sub">${esc(p.college)}</span></button></li>`).join('');
}
function selectPerson(email) {
  S.selected = email; $('#results').innerHTML = ''; renderIndividual();
  const h = $('#ind-content h2'); if (h) { h.setAttribute('tabindex', '-1'); h.focus({ preventScroll: false }); }
}

function sessionsCard(a) {
  if (!S.attendance) return '';
  const rows = (S.attendance.byEmail.get(a.p.email) || []).filter(attDate).slice().sort((x, y) => (x.session || x.start) - (y.session || y.start));
  const body = rows.length ? table([{ h: 'Session / course', dir: 1 }, { h: 'Category' }, { h: 'Date' }], rows.map(r => [esc(r.course), esc(r.category), fmtDate(r.session || r.start)]), { caption: 'Sessions attended' }) : '<p class="muted">No attended sessions are recorded for this faculty member in this year.</p>';
  return `<div class="card" style="margin-bottom:16px"><h2>Sessions attended${rows.length ? ' (' + rows.length + ')' : ''}</h2>${body}<p class="small muted">From the Attendance Report. Attendance shows participation only and does not change Bronze or Silver progress.</p></div>`;
}
function renderIndividual() {
  const root = $('#ind-content');
  if (!S.selected) {
    root.innerHTML = `<div class="card"><h2>Find a faculty member</h2><p class="muted">Type a name or email above. ${plural(S.people.size, 'faculty member', 'faculty members')} in the loaded report.</p></div>`;
    return;
  }
  const a = S.analyses.find(x => x.p.email === S.selected);
  const person = S.people.get(S.selected);
  if (!a) {
    root.innerHTML = `<div class="card"><h2 dir="auto">${esc(person ? person.name : S.selected)}</h2><p class="muted">No badges recorded in year ${esc(S.year)}. Choose another year if more are configured.`;
    return;
  }
  const p = a.p; const sug = suggestions(a);
  const earnedTiers = ['bronze', 'silver'].filter(t => a[t].earned).length;

  const tierCard = (t, label, sub) => `
    <div class="card tier-card">${ring(a[t].progress, tierColor(t), label + ' progress', t === 'bronze' ? bronzeProgressText(a) : (a.silver.earned ? '1/1' : '0/1'))}
      <div><h3>${label} ${chip(a[t].status)}</h3>
        ${bar(a[t].progress, tierColor(t), label + ' progress')}
        <p class="small muted">${esc(sub)}</p></div></div>`;
  const bronzeSub = a.bronze.notEligible ? 'New faculty members are not eligible for Bronze Tier.' : a.bronze.earned
    ? (a.bronze.via === 'emc' ? 'Bronze Tier earned by completing all five Essentials of Moodle Certificate courses (EMC 1-5).' : `Bronze Progress ${bronzeProgressFull(a)}. All requirements met.`)
    : `Bronze Progress ${bronzeProgressFull(a)}: 6 badges from 3 themes (${a.bronze.shown.slice(0, 3).map(t => t.short + ' ' + Math.min(t.count, 2) + '/2').join(', ') || 'none started'}) + 1 Discipline Specific Certificate submission badge (${a.bronze.hasDisciplineBadge ? 'done' : 'pending'}).`;
  const silverSub = a.silver.earned ? 'Silver Tier badge awarded.'
    : (a.bronze.notEligible ? 'Silver is awarded by the TLC through the Silver Tier badge.' : a.bronze.earned ? 'Bronze earned. Silver needs the application example and reflective statement (not in the report).' : `Bronze first (${bronzeProgressText(a)} done), then the application example and reflective statement.`);

  // gallery
  const special = SPECIAL_BADGES.map(sb => {
    const own = a.badges.find(b => b.key === sb.key);
    return { name: sb.name, status: own ? 'earned' : 'locked', date: own && own.date };
  });
  const emcStatus = a.silver.emcHave === 5 ? 'earned' : a.silver.emcHave > 0 ? 'progress' : 'locked';
  special.push({ name: 'Essentials of Moodle Certificate', status: emcStatus, extra: a.silver.emcHave ? `${a.silver.emcHave} of 5 courses` : '' });
  const tileTier = (t, label) => `<div class="badge-tile ${a[t].status === 'locked' ? 'locked' : ''}">${medal(tierColor(t), a[t].status === 'locked')}<span class="name">${label}</span>${chip(a[t].status)}<span class="meta">${a[t].earned ? fmtDate(a[t].date) : (a[t].status === 'progress' ? (t === 'bronze' ? bronzeProgressText(a) + ' requirements' : 'Evidence pending') : 'Not started')}</span></div>`;
  const tileSpecial = s => `<div class="badge-tile ${s.status === 'locked' ? 'locked' : ''}">${medal('var(--accent)', s.status === 'locked')}<span class="name">${esc(s.name)}</span>${chip(s.status)}<span class="meta">${s.extra ? esc(s.extra) : (s.date ? fmtDate(s.date) : '')}</span></div>`;
  const tileTheme = t => {
    const st = t.done ? 'earned' : 'progress';
    return `<div class="badge-tile ${st === 'locked' ? 'locked' : ''}">${medal(themeColor(t.id), st === 'locked')}<span class="name">${esc(t.short)}</span>${chip(st)}<span class="meta">${Math.min(t.count, RULES.bronzeSessionsPerTheme)} of ${RULES.bronzeSessionsPerTheme} sessions</span></div>`;
  };

  // completed
  const completed = a.themes.filter(t => t.badges.length).map(t => `
    <div class="group-title"><span class="dot" style="background:${themeColor(t.id)}"></span>${esc(t.name)} <span class="chip ${t.done ? 'earned' : 'progress'}">${t.count}/${RULES.bronzeSessionsPerTheme}</span></div>
    <ul class="checklist">${t.badges.map(b => `<li><span class="mark done" aria-hidden="true">&#10003;</span><span>${esc(b.name)}<br><span class="small muted">${fmtDate(b.date)}${b.delivery ? ' &middot; ' + esc(b.delivery) : ''}</span></span></li>`).join('')}</ul>`).join('');
  const awards = a.badges.filter(b => SILVER_AWARD_KEYS.includes(b.key) || isDisciplineKey(b.key));
  const other = a.unmapped;
  const completedHtml = (completed || '') +
    (awards.length ? `<div class="group-title">Tier awards and discipline requirement</div><ul class="checklist">${awards.map(b => `<li><span class="mark done" aria-hidden="true">&#10003;</span><span>${esc(b.name)}<br><span class="small muted">${fmtDate(b.date)}</span></span></li>`).join('')}</ul>` : '') +
    (other.length ? `<div class="group-title">Not yet assigned to a theme</div><ul class="checklist">${other.map(b => `<li><span class="mark done" aria-hidden="true">&#10003;</span><span>${esc(b.name)}<br><span class="small muted">${fmtDate(b.date)}</span></span></li>`).join('')}</ul>` : '') || '<p class="muted">No completed activities yet.</p>';

  // missing & gap
  const mk = (label, items) => items.length ? `<div class="group-title">${label}</div><ul class="checklist">${items.map(i => `<li><span class="mark todo" aria-hidden="true">&#9675;</span><span>${esc(i.text)}${i.pending ? ' <span class="chip pending">Not in report</span>' : ''}</span></li>`).join('')}</ul>` : '';
  const bm = bronzeMissing(a);
  const sm = silverMissing(a);
  const missingHtml = mk('Bronze', bm) + mk('Silver', sm);
  const gapCard = (label, t, items, lead) => `<div class="card"><h3>${label} ${chip(a[t].status)}</h3><p class="lead" style="font-size:1.05rem;font-weight:600">${esc(lead)}</p><ul class="small" style="margin:.3rem 0 0 1.1rem;padding:0">${items.map(i => `<li>${esc(i.text)}${i.pending ? ' (not in report)' : ''}</li>`).join('') || '<li>Nothing outstanding.</li>'}</ul></div>`;
  const bLead = a.bronze.notEligible ? 'Not eligible (new faculty)' : a.bronze.earned ? 'Bronze requirements met' : `${plural(sug.remaining, 'requirement', 'requirements')} to go (${bronzeBreakdown(a)})`;
  const sLead = a.silver.earned ? 'Awarded' : (a.bronze.earned ? 'Evidence needed' : 'Bronze + evidence needed');

  // advisor
  const adv = [];
  const names = sug.picks.slice(0, 3).map(x => x.badge.name);
  if (a.bronze.notEligible) {
    adv.push('<p class="lead">New faculty members are not eligible for Bronze Tier.</p>');
    adv.push('<p class="small muted">Your activities are recorded in this report. Please contact the Teaching &amp; Learning Center (tlc@ajman.ac.ae) if you have questions about your professional development pathway.</p>');
  } else if (!a.bronze.earned) {
    adv.push(`<p class="lead">You are ${plural(sug.remaining, 'activity', 'activities')} away from achieving Bronze Tier.</p>`);
    if (names.length) {
      adv.push(`<p>${names.length > 1 ? 'Complete ' + names.slice(0, -1).map(esc).join(', ') + ' and ' + esc(names[names.length - 1]) : 'Complete ' + esc(names[0])} to close the gap.</p>`);
      adv.push(`<p class="small muted">Each item adds 1 of the ${BRONZE_NEED} Bronze requirements.</p>`);
      adv.push(`<ul>${sug.picks.slice(0, 5).map(x => `<li>${esc(x.badge.name)} <span class="chip theme"><span class="dot" style="background:var(--primary)"></span>${esc(x.theme.short)}</span> <span class="small muted">+1 requirement</span></li>`).join('')}</ul>`);
    } else {
      adv.push('<p>No outstanding Bronze items were found. Check the TLC catalogue.</p>');
    }
    if (a.silver.emcHave > 0) adv.push(`<p class="small">Another route: complete all five Essentials of Moodle courses (${a.silver.emcHave} of 5 done) to earn Bronze Tier directly.</p>`);
  } else if (!a.silver.earned) {
    adv.push('<p class="lead">Bronze Tier requirements met. Silver is next.</p>');
    adv.push('<p>Submit your application example and reflective statement to the TLC (tlc@ajman.ac.ae).</p>');
  } else {
    adv.push('<p class="lead">Silver Tier achieved. Thank you for your contribution.</p>');
  }

  // timeline
  const events = a.badges.map(b => ({ date: b.date, title: b.name, sub: (S.themeMap[b.key] ? THEMES.find(t => t.id === S.themeMap[b.key]).short : (SILVER_AWARD_KEYS.includes(b.key) ? 'Tier award' : (isDisciplineKey(b.key) ? 'Discipline requirement' : 'Unassigned theme'))) + (b.delivery ? ' · ' + b.delivery : '') }));
  if (a.bronze.earned) events.push({ date: a.bronze.date, title: 'Bronze Tier requirement met', sub: 'Milestone', ms: true });
  if (a.silver.earned) events.push({ date: a.silver.date, title: 'Silver Tier achieved', sub: 'Milestone', ms: true });
  events.sort((x, y) => (x.date ? x.date.getTime() : 0) - (y.date ? y.date.getTime() : 0) || (x.ms ? 1 : 0) - (y.ms ? 1 : 0));
  const timeline = `<ol class="timeline">${events.map(e => `<li class="${e.ms ? 'milestone' : ''}"><time datetime="${e.date ? e.date.toISOString().slice(0, 10) : ''}">${fmtDate(e.date)}</time><span class="t">${esc(e.title)}</span><span class="small muted">${esc(e.sub)}</span></li>`).join('')}</ol>`;

  root.innerHTML = `
    <div class="card profile" style="margin-bottom:16px">
      <div class="avatar" aria-hidden="true">${esc(initials(p.name))}</div>
      <div><h2 dir="auto">${esc(p.name)}</h2>
        <dl><dt>Email</dt><dd>${esc(p.email)}</dd><dt>College</dt><dd>${esc(p.college)}</dd><dt>Report generated</dt><dd>${genDate()}</dd>
        ${p.rank ? `<dt>Rank</dt><dd>${esc(p.rank)}</dd>` : ''}</dl></div>
    </div>
    <div class="actions no-print">
      <button class="btn btn-primary" type="button" data-act="ind-pdf">Export PDF</button>
      <button class="btn" type="button" data-act="ind-email" title="Prepare the email: To, Cc, Subject and the PDF report.">Email report (Outlook)</button>
      <button class="btn" type="button" data-act="print">Print dashboard</button>
      <button class="btn" type="button" data-act="ind-xlsx">Download report</button>
    </div>
    <div class="grid g4">
      ${a.totalCourses ? kpi('Total courses', a.totalCourses, 'Distinct course badges (Case Study = 2)') : ''}
      ${kpi('Discipline Specific Certificate submission', a.bronze.disciplineCount, a.bronze.notEligible ? 'Submissions recorded' : '1 required for Bronze')}
      ${kpi('Current tier', tierName(a.tier), a.tier === 'none' ? (a.bronze.notEligible ? 'New faculty: not eligible for Bronze' : 'Bronze not yet met') : 'Highest tier reached', a.tier === 'none' ? '' : 'tier-' + a.tier)}
    </div>
    <h2 class="section-title">Professional development progress</h2>
    <div class="grid g2">
      ${tierCard('bronze', 'Bronze', bronzeSub)}${tierCard('silver', 'Silver', silverSub)}
    </div>
    <div class="card" style="margin-bottom:16px"><h3>Progress by theme</h3>
      ${a.themes.filter(t => t.count > 0).map(t => `<div class="bar-row"><span><span class="dot" style="background:${themeColor(t.id)}"></span> ${esc(t.short)}</span>${bar(Math.min(1, t.count / RULES.bronzeSessionsPerTheme), themeColor(t.id), t.short + ' sessions')}<span>${t.count}/${RULES.bronzeSessionsPerTheme}</span></div>`).join('')}
      <p class="small muted">${esc(BRONZE_RULE_TEXT)} Themes come from the Course Report categories. Themes with no badges are not listed.</p>${a.themes.some(t => t.count > 0) ? '' : '<p class="muted">No theme sessions completed yet.</p>'}</div>
    <h2 class="section-title">Badge gallery</h2>
    <div class="card" style="margin-bottom:16px"><div class="gallery">${tileTier('bronze', 'Bronze')}${tileTier('silver', 'Silver')}${special.map(tileSpecial).join('')}</div>
      <h3 style="margin:16px 0 8px">Theme badges</h3><div class="gallery">${a.themes.filter(t => t.count > 0).map(tileTheme).join('') || '<p class="muted">No theme badges yet.</p>'}</div></div>
    <div class="grid g2">
      <div class="card"><h2>Completed requirements</h2>${completedHtml}</div>
      <div class="card"><h2>Missing requirements</h2>${missingHtml || '<p class="muted">Nothing outstanding.</p>'}</div>
    </div>
    <h2 class="section-title">Gap analysis</h2>
    <div class="grid g2">${gapCard('Bronze', 'bronze', bm, bLead)}${gapCard('Silver', 'silver', sm, sLead)}</div>
    <div class="card advisor" style="margin-bottom:16px"><h2>AI progress advisor</h2>${adv.join('')}
      <p class="small muted">Rule-based guidance computed from this report; it does not use an external AI service.</p></div>
    ${sessionsCard(a)}
    <div class="card"><h2>Achievement timeline</h2>${timeline}</div>`;
}

/* ==========================================================================
   7. COLLEGE VIEW
   ========================================================================== */
function collegeFiltered() {
  return S.analyses.filter(a => passFilter(a, S.filters.college, S.filters.status));
}
function fillSelect(sel, opts, value, allLabel) {
  sel.innerHTML = `<option value="all">${esc(allLabel)}</option>` + opts.map(o => `<option value="${esc(o)}">${esc(o)}</option>`).join('');
  sel.value = opts.includes(value) ? value : 'all';
  return sel.value;
}
function refreshFilters() {
  const colleges = Array.from(new Set(S.analyses.map(a => a.p.college))).sort();
  S.filters.college = fillSelect($('#f-college'), colleges, S.filters.college, 'All colleges');
  $('#f-status').value = S.filters.status;
  $$('.year-select').forEach(sel => {
    sel.innerHTML = S.years.map(y => `<option value="${esc(y)}">${esc(y)}</option>`).join('');
    sel.value = S.year;
  });
}

function chartCard(id, title, desc, heightPx) {
  return `<div class="card"><h3>${esc(title)}</h3><div class="chart-box" style="${heightPx ? 'height:' + heightPx + 'px' : ''}"><canvas id="${id}" role="img" aria-label="${esc(desc)}"></canvas></div><div id="${id}-alt"></div></div>`;
}
function leaderboardPeople(list) {
  const top = list.slice().sort((x, y) => y.tierRank - x.tierRank || y.progress - x.progress || y.totalCourses - x.totalCourses).slice(0, 10);
  return table([{ h: '#', num: 1 }, { h: 'Faculty', dir: 1 }, { h: 'College' }, { h: 'Tier' }, { h: 'Courses', num: 1 }, { h: 'Bronze Progress', num: 1 }, { h: 'Bronze Status' }],
    top.map((a, i) => [i + 1, esc(a.p.name), esc(a.p.college), `<span style="color:${tierColor(a.tier)};font-weight:700">${tierName(a.tier)}</span>`, nz(a.totalCourses), bronzeProgressText(a), bronzeStatusHtml(a)]),
    { caption: 'Top faculty (by tier, then progress, then courses)' });
}
function bronzeReportHtml(list) {
  list = list.filter(a => !a.p.newFaculty);   // new faculty are not eligible, so they are not listed here
  const byName = (x, y) => String(x.p.name).localeCompare(String(y.p.name));
  const eligible = list.filter(a => a.bronze.bronzeEligible).sort(byName);
  const not = list.filter(a => !a.bronze.bronzeEligible && !a.silver.earned).sort((x, y) => y.bronze.totalBronzeProgress - x.bronze.totalBronzeProgress || byName(x, y));
  const noDisc = !Array.from(S.catalog.keys()).some(isDisciplineKey);
  const cols = [{ h: '#', num: 1 }, { h: 'Faculty', dir: 1 }, { h: 'College' }, { h: 'Themes complete', num: 1 }, { h: 'Themes started' }, { h: 'Discipline Specific Certificate submissions', num: 1 }, { h: 'Bronze Progress (6 + 1)', num: 1 }, { h: 'Bronze Status' }];
  const row = (a, i) => [i + 1, esc(a.p.name), esc(a.p.college), nz(Math.min(a.bronze.themesMet, 3)), esc(a.bronze.shown.map(t => t.short + ' ' + t.count).join(', ')), a.bronze.via === 'emc' ? 'Via EMC' : a.bronze.disciplineCount, bronzeProgressFull(a), bronzeStatusHtml(a)];
  const notCols = cols.concat([{ h: 'Missing requirements' }]);
  return `<h2 class="section-title">Bronze Tier report</h2>
    <div class="card" style="margin-bottom:16px">
      <p><strong>${eligible.length} of ${list.length}</strong> faculty are Bronze eligible.</p>
      <p class="small muted">${esc(BRONZE_RULE_TEXT)} A badge earned more than once counts once. Report generated: ${genDate()}. Discipline Specific Certificate submissions recorded: ${list.reduce((n, a) => n + a.bronze.disciplineCount, 0)} (faculty: ${list.filter(a => a.bronze.disciplineCount > 0).length}).</p>
      ${noDisc ? `<p class="placeholder" style="margin:8px 0">No "${esc(BRONZE_DISCIPLINE_NAME)}" badge exists in the loaded report, so only faculty who completed EMC 1-5 can be eligible yet. It will count automatically once it appears.</p>` : ''}
      ${eligible.length ? table(cols, eligible.map(row), { caption: 'Bronze eligible faculty' }) : (S.filters.status === 'bronzeProgress' ? '' : '<p class="muted">No faculty are Bronze eligible with the current filters.</p>')}
      <details class="data-alt"${S.filters.status === 'bronzeProgress' ? ' open' : ''}><summary>Not yet eligible (${not.length})</summary>${table(notCols, not.map((a, i) => row(a, i).concat([esc(a.bronze.missing.join('; ') + (suggestions(a).picks.length ? '. Next: ' + suggestions(a).picks.slice(0, 3).map(x => x.badge.name).join('; ') : ''))])), { caption: 'Faculty not yet eligible, closest first' })}</details>
    </div>`;
}
function leaderboardGroups(groups, label) {
  const top = groups.slice().sort((x, y) => y.avgPts - x.avgPts || y.rate - x.rate).slice(0, 10);
  return table([{ h: '#', num: 1 }, { h: label }, { h: 'Faculty', num: 1 }, { h: 'Bronze or higher', num: 1 }, { h: 'Average Bronze progress', num: 1 }],
    top.map((g, i) => [i + 1, esc(g.name), g.n, Math.round(g.rate * g.n), g.avgPts.toFixed(1) + '/7']),
    { caption: 'Top ' + label.toLowerCase() + 's (by average Bronze progress)' });
}
function themeCompletion(list) {
  return THEMES.filter(t => list.some(a => a.themes.find(x => x.id === t.id).count > 0)).map(t => ({ t, rate: list.length ? list.filter(a => a.themes.find(x => x.id === t.id).done).length / list.length : 0 }));
}
function collegeInsights(list, groups, groupLabel) {
  const strengths = [], gaps = [], recs = [];
  if (!list.length) return { strengths: ['No faculty match the current filters.'], gaps: [], recs: [] };
  const tc = countTiers(list), n = list.length;
  const themeRates = themeCompletion(list).sort((a, b) => b.rate - a.rate);
  { const nfn = list.filter(a => a.p.newFaculty && a.tier === 'none').length; strengths.push(`${n - tc.none} of ${n - nfn} eligible faculty have met Bronze or higher.`); }
  if (themeRates[0].rate > 0) strengths.push(`Strongest theme: ${themeRates[0].t.short}, completed by ${Math.round(themeRates[0].rate * n)} of ${n} faculty.`);
  const gs = groups.filter(g => g.n >= 5).sort((a, b) => b.rate - a.rate);
  if (gs.length) strengths.push(`${groupLabel} with the highest Bronze+ rate: ${gs[0].name} (${Math.round(gs[0].rate * gs[0].n)} of ${gs[0].n} faculty).`);
  { const nfn = list.filter(a => a.p.newFaculty && a.tier === 'none').length; gaps.push(`${tc.none - nfn} of ${n - nfn} eligible faculty have not yet met Bronze.` + (nfn ? ` ${nfn} new faculty are not eligible for Bronze and are not counted here.` : '')); }
  const low = themeRates[themeRates.length - 1];
  gaps.push(low.rate > 0 ? `Weakest theme: ${low.t.short}, completed by only ${Math.round(low.rate * n)} of ${n} faculty.` : `Weakest theme: ${low.t.short}, not yet completed by any faculty.`);
  const close = list.filter(a => a.tier === 'none' && a.bronze.pts >= BRONZE_NEED - 2).length;
  if (close) gaps.push(`${close} faculty are within 2 requirements of Bronze.`);
  if (close) recs.push(`Send a targeted reminder to the ${close} faculty who are 1 to 2 requirements from Bronze.`);
  recs.push(`Offer an extra ${low.t.short} session: it is the least completed theme.`);
  if (tc.bronze > 0) recs.push(`Invite the ${tc.bronze} Bronze-only faculty to submit Silver evidence (application example and reflection).`);
  const quiet = gs.length ? gs[gs.length - 1] : null;
  if (quiet && quiet !== gs[0]) recs.push(`Prioritise outreach to ${quiet.name}, which has the lowest share of Bronze or higher among larger groups (${Math.round(quiet.rate * quiet.n)} of ${quiet.n} faculty).`);
  return { strengths, gaps, recs };
}
const insightCard = (cls, title, items) => `<div class="card insight ${cls}"><h3>${title}</h3><ul>${items.map(i => `<li>${esc(i)}</li>`).join('') || '<li>None identified.</li>'}</ul></div>`;

function renderCollege() {
  const list = collegeFiltered(); const root = $('#college-content');
  const tc = countTiers(list);
  const byGroup = groupBy(list, a => a.p.college);
  const groupLabel = 'College';
  const ins = collegeInsights(list, byGroup, groupLabel);
  S.collegeView = { list, tc, byGroup, groupLabel };
  root.innerHTML = `
    <p class="small muted">College report generated: ${genDate()}</p>
    <div class="actions no-print">
      <button class="btn btn-primary" type="button" data-act="college-pdf">Export PDF</button>
      <button class="btn" type="button" data-act="college-xlsx">Export Excel</button>
      <button class="btn" type="button" data-act="college-email" title="Email each faculty member in this list their own PD report (PDF attached) from your Outlook account.">Email reports to this list</button>
      <button class="btn" type="button" data-act="nf-pdf" title="One PDF per college for new faculty: what each person has completed and what is still pending (ZIP when All colleges is selected).">New faculty reports (PDF)</button>
      <button class="btn" type="button" data-act="portal-build" title="Creates one HTML page for faculty: they type their own email address and see only their own missing requirements or completion message. Publish the file once (for example on a Moodle page or SharePoint).">Create faculty self-service page</button>
      <button class="btn" type="button" data-act="ctb-xlsx" title="Excel list of faculty who are only 1 or 2 badges away from Bronze, with what each still needs. Follows the College filter.">Close to Bronze (Excel)</button>
      <button class="btn" type="button" data-act="ctb-pdf" title="PDF of faculty who are only 1 or 2 badges away from Bronze, grouped by college. Follows the College filter.">Close to Bronze (PDF)</button>
      <button class="btn" type="button" data-act="ctb-email" title="Email drafts (one per person, ready to open in Outlook) telling each faculty member who is 1 or 2 badges from Bronze what they still need. Nothing is sent automatically.">Close to Bronze (email drafts)</button>
      <button class="btn" type="button" data-act="silver-xlsx" title="Excel list of Silver achievers: name, email, college, Silver badge, the course it came from, award date and Bronze route. Follows the College filter.">Silver achievers (Excel)</button>
      <button class="btn" type="button" data-act="bronze-xlsx" title="Excel list of Bronze achievers: name, email, college, badges, and whether Bronze came from EMC 1-5 or 6 + 1. Follows the College filter.">Bronze achievers (Excel)</button>
      <button class="btn" type="button" data-act="college-records" title="One JSON file with every faculty record, for the AWS faculty portal (each person sees only their own).">Export faculty records (AWS)</button>
      <button class="btn" type="button" data-act="print">Print</button>
    </div>
    <div class="grid g5">
      ${kpi('Total faculty', list.length, 'In the report, current filters')}
      ${tc.bronze ? kpi('Bronze achievers', tc.bronze, '', 'tier-bronze') : ''}
      ${tc.silver ? kpi('Silver achievers', tc.silver, '', 'tier-silver') : ''}
      ${tc.none - list.filter(a => a.p.newFaculty && a.tier === 'none').length ? kpi('In progress', tc.none - list.filter(a => a.p.newFaculty && a.tier === 'none').length, 'Bronze not yet met') : ''}
      ${S.attendance ? (() => { const at = attendanceSummary(list); return kpi('Attended a session', at.total, `${at.inReport} in this list${at.noBadge ? ', ' + at.noBadge + ' with no badge yet' : ''}`); })() : ''}
      ${list.filter(a => a.p.newFaculty).length ? kpi('New faculty', list.filter(a => a.p.newFaculty).length, 'Not eligible for Bronze') : ''}
      ${kpi('Discipline Specific Certificate submissions', list.filter(a => a.bronze.disciplineCount > 0).length, 'Faculty who submitted')}
    </div>
    <div class="grid g2">
      ${chartCard('ch-c-tier', 'Tier distribution', 'Doughnut chart of faculty by highest tier')}
      ${chartCard('ch-c-badge', 'Badge achievement', 'Bar chart of the most earned badges', 340)}
      ${chartCard('ch-c-part', 'Faculty participation', 'Column chart of faculty with a badge in each month since January (by course start date; issue date where there is none)')}
      ${chartCard('ch-c-comp', 'Completion rates', 'Bar chart of the share of faculty who completed each theme and Bronze')}
    </div>
    <h2 class="section-title">Leaderboards</h2>
    <div class="grid g2"><div class="card">${leaderboardPeople(list)}</div><div class="card">${leaderboardGroups(byGroup, groupLabel)}</div></div>
    ${bronzeReportHtml(list)}
    <h2 class="section-title">Insights</h2>
    <div class="grid g3">${insightCard('strength', 'Strengths', ins.strengths)}${insightCard('gap', 'Gaps', ins.gaps)}${insightCard('rec', 'Recommendations', ins.recs)}</div>
    ${comparisonSectionHtml()}`;
  drawCharts('ch-c', collegeCharts(list, tc));
  drawComparisonCharts();
}

/* ==========================================================================
   9. CHARTS
   ========================================================================== */
function palette(forceLight) {
  if (forceLight) {
    return { text: '#17232e', muted: '#465868', grid: '#dfe7ee', surface: '#ffffff', primary: '#0a5c8c', accent: '#3aa8dc', none: '#8795a3', bronze: '#9a5320', silver: '#5b6773', gold: '#8a6500', themes: ['#e8731a', '#e0a800', '#14877f', '#8c2f45', '#7a5230'] };
  }
  const cs = getComputedStyle(document.documentElement); const g = n => cs.getPropertyValue(n).trim();
  return { text: g('--text'), muted: g('--muted'), grid: g('--grid'), surface: g('--surface'), primary: g('--primary'), accent: g('--accent'), none: g('--tier-none'), bronze: g('--tier-bronze'), silver: g('--tier-silver'), gold: g('--tier-gold'), themes: [1, 2, 3, 4, 5].map(i => g('--theme-' + i)) };
}
function baseOptions(P, extra) {
  const o = { responsive: true, maintainAspectRatio: false, plugins: { legend: { labels: { color: P.text, boxWidth: 14 } }, tooltip: { } }, color: P.text };
  return Object.assign(o, extra || {});
}
function axes(P, o) {
  o = o || {};
  const tick = { color: P.muted, font: { size: 11 } };
  const mk = (stacked, title, extra) => Object.assign({ stacked: !!stacked, ticks: tick, grid: { color: P.grid }, border: { color: P.grid }, title: title ? { display: true, text: title, color: P.muted } : { display: false } }, extra || {});
  return { x: mk(o.stacked, o.xTitle, o.xExtra), y: mk(o.stacked, o.yTitle, Object.assign({ beginAtZero: true }, o.yExtra)) };
}
const short = (s, n) => (s.length > n ? s.slice(0, n - 1) + '…' : s);

function collegeCharts(list, tc) {
  return P => {
    const ms = monthlyStats(list);
    const badgeCounts = new Map();
    list.forEach(a => a.badges.forEach(b => { if (!SILVER_AWARD_KEYS.includes(b.key)) badgeCounts.set(b.name, (badgeCounts.get(b.name) || 0) + 1); }));
    const top = Array.from(badgeCounts).sort((a, b) => b[1] - a[1]).slice(0, 10);
    const tr = themeCompletion(list);
    const n = list.length || 1;
    return {
      tier: { type: 'doughnut', data: (() => { const t = [['No tier yet', tc.none, P.none], ['Bronze', tc.bronze, P.bronze], ['Silver', tc.silver, P.silver]].filter(x => x[1] > 0); return { labels: t.map(x => x[0]), datasets: [{ data: t.map(x => x[1]), backgroundColor: t.map(x => x[2]), borderColor: P.surface, borderWidth: 2 }] }; })(), options: baseOptions(P, { plugins: { legend: { position: 'bottom', labels: { color: P.text } } } }) },
      badge: { type: 'bar', data: { labels: top.map(t => short(t[0], 36)), datasets: [{ label: 'Faculty who earned it', data: top.map(t => t[1]), backgroundColor: P.accent }] }, options: baseOptions(P, { indexAxis: 'y', plugins: { legend: { display: false } }, scales: axes(P, { xTitle: 'Faculty' }) }) },
      part: { type: 'bar', data: { labels: ms.months.map(monthLabel), datasets: [{ label: 'Faculty earning a badge', data: ms.faculty, backgroundColor: P.primary }].concat(ms.attendees ? [{ label: 'Faculty attending a session', data: ms.attendees, backgroundColor: '#e8731a' }] : []) }, options: baseOptions(P, { plugins: { legend: ms.attendees ? { position: 'top', labels: { color: P.text, boxWidth: 14 } } : { display: false } }, scales: axes(P, { yTitle: 'Faculty' }) }) },
      comp: { type: 'bar', data: { labels: tr.map(x => short(x.t.short, 22)).concat(['Bronze']), datasets: [{ label: '% of faculty', data: tr.map(x => Math.round(x.rate * 100)).concat([Math.round((n - tc.none) / n * 100)]), backgroundColor: tr.map(x => P.themes[THEMES.indexOf(x.t)]).concat([P.bronze]) }] }, options: baseOptions(P, { plugins: { legend: { display: false } }, scales: axes(P, { yTitle: '% of faculty', yExtra: { max: 100 } }) }) }
    };
  };
}
function finalizeCfg(cfg, exporting) {
  if (exporting) {
    cfg.options = Object.assign({}, cfg.options, { responsive: false, animation: false, devicePixelRatio: 1.5 });
  }
  return cfg;
}
function altTable(cfg) {
  const labels = cfg.data.labels; const ds = cfg.data.datasets;
  const head = ['Category'].concat(cfg.type === 'doughnut' ? ['Faculty'] : ds.map(d => d.label));
  const rows = labels.map((l, i) => [esc(l)].concat(cfg.type === 'doughnut' ? [ds[0].data[i]] : ds.map(d => d[i] !== undefined ? d[i] : d.data[i])));
  return `<details class="data-alt"><summary>View data as a table</summary>${table(head.map((h, i) => ({ h, num: i > 0 })), rows)}</details>`;
}
function drawCharts(prefix, builder) {
  if (typeof Chart === 'undefined') { $$('canvas[id^="' + prefix + '"]').forEach(c => { c.parentElement.innerHTML = '<p class="placeholder">The chart library did not load. Check your connection and reload.</p>'; }); return; }
  const cfgs = builder(palette(false));
  Object.keys(S.charts).forEach(id => { if (id.startsWith(prefix)) { S.charts[id].destroy(); delete S.charts[id]; } });
  Object.keys(cfgs).forEach(key => {
    const id = prefix + '-' + key; const el = document.getElementById(id); if (!el) return;
    S.charts[id] = new Chart(el, finalizeCfg(cfgs[key], false));
    const alt = document.getElementById(id + '-alt'); if (alt) alt.innerHTML = altTable(cfgs[key]);
  });
}
function renderToImages(builder) {
  const cfgs = builder(palette(true)); const out = {};
  Object.keys(cfgs).forEach(key => {
    const c = document.createElement('canvas'); c.width = 900; c.height = key === 'college' || key === 'badge' ? 520 : 400;
    c.style.width = c.width + 'px'; c.style.height = c.height + 'px';
    const white = { id: 'bg', beforeDraw(ch) { const x = ch.ctx; x.save(); x.fillStyle = '#fff'; x.fillRect(0, 0, ch.width, ch.height); x.restore(); } };
    const cfg = finalizeCfg(cfgs[key], true); cfg.plugins = [white];
    const ch = new Chart(c, cfg);
    out[key] = { url: c.toDataURL('image/jpeg', 0.9), w: c.width, h: c.height }; ch.destroy();
  });
  return out;
}

/* ==========================================================================
   10. EXPORTS
   ========================================================================== */
class Pdf {
  constructor(title, subtitle) {
    if (!window.jspdf) throw new Error('The PDF library did not load. Check your connection and reload.');
    this.d = new window.jspdf.jsPDF({ unit: 'pt', format: 'a4' });
    this.W = 595; this.H = 842; this.m = 40; this.y = 0; this.title = title;
    this.header(title, subtitle);
  }
  header(title, subtitle) {
    const d = this.d; d.setFillColor(10, 92, 140); d.rect(0, 0, this.W, 64, 'F');
    d.setTextColor(255); d.setFont('helvetica', 'bold'); d.setFontSize(16); d.text(title, this.m, 30);
    d.setFont('helvetica', 'normal'); d.setFontSize(9.5); d.text(subtitle, this.m, 48);
    d.setTextColor(23, 35, 46); this.y = 88;
  }
  need(h) { if (this.y + h > this.H - 50) { this.d.addPage(); this.y = 50; } }
  h2(t) { this.need(34); this.y += 6; this.d.setFont('helvetica', 'bold'); this.d.setFontSize(12.5); this.d.setTextColor(10, 92, 140); this.d.text(t, this.m, this.y); this.d.setDrawColor(211, 221, 230); this.d.line(this.m, this.y + 4, this.W - this.m, this.y + 4); this.d.setTextColor(23, 35, 46); this.y += 20; }
  p(t, o) {
    o = o || {}; const d = this.d; d.setFont('helvetica', o.bold ? 'bold' : 'normal'); d.setFontSize(o.size || 10);
    if (o.color) d.setTextColor.apply(d, o.color); else d.setTextColor(23, 35, 46);
    const lines = d.splitTextToSize(String(t), this.W - 2 * this.m - (o.indent || 0));
    lines.forEach(l => { this.need(14); d.text(l, this.m + (o.indent || 0), this.y); this.y += (o.size || 10) + 4; });
    d.setTextColor(23, 35, 46);
  }
  bullets(items, o) { items.forEach(t => this.p('• ' + t, Object.assign({ indent: 8 }, o || {}))); }
  kv(rows) { rows.forEach(([k, v]) => { this.need(14); this.d.setFont('helvetica', 'bold'); this.d.setFontSize(10); this.d.text(k, this.m, this.y); this.d.setFont('helvetica', 'normal'); this.d.text(String(v), this.m + 110, this.y); this.y += 14; }); }
  kpis(items) {
    const w = (this.W - 2 * this.m - (items.length - 1) * 8) / items.length; this.need(54);
    items.forEach((it, i) => { const x = this.m + i * (w + 8); this.d.setDrawColor(211, 221, 230); this.d.setFillColor(243, 246, 249); this.d.roundedRect(x, this.y, w, 46, 4, 4, 'FD'); this.d.setFont('helvetica', 'bold'); this.d.setFontSize(17); this.d.setTextColor(10, 92, 140); this.d.text(String(it[1]), x + 8, this.y + 22); this.d.setFont('helvetica', 'normal'); this.d.setFontSize(8); this.d.setTextColor(70, 88, 104); this.d.text(it[0], x + 8, this.y + 37); });
    this.d.setTextColor(23, 35, 46); this.y += 58;
  }
  table(cols, rows, widths) {
    const d = this.d; const tw = this.W - 2 * this.m; const tot = widths.reduce((a, b) => a + b, 0); const ws = widths.map(w => w / tot * tw);
    const row = (cells, head) => {
      d.setFont('helvetica', head ? 'bold' : 'normal'); d.setFontSize(8.5);
      const wrapped = cells.map((c, i) => d.splitTextToSize(String(c), ws[i] - 8)); const h = Math.max(...wrapped.map(w => w.length)) * 10.5 + 6;
      this.need(h + 2);
      if (head) { d.setFillColor(234, 240, 245); d.rect(this.m, this.y - 9, tw, h, 'F'); }
      let x = this.m; wrapped.forEach((w, i) => { d.text(w, x + 4, this.y); x += ws[i]; });
      d.setDrawColor(223, 231, 238); d.line(this.m, this.y - 9 + h, this.W - this.m, this.y - 9 + h); this.y += h;
    };
    row(cols, true); rows.forEach(r => row(r, false)); this.y += 6;
  }
  image(img, maxW) {
    const w = Math.min(maxW || this.W - 2 * this.m, this.W - 2 * this.m); const h = w * img.h / img.w; this.need(h + 8);
    this.d.addImage(img.url, 'JPEG', this.m, this.y, w, h); this.y += h + 10;
  }
  stampPages() {
    const n = this.d.getNumberOfPages(); const stamp = 'Generated ' + new Date().toLocaleString('en-GB');
    for (let i = 1; i <= n; i++) { this.d.setPage(i); this.d.setFont('helvetica', 'normal'); this.d.setFontSize(8); this.d.setTextColor(110); this.d.text(stamp, this.m, this.H - 24); this.d.text('Page ' + i + ' of ' + n, this.W - this.m - 50, this.H - 24); }
  }
  save(name) { this.stampPages(); this.d.save(name); }
  base64() { this.stampPages(); const u8 = new Uint8Array(this.d.output('arraybuffer')); let bin = ''; for (let i = 0; i < u8.length; i += 0x8000) bin += String.fromCharCode.apply(null, u8.subarray(i, i + 0x8000)); return btoa(bin); }
}
/* ---- Faculty self-service records (uploaded to the private AWS data bucket) ---- */
function facultyRecord(a) {
  const b = a.bronze;
  return {
    email: a.p.email.toLowerCase(), name: a.p.name, nameLatin: latinOnly(a.p.name) || '', college: a.p.college,
    tier: a.tier, tierName: tierName(a.tier), period: yearText(),
    totalBadges: a.totalCourses, disciplineSubmissions: b.disciplineCount, generated: genDate(),
    bronze: { points: b.totalBronzeProgress, need: BRONZE_NEED, themePoints: b.themePts, disciplinePoints: b.discPts, earned: !!b.earned, via: b.via || null, themesMet: b.themesMet, discipline: !!b.hasDisciplineBadge, missing: b.missing.slice() },
    themes: a.themes.filter(t => t.count > 0).map(t => ({ name: t.name, short: t.short, count: t.count, done: t.count >= RULES.bronzeSessionsPerTheme })),
    silver: { earned: !!a.silver.earned },
    next: a.bronze.earned ? [] : suggestions(a).picks.map(x => x.badge.name),
    badges: a.badges.map(x => ({ name: x.name, date: x.date ? new Date(x.date).toISOString().slice(0, 10) : null, theme: (THEMES.find(t => t.id === S.themeMap[x.key]) || {}).short || null }))
  };
}
function exportFacultyRecords() {
  if (!S.loaded) return;
  const records = {}; S.analyses.forEach(a => { records[a.p.email.toLowerCase()] = facultyRecord(a); });
  const out = { generated: new Date().toISOString(), count: Object.keys(records).length, records };
  downloadBlob(new Blob([JSON.stringify(out)], { type: 'application/json' }), 'faculty-records.json');
  setStatus(out.count + ' faculty records exported. Upload faculty-records.json to the private data bucket (see the AWS guide).');
}
const fileStamp = () => new Date().toISOString().slice(0, 10);
const yearText = () => 'Year ' + S.year;

/* ---- Coloured PDF: the report is captured exactly as it looks on screen and laid out on A4 pages ---- */
const LIGHT_VARS = { '--bg': '#f3f6f9', '--surface': '#ffffff', '--surface-2': '#eaf0f5', '--text': '#17232e', '--muted': '#465868', '--border': '#d3dde6', '--grid': '#dfe7ee', '--primary': '#0a5c8c', '--primary-contrast': '#ffffff', '--accent': '#3aa8dc', '--accent-soft': '#dff1fa', '--good': '#1b7a43', '--warn': '#8a5a00', '--bad': '#b3261e', '--tier-none': '#8795a3', '--tier-bronze': '#9a5320', '--tier-silver': '#5b6773', '--theme-1': '#e8731a', '--theme-2': '#e0a800', '--theme-3': '#14877f', '--theme-4': '#8c2f45', '--theme-5': '#7a5230' };
async function captureToPdf(rootSel, title, subtitle) {
  if (!window.html2canvas || !window.jspdf) throw new Error('The PDF libraries did not load.');
  const root = $(rootSel); const SCALE = 1.5; const WIDTH = 1100; const breaks = [];
  const canvas = await window.html2canvas(root, {
    scale: SCALE, backgroundColor: '#f3f6f9', windowWidth: WIDTH, useCORS: true, logging: false,
    onclone: (doc, el) => {
      Object.keys(LIGHT_VARS).forEach(k => doc.documentElement.style.setProperty(k, LIGHT_VARS[k]));
      doc.documentElement.style.colorScheme = 'light';
      doc.querySelectorAll('.no-print, .skip, button.btn, .actions, .data-alt').forEach(n => { n.style.display = 'none'; });
      el.style.width = WIDTH + 'px'; el.style.padding = '8px';
      doc.querySelectorAll('.table-wrap').forEach(w => { w.style.overflow = 'visible'; w.style.maxWidth = '100%'; });
      doc.querySelectorAll('table.data').forEach(t => { t.style.width = '100%'; t.style.tableLayout = 'auto'; t.style.fontSize = '11px'; });
      doc.querySelectorAll('table.data th, table.data td').forEach(c => { c.style.whiteSpace = 'normal'; c.style.wordBreak = 'break-word'; c.style.padding = '5px 6px'; });
      const top = el.getBoundingClientRect().top;
      const addBlock = n => { if (/^H[1-6]$/.test(n.tagName)) return; if (n.offsetParent !== null || n === el) breaks.push(n.getBoundingClientRect().bottom - top); };
      Array.from(el.children).forEach(c => {
        if (c.classList.contains('grid') || c.querySelector(':scope > .grid')) {   // grids: break only between rows (bottom of the tallest card in a row)
          const g = c.classList.contains('grid') ? c : c.querySelector(':scope > .grid'); const rows = {};
          Array.from(g.children).forEach(k => { const r = k.getBoundingClientRect(); const key = Math.round(r.top); rows[key] = Math.max(rows[key] || 0, r.bottom - top); });
          Object.keys(rows).forEach(k => breaks.push(rows[k]));
        }
        el.querySelectorAll('table.data tbody tr').forEach(r => breaks.push(r.getBoundingClientRect().bottom - top));
        addBlock(c); Array.from(c.children).forEach(k => { if (!k.classList.contains('grid')) addBlock(k); });
      });
    }
  });
  const { jsPDF } = window.jspdf; const doc = new jsPDF({ unit: 'pt', format: 'a4' });
  const W = 595, H = 842, M = 22, TOP = 40, BOT = 30;
  const pxPerPt = (canvas.width / SCALE) / (W - 2 * M);                  // css px per pt
  const availPx = (H - TOP - BOT) * pxPerPt; const totalPx = canvas.height / SCALE;
  const pages = []; let pos = 0;
  while (pos < totalPx - 1) {
    let end = Math.min(totalPx, pos + availPx);
    if (end < totalPx) { const ok = breaks.filter(b => b > pos + availPx * 0.45 && b <= end + 0.5); if (ok.length) end = Math.max.apply(null, ok); }
    pages.push([pos, end]); pos = end;
  }
  pages.forEach(([a, b], i) => {
    if (i) doc.addPage();
    const h = Math.max(1, Math.round((b - a) * SCALE)); const tmp = document.createElement('canvas'); tmp.width = canvas.width; tmp.height = h;
    const ctx = tmp.getContext('2d'); ctx.fillStyle = '#f3f6f9'; ctx.fillRect(0, 0, tmp.width, h); ctx.drawImage(canvas, 0, Math.round(a * SCALE), canvas.width, h, 0, 0, canvas.width, h);
    doc.addImage(tmp.toDataURL('image/jpeg', 0.92), 'JPEG', M, TOP, W - 2 * M, ((b - a) / pxPerPt));
    doc.setFillColor(10, 92, 140); doc.rect(0, 0, W, 28, 'F'); doc.setTextColor(255); doc.setFont('helvetica', 'bold'); doc.setFontSize(11); doc.text(title, M, 18);
    doc.setFont('helvetica', 'normal'); doc.setFontSize(8.5); doc.text(subtitle, W - M, 18, { align: 'right' });
    doc.setTextColor(90, 105, 120); doc.setFontSize(8); doc.text('Generated ' + genDate() + '  |  Ajman University Teaching & Learning Center', M, H - 14); doc.text('Page ' + (i + 1) + ' of ' + pages.length, W - M, H - 14, { align: 'right' });
  });
  return doc;
}
const docBase64 = doc => { const u8 = new Uint8Array(doc.output('arraybuffer')); let bin = ''; for (let i = 0; i < u8.length; i += 0x8000) bin += String.fromCharCode.apply(null, u8.subarray(i, i + 0x8000)); return btoa(bin); };
async function exportIndividualPdf(mode) {
  const a = S.analyses.find(x => x.p.email === S.selected); if (!a) return;
  const fname = 'PD-report-' + (latinOnly(a.p.name).replace(/\s+/g, '-') || 'faculty') + '-' + fileStamp() + '.pdf';
  try {
    setStatus('Building the PDF...');
    const doc = await captureToPdf('#ind-content', 'Faculty PD Achievement Report', yearText());
    setStatus('PDF ready.');
    if (mode === 'email') return { a, fname, b64: docBase64(doc) };
    doc.save(fname); return;
  } catch (e) { console.error(e); setStatus('Colour PDF failed, using the standard layout. ' + e.message, true); }
  return exportIndividualPdfNative(mode);
}
/* ---- College PD Achievement PDF (College report only; the dashboard and the Individual PDF do not use any of this) ---- */
const PD_FRAMEWORK_URL = 'https://ajman4.sharepoint.com/sites/AUTLC/SitePages/A-New-Approach-to-Faculty-Professional-Development-at-AU.aspx?web=1';
const CPDF = { navy: '#0a3d62', primary: '#0a5c8c', accent: '#3aa8dc', text: '#17232e', muted: '#465868', line: '#d3dde6', soft: '#f3f6f9' };
function collegePdfCharts(v) {
  // Same datasets as the dashboard charts. Only Bronze is dropped from Completion rates, and the badge chart is not used.
  const cfgs = collegeCharts(v.list, v.tc)(palette(true));
  const comp = cfgs.comp; const keep = comp.data.labels.map((l, i) => i).filter(i => comp.data.labels[i] !== 'Bronze');
  comp.data.labels = keep.map(i => comp.data.labels[i]);
  comp.data.datasets[0].data = keep.map(i => comp.data.datasets[0].data[i]);
  comp.data.datasets[0].backgroundColor = keep.map(i => comp.data.datasets[0].backgroundColor[i]);
  // College PDF wording (dashboard labels are unchanged)
  const nm = { 'Faculty earning a badge': 'Number of Faculty Members Who Earned a Badge', 'Faculty attending a session': 'Number of Faculty Members Who Attended PD Sessions (Unique)' };
  cfgs.part.data.datasets.forEach(d => { if (nm[d.label]) d.label = nm[d.label]; });
  return cfgs;
}
function metalGradient(ctx, w, h, stops) { const g = ctx.createLinearGradient(0, 0, w, h); stops.forEach((c, i) => g.addColorStop(i / (stops.length - 1), c)); return g; }
const METAL = { silver: ['#f4f6f8', '#b9c2cb', '#8a949f', '#dfe4e9', '#a3acb6'], bronze: ['#e3a46a', '#b8692b', '#8a4a1c', '#d08a4e', '#9a5320'], none: ['#8fd0f0', '#2f8fc4'] };
function chartToImage(cfg, w, h) {
  const c = document.createElement('canvas'); c.width = w; c.height = h; c.style.width = w + 'px'; c.style.height = h + 'px';
  const white = { id: 'bg', beforeDraw(ch) { const x = ch.ctx; x.save(); x.fillStyle = '#fff'; x.fillRect(0, 0, ch.width, ch.height); x.restore(); } };
  cfg.options = Object.assign({}, cfg.options, { responsive: false, animation: false, devicePixelRatio: 2 }); cfg.plugins = [white];
  const ch = new Chart(c, cfg); const url = c.toDataURL('image/jpeg', 0.93); ch.destroy(); return url;
}
function cpdfTable(head, rows, opts) {
  opts = opts || {};
  return `<table style="width:100%;border-collapse:collapse;font-size:12px;table-layout:${opts.fixed ? 'fixed' : 'auto'}">${opts.firstW ? `<colgroup><col style="width:${opts.firstW}%">${head.slice(1).map(() => `<col style="width:${(100 - opts.firstW) / (head.length - 1)}%">`).join('')}</colgroup>` : ''}<thead><tr>${head.map((h, i) => `<th style="background:${CPDF.navy};color:#fff;text-align:${i && !opts.leftAll ? 'center' : 'left'};padding:7px 8px;font-weight:700;border:1px solid ${CPDF.navy}">${esc(h)}</th>`).join('')}</tr></thead><tbody>${rows.map((r, ri) => `<tr>${r.map((c, i) => `<td style="padding:4px 8px;border:1px solid ${CPDF.line};text-align:${i && !opts.leftAll ? 'center' : 'left'};background:${ri % 2 ? '#f6f9fc' : '#fff'};word-break:break-word;${opts.dirCol === i ? 'direction:auto;' : ''}">${c}</td>`).join('')}</tr>`).join('')}</tbody></table>`;
}
function cpdfSection(title, inner) { return `<div class="cp-block" style="margin:0 0 16px"><h2 style="margin:0 0 8px;font-size:17px;color:${CPDF.navy};border-left:5px solid ${CPDF.accent};padding-left:9px">${esc(title)}</h2>${inner}</div>`; }
function cpdfKpi(label, value, sub, bg, fg) { return `<div style="flex:1;background:${bg};color:${fg};border-radius:10px;padding:14px 16px;border:1px solid rgba(0,0,0,.08)"><div style="font-size:12px;font-weight:700;letter-spacing:.3px;text-transform:uppercase;opacity:.9">${esc(label)}</div><div style="font-size:34px;font-weight:800;line-height:1.15;margin:4px 0 2px">${esc(value)}</div><div style="font-size:11px;opacity:.9">${esc(sub)}</div></div>`; }
function buildCollegePdfElement(v, imgs) {
  const list = v.list; const tc = v.tc; const n = list.length;
  const inProg = tc.none - list.filter(a => a.p.newFaculty && a.tier === 'none').length;
  const newFac = list.filter(a => a.p.newFaculty).length;
  const college = S.filters.college === 'all' ? 'All colleges' : S.filters.college;
  const pc = x => n ? Math.round(x / n * 100) + '%' : '0%';
  const cfgs = v.cfgs; const part = cfgs.part, comp = cfgs.comp, tier = cfgs.tier;
  // doughnut legend/table with counts and percentages
  const tierRows = tier.data.labels.map((l, i) => { const c = tier.data.datasets[0].data[i]; const key = l === 'Silver' ? 'silver' : l === 'Bronze' ? 'bronze' : 'none'; const g = METAL[key]; return { l, c, g, key }; });
  const swatch = (g, key) => `<span style="display:inline-block;width:18px;height:18px;border-radius:4px;vertical-align:middle;margin-right:8px;border:1px solid rgba(0,0,0,.2);background:linear-gradient(135deg,${g.join(',')})"></span>`;
  const tierTable = `<table style="border-collapse:collapse;font-size:13px;width:100%"><thead><tr><th style="text-align:left;padding:6px 8px;border-bottom:2px solid ${CPDF.navy};color:${CPDF.navy}">Tier</th><th style="padding:6px 8px;border-bottom:2px solid ${CPDF.navy};color:${CPDF.navy}">Faculty</th><th style="padding:6px 8px;border-bottom:2px solid ${CPDF.navy};color:${CPDF.navy}">Share</th></tr></thead><tbody>${tierRows.map(r => `<tr><td style="padding:7px 8px;border-bottom:1px solid ${CPDF.line}">${swatch(r.g, r.key)}<b>${esc(r.l)}</b></td><td style="padding:7px 8px;text-align:center;border-bottom:1px solid ${CPDF.line}">${r.c}</td><td style="padding:7px 8px;text-align:center;border-bottom:1px solid ${CPDF.line}">${pc(r.c)}</td></tr>`).join('')}<tr><td style="padding:7px 8px"><b>Total</b></td><td style="padding:7px 8px;text-align:center"><b>${n}</b></td><td style="padding:7px 8px;text-align:center"><b>${n ? '100%' : '0%'}</b></td></tr></tbody></table>${newFac ? `<p style="margin:8px 0 0;font-size:11px;color:${CPDF.muted}">No tier yet includes ${newFac} new faculty member${newFac === 1 ? '' : 's'}, who ${newFac === 1 ? 'is' : 'are'} not eligible for Bronze Tier.</p>` : ''}`;
  const tierText = `<div style="display:flex;gap:18px;align-items:center"><div style="flex:0 0 330px"><img src="${imgs.tier}" style="width:330px;display:block"></div><div style="flex:1">${tierTable}</div></div>`;
  const tiers = `<div class="cp-block" style="margin:0 0 16px"><p style="margin:0 0 8px;font-size:13px;line-height:1.55;color:${CPDF.text}"><b style="color:#9a5320">Bronze Tier:</b> Recognises faculty who complete annual PD engagement requirements: participation in at least three AU Faculty Competency themes, a minimum of two approved PD sessions per selected theme, and discipline-specific teaching and learning PD activities equivalent to up to five points.</p><p style="margin:0 0 12px;font-size:13px;line-height:1.55;color:${CPDF.text}"><b style="color:#5b6773">Silver Tier:</b> Recognises faculty who progress beyond participation and demonstrate practical application of professional learning in teaching. Eligible structured TLC programmes include AU LIFT, Essentials of Moodle, NearPod, and Fellowship Focus, subject to their applicable completion and evidence requirements.</p><a id="cp-link" href="${PD_FRAMEWORK_URL}" style="display:inline-block;background:${CPDF.primary};color:#fff;text-decoration:none;font-weight:700;font-size:13px;padding:10px 20px;border-radius:8px">Learn More About the AU PD Framework \u2192</a></div>`;
  // participation + completion tables from the dashboard chart data
  const labels = part.data.labels, dsets = part.data.datasets;
  let partTable = ''; const CH = 12;
  const partRows = dsets.map(d => [d.label].concat(d.data));
  if (S.attendance) partRows.push(['Number of Faculty Members Who Attended PD Sessions (Not Unique)'].concat(monthlyStats(list).sessions));
  for (let s = 0; s < labels.length; s += CH) partTable += `<div class="cp-row" style="margin-bottom:6px">${cpdfTable(['Month'].concat(labels.slice(s, s + CH)), partRows.map(r => [r[0]].concat(r.slice(1 + s, 1 + s + CH))), { fixed: true, firstW: 30 })}</div>`;
  if (S.attendance) { const at = attendanceSummary(list); partTable += `<p style="margin:6px 0 0;font-size:12px;color:${CPDF.muted}"><b style="color:${CPDF.navy}">${at.total}</b> faculty attended at least one session (${at.inReport} of the ${n} faculty in this report${at.noBadge ? `; ${at.noBadge} attended without yet earning a badge` : ''}). Attendance shows participation only and does not change tier results.</p>`; }
  if (!labels.length) partTable = `<p style="font-size:12px;color:${CPDF.muted}">No badge dates were recorded for this selection.</p>`;
  const compTable = cpdfTable(['Category', '% of faculty'], comp.data.labels.map((l, i) => [esc(l), comp.data.datasets[0].data[i] + '%']), { leftAll: false });
  // status table: the dashboard's leaderboard dataset; confirmed Silver achievers show N/A in the Bronze-specific columns
  const top = list.slice().sort((x, y) => y.tierRank - x.tierRank || y.progress - x.progress || y.totalCourses - x.totalCourses);
  const na = '<span style="color:#5b6773;font-weight:700">N/A</span>';
  const tierCell = a => `<b style="color:${a.tier === 'silver' ? '#5b6773' : a.tier === 'bronze' ? '#9a5320' : '#465868'}">${tierName(a.tier)}</b>`;
  const stCell = a => a.bronze.notEligible ? 'New faculty' : a.bronze.bronzeEligible ? 'Eligible' : 'Not Yet Eligible';
  const statusRows = top.map((a, i) => [i + 1, esc(a.p.name), esc(a.p.college), tierCell(a), a.totalCourses || '', a.silver.earned ? na : bronzeProgressText(a), a.silver.earned ? na : stCell(a)]);
  const status = cpdfTable(['#', 'Faculty', 'College', 'Tier', 'Courses', 'Bronze Progress', 'Bronze Status'], statusRows, { dirCol: 1 });
  const note = `<div class="cp-block" style="background:#e8f3fb;border:1px solid ${CPDF.accent};border-left:6px solid ${CPDF.primary};border-radius:8px;padding:14px 16px;margin:0 0 6px"><div style="font-weight:800;color:${CPDF.navy};font-size:14px;margin-bottom:4px">Important Note</div><div style="font-size:13px;line-height:1.55;color:${CPDF.text}">Faculty members who have not yet met the eligibility requirements for Bronze Tier will receive their individual Professional Development reports, providing details of their current progress and outstanding requirements.</div></div>`;
  const el = document.createElement('div');
  el.id = 'college-pdf-root';
  el.style.cssText = `position:fixed;left:-20000px;top:0;width:1100px;background:#fff;color:${CPDF.text};font-family:"Segoe UI",Tahoma,Arial,sans-serif;padding:0 10px 10px;box-sizing:border-box`;
  el.innerHTML = `
    <div class="cp-block" style="background:linear-gradient(110deg,${CPDF.navy},${CPDF.primary});color:#fff;border-radius:12px;padding:20px 24px;margin:0 0 16px;display:flex;justify-content:space-between;align-items:center">
      <div><div style="font-size:12px;letter-spacing:1.5px;text-transform:uppercase;opacity:.85">Ajman University \u00b7 Teaching &amp; Learning Center</div><div style="font-size:28px;font-weight:800;margin-top:4px">College PD Achievement Report</div></div>
      <div style="text-align:right"><div style="font-size:20px;font-weight:700">${esc(college)}</div><div style="font-size:13px;opacity:.9;margin-top:3px">${esc(yearText())} \u00b7 ${esc(genDate())}</div></div>
    </div>
    <div class="cp-block" style="display:flex;gap:12px;margin:0 0 16px">
      ${cpdfKpi('Total Faculty', n, 'In this report', '#fff', CPDF.navy).replace('border:1px solid rgba(0,0,0,.08)', `border:2px solid ${CPDF.primary}`)}
      ${cpdfKpi('Bronze Achievers', tc.bronze, pc(tc.bronze) + ' of faculty', 'linear-gradient(135deg,' + METAL.bronze.join(',') + ')', '#fff')}
      ${cpdfKpi('Silver Achievers', tc.silver, pc(tc.silver) + ' of faculty', 'linear-gradient(135deg,' + METAL.silver.join(',') + ')', '#26313b')}
      ${cpdfKpi('In Progress', inProg, 'Bronze not yet met', '#e8f3fb', CPDF.navy)}
    </div>
    ${cpdfSection('Tier Distribution', tierText)}
    ${tiers}
    ${cpdfSection('Faculty Participation', `<img src="${imgs.part}" style="width:100%;display:block;border:1px solid ${CPDF.line};border-radius:6px;margin-bottom:8px">${partTable}`)}
    ${cpdfSection('Completion Rates', `<img src="${imgs.comp}" style="width:100%;display:block;border:1px solid ${CPDF.line};border-radius:6px;margin-bottom:8px">${compTable}`)}
    ${cpdfSection('Faculty Participation and Completion Status', `<div id="cp-status">${status}</div>`)}
    ${note}`;
  return el;
}
async function buildCollegePdf() {
  if (!window.html2canvas || !window.jspdf || typeof Chart === 'undefined') throw new Error('The PDF libraries did not load.');
  const v = Object.assign({}, S.collegeView); v.cfgs = collegePdfCharts(v);
  const { tier, part, comp } = v.cfgs;
  // tier doughnut: metallic gradients (Silver silver, Bronze copper), same counts as the dashboard
  const tw = 420, th = 300;
  const gctx = document.createElement('canvas').getContext('2d');
  const metal = key => metalGradient(gctx, tw, th, METAL[key]);
  const keyOf = l => (l === 'Silver' ? 'silver' : l === 'Bronze' ? 'bronze' : 'none');
  const total = tier.data.datasets[0].data.reduce((s, x) => s + x, 0) || 1;
  tier.data.datasets[0].backgroundColor = tier.data.labels.map(l => metal(keyOf(l)));
  tier.data.datasets[0].borderColor = '#fff'; tier.data.datasets[0].borderWidth = 3;
  const dl = { id: 'dl', afterDatasetsDraw(ch) { const m = ch.getDatasetMeta(0), x = ch.ctx; x.save(); x.textAlign = 'center'; x.textBaseline = 'middle'; x.font = 'bold 15px Arial'; x.fillStyle = '#17232e';
    m.data.forEach((arc, i) => { const val = ch.data.datasets[0].data[i]; if (!val) return; const p = arc.tooltipPosition(); x.fillStyle = ch.data.labels[i] === 'Bronze' ? '#fff' : '#17232e'; x.fillText(val + ' (' + Math.round(val / total * 100) + '%)', p.x, p.y); }); x.restore(); } };
  tier.options = baseOptions(palette(true), { cutout: '48%', plugins: { legend: { display: false } } });
  tier.plugins = [dl];
  const imgs = {};
  { // doughnut needs the extra plugin, so it is drawn here rather than in chartToImage
    const c = document.createElement('canvas'); c.width = tw; c.height = th; c.style.width = tw + 'px'; c.style.height = th + 'px';
    const white = { id: 'bg', beforeDraw(ch) { const x = ch.ctx; x.save(); x.fillStyle = '#fff'; x.fillRect(0, 0, ch.width, ch.height); x.restore(); } };
    tier.options = Object.assign({}, tier.options, { responsive: false, animation: false, devicePixelRatio: 2 });
    const ch = new Chart(c, Object.assign({}, tier, { plugins: [white, dl] })); imgs.tier = c.toDataURL('image/jpeg', 0.93); ch.destroy();
  }
  part.data.datasets[0].backgroundColor = '#0a5c8c'; if (part.data.datasets[1]) part.data.datasets[1].backgroundColor = '#e8731a';
  imgs.part = chartToImage(part, 1000, 175);
  imgs.comp = chartToImage(comp, 1000, 175);
  const el = buildCollegePdfElement(v, imgs); document.body.appendChild(el);
  try {
    await Promise.all(Array.from(el.querySelectorAll('img')).map(i => i.complete ? 1 : new Promise(r => { i.onload = i.onerror = r; })));
    const SCALE = 1.5; const rootTop = el.getBoundingClientRect().top; const breaks = [];
    el.querySelectorAll('.cp-block').forEach(b => breaks.push(b.getBoundingClientRect().bottom - rootTop));
    el.querySelectorAll('.cp-row').forEach(b => breaks.push(b.getBoundingClientRect().bottom - rootTop));
    el.querySelectorAll('#cp-status tbody tr').forEach(r => breaks.push(r.getBoundingClientRect().bottom - rootTop));
    const lr = el.querySelector('#cp-link').getBoundingClientRect(); const link = { x: lr.left - el.getBoundingClientRect().left, y: lr.top - rootTop, w: lr.width, h: lr.height };
    el.querySelector('#cp-link').style.visibility = 'hidden';   // the button is redrawn as a native PDF button with a real link (below)
    const canvas = await window.html2canvas(el, { scale: SCALE, backgroundColor: '#ffffff', windowWidth: 1100, useCORS: true, logging: false });
    const { jsPDF } = window.jspdf; const doc = new jsPDF({ unit: 'pt', format: 'a4' });
    const W = 595, H = 842, M = 22, TOP = 34, BOT = 30;
    const pxPerPt = (canvas.width / SCALE) / (W - 2 * M); const availPx = (H - TOP - BOT) * pxPerPt; const totalPx = canvas.height / SCALE;
    // the tier descriptions and the button stay together with the doughnut where they fit; forbid breaks that would split a block
    const blocks = Array.from(el.querySelectorAll('.cp-block')).map(b => { const r = b.getBoundingClientRect(); return [r.top - rootTop, r.bottom - rootTop]; });
    const rowsB = Array.from(el.querySelectorAll('#cp-status tbody tr')).map(r => { const q = r.getBoundingClientRect(); return [q.top - rootTop, q.bottom - rootTop]; });
    const safe = b => !blocks.some(([t, e]) => b > t + 2 && b < e - 2 && !rowsB.some(([rt, re]) => Math.abs(re - b) < 2 || Math.abs(rt - b) < 2) );
    const pages = []; let pos = 0;
    while (pos < totalPx - 1) {
      let end = Math.min(totalPx, pos + availPx);
      if (end < totalPx) { const ok = breaks.filter(b => b > pos + availPx * 0.3 && b <= end + 0.5 && safe(b)); if (ok.length) end = Math.max.apply(null, ok); }
      pages.push([pos, end]); pos = end;
    }
    pages.forEach(([a, b], i) => {
      if (i) doc.addPage();
      const top = i ? TOP : 14;
      const h = Math.max(1, Math.round((b - a) * SCALE)); const tmp = document.createElement('canvas'); tmp.width = canvas.width; tmp.height = h;
      const ctx = tmp.getContext('2d'); ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, tmp.width, h); ctx.drawImage(canvas, 0, Math.round(a * SCALE), canvas.width, h, 0, 0, canvas.width, h);
      doc.addImage(tmp.toDataURL('image/jpeg', 0.93), 'JPEG', M, top, W - 2 * M, (b - a) / pxPerPt);
      if (i) { doc.setFillColor(10, 61, 98); doc.rect(0, 0, W, 24, 'F'); doc.setTextColor(255); doc.setFont('helvetica', 'bold'); doc.setFontSize(10); doc.text('College PD Achievement Report', M, 16); doc.setFont('helvetica', 'normal'); doc.setFontSize(8.5); doc.text((S.filters.college === 'all' ? 'All colleges' : S.filters.college) + '  |  ' + yearText(), W - M, 16, { align: 'right' }); }
      if (link.y >= a && link.y + link.h <= b + 1) {
        const bx = M + link.x / pxPerPt, by = top + (link.y - a) / pxPerPt, bw = link.w / pxPerPt, bh = link.h / pxPerPt;
        doc.setFillColor(10, 92, 140); doc.roundedRect(bx, by, bw, bh, 4, 4, 'F');
        const fs = 13 / pxPerPt * 1.05; doc.setFont('helvetica', 'bold'); doc.setFontSize(fs); doc.setTextColor(255, 255, 255);
        const label = 'Learn More About the AU PD Framework'; const tw = doc.getTextWidth(label); const ax = 3.2;      // arrow drawn as lines (Helvetica has no arrow glyph)
        const tx = bx + (bw - tw - ax * 2.6) / 2, ty = by + bh / 2 + fs * 0.33;
        doc.text(label, tx, ty, { align: 'left' }); const ex = tx + tw + 4, ey = by + bh / 2;
        doc.setDrawColor(255, 255, 255); doc.setLineWidth(0.8); doc.line(ex, ey, ex + ax * 1.6, ey); doc.line(ex + ax * 1.6 - ax * 0.7, ey - ax * 0.7, ex + ax * 1.6, ey); doc.line(ex + ax * 1.6 - ax * 0.7, ey + ax * 0.7, ex + ax * 1.6, ey);
        doc.link(bx, by, bw, bh, { url: PD_FRAMEWORK_URL });
      }
      doc.setTextColor(90, 105, 120); doc.setFont('helvetica', 'normal'); doc.setFontSize(8); doc.text('Generated ' + genDate() + '  |  Ajman University Teaching & Learning Center', M, H - 14); doc.text('Page ' + (i + 1) + ' of ' + pages.length, W - M, H - 14, { align: 'right' });
    });
    return doc;
  } finally { el.remove(); }
}
async function exportCollegePdf() {
  const v = S.collegeView; if (!v) return;
  try {
    setStatus('Building the PDF...');
    const doc = await buildCollegePdf();
    setStatus('PDF ready.'); doc.save('College-PD-report-' + fileStamp() + '.pdf'); return;
  } catch (e) { console.error(e); setStatus('Colour PDF failed, using the standard layout. ' + e.message, true); }
  return exportCollegePdfNative();
}
function exportIndividualPdfNative(mode) {
  const a = S.analyses.find(x => x.p.email === S.selected); if (!a) return;
  const pdf = new Pdf('Faculty PD Achievement Report', 'Ajman University | Teaching & Learning Center | ' + yearText() + ' | Generated ' + genDate());
  const sug = suggestions(a);
  pdf.h2('Profile');
  pdf.kv([['Name', latinOnly(a.p.name) || '(name in Arabic only)'], ['Email', a.p.email], ['College', a.p.college], ['Current tier', tierName(a.tier)]]);
  pdf.kpis([].concat(a.totalCourses ? [['Total courses', a.totalCourses]] : []).concat([['Discipline Specific Certificate submission', a.bronze.disciplineCount], ['Tier', tierName(a.tier)]]));
  pdf.h2('Tier progress');
  pdf.table(['Tier', 'Status', 'Note'], [
    ['Bronze', ucfirst(a.bronze.status), `Bronze Progress ${bronzeProgressFull(a)}; ${a.bronze.notEligible ? 'Not eligible (new faculty)' : a.bronze.earned ? 'Eligible' : 'Not Yet Eligible'}`],
    ['Silver', ucfirst(a.silver.status), a.silver.earned ? 'Awarded' : 'Application example and reflective statement pending']], [1, 1, 5]);
  pdf.p(BRONZE_RULE_TEXT);
  pdf.h2('Progress by theme');
  pdf.table(['Theme', 'Sessions', 'Status'], a.themes.filter(t => t.count > 0).map(t => [t.name, Math.min(t.count, RULES.bronzeSessionsPerTheme) + ' of ' + RULES.bronzeSessionsPerTheme, t.done ? 'Complete' : 'In progress']), [5, 1.2, 1.5]);
  pdf.h2('Completed requirements');
  a.themes.filter(t => t.badges.length).forEach(t => { pdf.p(t.name, { bold: true }); pdf.bullets(t.badges.map(b => `${b.name} (${fmtDate(b.date)})`)); });
  const aw = a.badges.filter(b => SILVER_AWARD_KEYS.includes(b.key)); if (aw.length) { pdf.p('Tier awards', { bold: true }); pdf.bullets(aw.map(b => `${b.name} (${fmtDate(b.date)})`)); }
  pdf.h2('Missing requirements and gap analysis');
  const bm = bronzeMissing(a);
  [['Bronze', bm], ['Silver', silverMissing(a)]].forEach(([l, items]) => { pdf.p(l, { bold: true }); pdf.bullets(items.length ? items.map(i => i.text + (i.pending ? ' (not in report)' : '')) : ['Nothing outstanding']); });
  pdf.h2('Progress advisor');
  if (a.bronze.notEligible) { pdf.p('New faculty members are not eligible for Bronze Tier.', { bold: true }); } else if (!a.bronze.earned) { pdf.p(`You are ${plural(sug.remaining, 'activity', 'activities')} away from achieving Bronze Tier.`, { bold: true }); if (sug.picks.length) pdf.bullets(sug.picks.slice(0, 5).map(x => `${x.badge.name} (${x.theme.short}, +1 requirement)`)); }
  else if (!a.silver.earned) pdf.p('Bronze Tier requirements met. Submit an application example and reflective statement to the TLC for Silver.');
  else pdf.p('Silver Tier achieved. Thank you for your contribution.');
  pdf.h2('Achievement timeline');
  pdf.table(['Date', 'Achievement', 'Theme'], a.badges.map(b => [fmtDate(b.date), b.name, S.themeMap[b.key] ? THEMES.find(t => t.id === S.themeMap[b.key]).short : (SILVER_AWARD_KEYS.includes(b.key) ? 'Tier award' : '')]), [1.3, 5, 2]);
  const fname = 'PD-report-' + (latinOnly(a.p.name).replace(/\s+/g, '-') || 'faculty') + '-' + fileStamp() + '.pdf';
  if (mode === 'email') return { a, fname, b64: pdf.base64() };
  pdf.save(fname);
}

/* ---- email the individual report (opens Outlook with the PDF attached) ---- */
function emailBody(a) {
  const nm = latinOnly(a.p.name) || 'Colleague'; const b = a.bronze; const L = [];
  const done = a.themes.filter(t => t.count >= RULES.bronzeSessionsPerTheme).map(t => t.short).join(', ');
  const stats = () => ['', '- Report generated: ' + genDate()]
    .concat(a.totalCourses ? ['- Course badges earned: ' + a.totalCourses] : [])
    .concat(a.silver.earned && !b.earned ? [] : ['- Bronze progress: ' + bronzeProgressFull(a) + ' (6 badges from 3 themes + 1 Discipline Specific Certificate submission badge)'])
    .concat(done ? ['- Themes completed: ' + done] : [])
    .concat(['- Discipline Specific Certificate submissions: ' + b.disciplineCount]);
  L.push('Dear ' + nm + ',', '');
  if (a.tier === 'silver') {
    L.push('Congratulations on reaching the Silver Tier of the AU Faculty Professional Development Framework. Thank you for your commitment to teaching and learning.');
    L.push.apply(L, stats());
    if (b.earned) L.push('', 'You have also met all Bronze Tier requirements.');
  } else if (a.tier === 'bronze') {
    L.push('Congratulations! You have achieved the Bronze Tier of the AU Faculty Professional Development Framework' + (b.via === 'emc' ? ', by completing all five Essentials of Moodle Certificate courses (EMC 1-5)' : '') + '.');
    L.push.apply(L, stats());
    L.push('', 'Your attached report has the details. To continue towards Silver Tier, please submit an application example with a reflective statement to the TLC.');
  } else if (b.notEligible) {
    L.push('Please find attached your AU Faculty Professional Development activity report.');
    L.push('', '- Report generated: ' + genDate());
    if (a.totalCourses) L.push('- Course badges earned: ' + a.totalCourses);
    L.push('', 'As a new faculty member you are not eligible for Bronze Tier. If you have any questions about your professional development pathway, please contact the Teaching & Learning Center.');
  } else {
    L.push('Please find attached your AU Faculty Professional Development progress report.');
    L.push.apply(L, stats());
    L.push('', BRONZE_RULE_TEXT);
    const sug = suggestions(a);
    if (sug.picks.length) { L.push('', 'Suggested next activities:'); sug.picks.forEach(x => L.push('- ' + x.badge.name + ' (' + x.theme.short + ')')); }
  }
  L.push('', 'If anything looks incorrect or you have completed activities that are not shown, please reply and we will review your record.', '', 'Kind regards,', 'Teaching and Learning Center', 'Ajman University');
  return L.join('\r\n');
}
const EMAIL_CC = 'tlc@ajman.ac.ae';
const emailSubject = a => a.tier === 'bronze' ? 'Congratulations on achieving Bronze Tier - your AU Faculty PD report' : a.tier === 'silver' ? 'Your AU Faculty PD report - Silver Tier' : 'Your AU Faculty PD progress report';
function b64ToBlob(b64, type) { const bin = atob(b64); const u8 = new Uint8Array(bin.length); for (let i = 0; i < bin.length; i++) u8[i] = bin.charCodeAt(i); return new Blob([u8], { type }); }
function downloadBlob(blob, name) { const l = document.createElement('a'); l.href = URL.createObjectURL(blob); l.download = name; document.body.appendChild(l); l.click(); l.remove(); }
/* Opens the mail app with the PDF attached through the system share sheet (Windows/macOS/mobile, HTTPS only).
   Where the browser cannot share files, falls back to a mailto draft and downloads the PDF to attach by hand. */
function wrap64(t) { return t.replace(/(.{76})/g, '$1\r\n'); }
function utf8b64(t) { let bin = ''; new TextEncoder().encode(t).forEach(c => { bin += String.fromCharCode(c); }); return btoa(bin); }
function emailIndividual(mode) {
  if (mode === 'dialog') return showEmailDialog();
  return sendEmail(mode);
}
const GRAPH_CLIENT_ID = '';   // optional: paste the Entra app (client) ID here so nobody is asked for it
let msalApp = null;
async function graphToken(clientId, scopes) {
  if (!window.msal) throw new Error('The Microsoft sign-in library did not load (check the internet connection).');
  if (!msalApp || msalApp.__cid !== clientId) {
    msalApp = new window.msal.PublicClientApplication({ auth: { clientId, authority: 'https://login.microsoftonline.com/organizations', redirectUri: location.origin + location.pathname }, cache: { cacheLocation: 'sessionStorage' } });
    msalApp.__cid = clientId; if (msalApp.initialize) await msalApp.initialize();
  }
  const req = { scopes: scopes || ['Mail.ReadWrite'] }; const acc = msalApp.getAllAccounts()[0];
  try { if (acc) return (await msalApp.acquireTokenSilent(Object.assign({ account: acc }, req))).accessToken; } catch (e) { /* sign in again */ }
  return (await msalApp.acquireTokenPopup(req)).accessToken;
}
async function createOutlookDraft(a, r, subject, body, win) {
  let cid = GRAPH_CLIENT_ID || ''; try { cid = cid || localStorage.getItem('pd_graph_client') || ''; } catch (e) { /* ignore */ }
  if (!cid) {
    cid = (window.prompt('One-time setup: paste the Application (client) ID of the Microsoft Entra app registration (see README, "Outlook draft").') || '').trim();
    if (!cid) { if (win) win.close(); setStatus('Outlook draft cancelled: no client ID entered.', true); return; }
    try { localStorage.setItem('pd_graph_client', cid); } catch (e) { /* ignore */ }
  }
  try {
    setStatus('Signing in to Microsoft 365 and creating the draft...');
    const tok = await graphToken(cid);
    const res = await fetch('https://graph.microsoft.com/v1.0/me/messages', {
      method: 'POST', headers: { Authorization: 'Bearer ' + tok, 'Content-Type': 'application/json' },
      body: JSON.stringify({ subject, body: { contentType: 'Text', content: body }, toRecipients: [{ emailAddress: { address: a.p.email } }], ccRecipients: [{ emailAddress: { address: EMAIL_CC } }],
        attachments: [{ '@odata.type': '#microsoft.graph.fileAttachment', name: r.fname, contentType: 'application/pdf', contentBytes: r.b64 }] })
    });
    if (!res.ok) throw new Error('Microsoft returned ' + res.status + ' ' + ((await res.text()).slice(0, 160)));
    const m = await res.json();
    if (win && m.webLink) win.location = m.webLink; else if (m.webLink) window.open(m.webLink, '_blank');
    setStatus('Draft created in your Outlook Drafts folder for ' + a.p.email + ' (Cc ' + EMAIL_CC + ', PDF attached). Check it and press Send.');
  } catch (e) {
    if (win) win.close();
    if (e && /AADSTS|consent|client/i.test(String(e.message || e))) { try { localStorage.removeItem('pd_graph_client'); } catch (x) { /* ignore */ } }
    setStatus('Could not create the Outlook draft: ' + (e && e.message ? e.message : e), true);
  }
}
async function sendEmail(mode) {
  const a = S.analyses.find(x => x.p.email === S.selected); if (!a) return;
  const gwin = mode === 'graph' ? window.open('about:blank', '_blank') : null;   // opened now so the pop-up blocker allows it
  const r = await exportIndividualPdf('email'); const blob = b64ToBlob(r.b64, 'application/pdf');
  const subject = emailSubject(a), body = emailBody(a).replace(/\r\n/g, '\n');
  const q = 'subject=' + encodeURIComponent(subject) + '&cc=' + encodeURIComponent(EMAIL_CC) + '&body=' + encodeURIComponent(body);
  if (mode === 'graph') { await createOutlookDraft(a, r, subject, body, gwin); return; }
  if (mode === 'web') {   // Outlook on the web: To, Cc, Subject and message filled in; attach the downloaded PDF
    downloadBlob(blob, r.fname);
    window.open('https://outlook.office.com/mail/deeplink/compose?to=' + encodeURIComponent(a.p.email) + '&' + q, '_blank', 'noopener');
    setStatus('Outlook on the web opened with To, Cc and Subject filled in. Attach the downloaded PDF (' + r.fname + ') and press Send.'); return;
  }
  if (mode === 'eml') {   // complete draft file: To, Cc, Subject, message and PDF attached; opens in Outlook as an unsent draft
    const bd = 'tlc-' + Date.now().toString(36);
    const eml = ['X-Unsent: 1', 'To: ' + a.p.email, 'Cc: ' + EMAIL_CC, 'Subject: ' + subject, 'MIME-Version: 1.0', 'Content-Type: multipart/mixed; boundary="' + bd + '"', '',
      '--' + bd, 'Content-Type: text/plain; charset=utf-8', 'Content-Transfer-Encoding: base64', '', wrap64(utf8b64(body.replace(/\n/g, '\r\n'))), '',
      '--' + bd, 'Content-Type: application/pdf; name="' + r.fname + '"', 'Content-Disposition: attachment; filename="' + r.fname + '"', 'Content-Transfer-Encoding: base64', '', wrap64(r.b64), '', '--' + bd + '--', ''].join('\r\n');
    downloadBlob(new Blob([eml], { type: 'message/rfc822' }), r.fname.replace(/\.pdf$/, '') + '.eml');
    setStatus('Open the downloaded draft (click it in the browser download list): Outlook shows an unsent email to ' + a.p.email + ', Cc ' + EMAIL_CC + ', PDF attached. Press Send. Tip: in the download list choose "Always open files of this type" so the next ones open straight in Outlook.'); return;
  }
  if (mode === 'mailto') {
    downloadBlob(blob, r.fname);
    location.href = 'mailto:' + encodeURIComponent(a.p.email) + '?' + q;
    setStatus('Your mail app opened with To, Cc and Subject filled in. Attach the downloaded PDF (' + r.fname + ') and press Send.'); return;
  }
  try { navigator.clipboard.writeText(a.p.email).catch(() => {}); } catch (e) { /* ignore */ }
  const file = new File([blob], r.fname, { type: 'application/pdf' });
  if (navigator.canShare && navigator.canShare({ files: [file] })) {
    try {
      await navigator.share({ files: [file], title: subject, text: body });
      setStatus('Pick Outlook in the share window (PDF attached). In the new email, replace To with ' + a.p.email + ' (already copied: just paste), add Cc ' + EMAIL_CC + ' and the subject, then press Send.'); return;
    } catch (e) { if (e && e.name === 'AbortError') { setStatus('Email cancelled.'); return; } }
  }
  setStatus('This browser cannot attach files from the share window. Use "Outlook on the web" or "Mail app" in the email window.', true);
}
/* ---- Email every faculty member in the current College list (Outlook / Microsoft 365) ---- */
const sleep = ms => new Promise(r => setTimeout(r, ms));
function graphClientId() {
  let cid = GRAPH_CLIENT_ID || ''; try { cid = cid || localStorage.getItem('pd_graph_client') || ''; } catch (e) { /* ignore */ }
  if (!cid) {
    cid = (window.prompt('One-time setup: paste the Application (client) ID of the Microsoft Entra app registration (see OUTLOOK_SETUP.md).') || '').trim();
    if (cid) { try { localStorage.setItem('pd_graph_client', cid); } catch (e) { /* ignore */ } }
  }
  return cid;
}
async function graphCall(cid, method, url, body, scopes) {
  for (let i = 0; i < 4; i++) {
    const tok = await graphToken(cid, scopes);
    const res = await fetch('https://graph.microsoft.com/v1.0' + url, { method, headers: { Authorization: 'Bearer ' + tok, 'Content-Type': 'application/json' }, body: body ? JSON.stringify(body) : undefined });
    if ([429, 503, 504].includes(res.status)) { await sleep((+res.headers.get('Retry-After') || 5) * 1000); continue; }   // Microsoft asks us to slow down
    return res;
  }
  throw new Error('Microsoft is busy. Try again in a few minutes.');
}
const graphMessage = (a, r, subject, body, toOverride) => ({ subject, body: { contentType: 'Text', content: body }, toRecipients: [{ emailAddress: { address: toOverride || a.p.email } }], ccRecipients: toOverride ? [] : [{ emailAddress: { address: EMAIL_CC } }], attachments: [{ '@odata.type': '#microsoft.graph.fileAttachment', name: r.fname, contentType: 'application/pdf', contentBytes: r.b64 }] });
let bulkCancel = false;
function showBulkDialog() {
  const v = S.collegeView; if (!v || !v.list.length) { setStatus('There is nobody in the current list to email.', true); return; }
  const list = v.list.filter(a => a.p.email); const tc = v.tc;
  let d = $('#bulk-dialog'); if (!d) { d = document.createElement('dialog'); d.id = 'bulk-dialog'; d.className = 'email-dialog'; document.body.appendChild(d); d.addEventListener('click', e => { const m = e.target.closest('[data-bulk]'); if (m) runBulk(m.dataset.bulk, d); if (e.target.closest('[data-close]') && !d.dataset.busy) d.close(); if (e.target.closest('[data-stop]')) bulkCancel = true; }); }
  const who = list.slice(0, 6).map(a => esc(latinOnly(a.p.name) || a.p.email)).join(', ') + (list.length > 6 ? ' and ' + (list.length - 6) + ' more' : '');
  d.dataset.busy = ''; d.innerHTML = `<h2>Email reports to ${list.length} faculty</h2>
    <p class="small muted">Each person gets their own report as a coloured PDF, To = their email, Cc = ${esc(EMAIL_CC)}. Bronze achievers are told they achieved Bronze. List: ${who}. It follows the College and Badge status filters you have set (${tc.bronze || 0} Bronze, ${tc.silver || 0} Silver, ${tc.none || 0} in progress).</p>
    <p class="small" style="background:#fff8e1;border:1px solid #f0d78c;border-radius:8px;padding:8px 10px">Recommended: <b>1)</b> Send a test to yourself. <b>2)</b> Create drafts for all, check them in Outlook Drafts. Or <b>3)</b> send directly. About 3 seconds per person; keep this tab open and in front.</p>
    <div id="bulk-progress" class="small" role="status"></div>
    <div class="actions" style="margin-top:12px">
      <button class="btn" type="button" data-bulk="test">1. Send a test to me</button>
      <button class="btn btn-primary" type="button" data-bulk="draft">2. Create drafts for all ${list.length}</button>
      <button class="btn" type="button" data-bulk="send">3. Send to all ${list.length} now</button>
      <button class="btn" type="button" data-stop hidden>Stop</button>
      <button class="btn" type="button" data-close>Close</button>
    </div>`;
  d.showModal();
}
async function runBulk(mode, d) {
  const v = S.collegeView; const list = v.list.filter(a => a.p.email); const prog = $('#bulk-progress'); const say = t => { prog.textContent = t; };
  if (mode === 'send' && !window.confirm('Send ' + list.length + ' emails now from your Outlook account? This cannot be undone.')) return;
  const cid = graphClientId(); if (!cid) { say('Cancelled: no client ID entered.'); return; }
  const scopes = mode === 'send' || mode === 'test' ? ['Mail.Send'] : ['Mail.ReadWrite'];
  bulkCancel = false; d.dataset.busy = '1'; $$('[data-bulk],[data-close]', d).forEach(b => { b.disabled = true; }); $('[data-stop]', d).hidden = false;
  const prevView = S.view, prevSel = S.selected; const log = []; let ok = 0, fail = 0;
  try {
    let me = null;
    if (mode === 'test') { const r = await graphCall(cid, 'GET', '/me?$select=mail,userPrincipalName', null, ['User.Read']); const j = await r.json(); me = (j.mail || j.userPrincipalName || '').toLowerCase(); if (!me) throw new Error('Could not read your own email address.'); }
    const targets = mode === 'test' ? [list[0]] : list;
    showView('individual', true);
    for (let i = 0; i < targets.length; i++) {
      if (bulkCancel) break;
      const a = targets[i]; say((mode === 'test' ? 'Test' : (mode === 'send' ? 'Sending' : 'Creating draft')) + ' ' + (i + 1) + ' of ' + targets.length + ': ' + (latinOnly(a.p.name) || a.p.email) + '   (done ' + ok + ', failed ' + fail + ')');
      try {
        S.selected = a.p.email; renderIndividual(); await sleep(80);
        const r = await exportIndividualPdf('email'); if (!r) throw new Error('Report could not be built.');
        const subject = (mode === 'test' ? '[TEST] ' : '') + emailSubject(a), body = emailBody(a).replace(/\r\n/g, '\n');
        const msg = graphMessage(a, r, subject, body, mode === 'test' ? me : null);
        const res = mode === 'draft' ? await graphCall(cid, 'POST', '/me/messages', msg, scopes) : await graphCall(cid, 'POST', '/me/sendMail', { message: msg, saveToSentItems: true }, scopes);
        if (!res.ok) throw new Error('Microsoft returned ' + res.status + ' ' + ((await res.text()).slice(0, 120)));
        ok++; log.push([a.p.email, a.p.name, mode === 'draft' ? 'Draft created' : mode === 'test' ? 'Test sent to ' + me : 'Sent', '', new Date().toISOString()]);
      } catch (e) { fail++; log.push([a.p.email, a.p.name, 'FAILED', String(e.message || e).replace(/[\r\n,]+/g, ' '), new Date().toISOString()]); }
    }
    const what = mode === 'draft' ? 'drafts created' : mode === 'test' ? 'test sent to ' + me : 'emails sent';
    say((bulkCancel ? 'Stopped. ' : 'Finished. ') + ok + ' ' + what + (fail ? ', ' + fail + ' failed (see the log)' : '') + '.');
    setStatus(prog.textContent);
  } catch (e) { say('Could not continue: ' + (e.message || e)); setStatus('Bulk email stopped: ' + (e.message || e), true); }
  S.selected = prevSel; showView(prevView, true);
  d.dataset.busy = ''; $$('[data-bulk],[data-close]', d).forEach(b => { b.disabled = false; }); $('[data-stop]', d).hidden = true;
  if (log.length) { const csv = [['Email', 'Name', 'Result', 'Detail', 'Time']].concat(log).map(r => r.map(x => '"' + String(x == null ? '' : x).replace(/"/g, '""') + '"').join(',')).join('\r\n'); downloadBlob(new Blob(['﻿' + csv], { type: 'text/csv' }), 'Email-log-' + fileStamp() + '.csv'); }
}
function showEmailDialog() {
  const a = S.analyses.find(x => x.p.email === S.selected); if (!a) return;
  let d = $('#email-dialog');
  if (!d) {
    d = document.createElement('dialog'); d.id = 'email-dialog'; d.className = 'email-dialog';
    document.body.appendChild(d);
    d.addEventListener('click', e => {
      const c = e.target.closest('[data-copy]'); if (c) { try { navigator.clipboard.writeText(c.dataset.copy); c.textContent = 'Copied'; } catch (x) { /* ignore */ } return; }
      const m = e.target.closest('[data-send]'); if (m) { d.close(); sendEmail(m.dataset.send); return; }
      if (e.target.closest('[data-close]')) d.close();
    });
  }
  const row = (k, v) => `<div class="erow"><span class="ek">${k}</span><span class="ev">${esc(v)}</span><button class="btn" type="button" data-copy="${esc(v)}">Copy</button></div>`;
  d.innerHTML = `<h2>Email the report</h2><p class="small muted">The PDF report is created for ${esc(latinOnly(a.p.name) || a.p.email)}. Nothing is sent until you press Send in Outlook. Open in Outlook fills in everything, including the PDF. Outlook on the web fills in To, Cc and Subject only.</p>
    <p class="small" style="background:#fff8e1;border:1px solid #f0d78c;border-radius:8px;padding:8px 10px;margin:8px 0"><b>One-time setup so the draft opens by itself:</b> after the first download, click the arrow or "..." next to the file in the browser's download list and choose <b>Always open files of this type</b>. From then on, one click opens the filled draft in Outlook.</p>
    ${row('To', a.p.email)}${row('Cc', EMAIL_CC)}${row('Subject', emailSubject(a))}
    <div class="actions" style="margin-top:14px">
      <button class="btn" type="button" data-send="web" title="Outlook on the web with To, Cc, Subject and message filled in. The PDF is downloaded: attach it.">Outlook on the web</button>
      <button class="btn btn-primary" type="button" data-send="graph" title="Signs in with your Microsoft 365 account and saves a complete draft (To, Cc, Subject, message, PDF) in your Outlook Drafts, then opens it. No download.">Create draft in Outlook (Microsoft 365)</button>
      <button class="btn" type="button" data-send="eml" title="Opens in Outlook with To, Cc, Subject, message and the PDF attached.">Open in Outlook (all filled)</button>
      <button class="btn" type="button" data-send="mailto" title="Default mail app with To, Cc, Subject filled; attach the downloaded PDF.">Mail app</button>
      <button class="btn" type="button" data-send="share" title="PDF attached automatically. Outlook picks the To and Subject, so replace the To with the faculty address (copied for you).">Share window (PDF attached)</button>
      <button class="btn" type="button" data-close>Close</button>
    </div>`;
  d.showModal();
}
function exportIndividualXlsx() {
  const a = S.analyses.find(x => x.p.email === S.selected); if (!a) return;
  const wb = XLSX.utils.book_new();
  const add = (name, aoa, widths) => { const ws = XLSX.utils.aoa_to_sheet(aoa); ws['!cols'] = widths.map(w => ({ wch: w })); XLSX.utils.book_append_sheet(wb, ws, name); };
  add('Profile', [['Field', 'Value'], ['Name', a.p.name], ['Email', a.p.email], ['College', a.p.college], ['Year filter', yearText()], ['Current tier', tierName(a.tier)], ['Report generated', genDate()]].concat(a.totalCourses ? [['Total courses', a.totalCourses]] : []).concat([['Discipline Specific Certificate submissions', a.bronze.disciplineCount], ['Bronze requirement', BRONZE_RULE_TEXT]]), [40, 70]);
  add('Tiers', [['Tier', 'Status', 'Note'], ['Bronze', a.bronze.status, `Bronze Progress ${bronzeProgressFull(a)}; ${a.bronze.notEligible ? 'Not eligible (new faculty)' : a.bronze.earned ? 'Eligible' : 'Not Yet Eligible'}`], ['Silver', a.silver.status, a.silver.earned ? 'Awarded' : 'Evidence pending']], [10, 12, 70]);
  add('Themes', [['Theme', 'Sessions completed', 'Sessions needed', 'Complete']].concat(a.themes.filter(t => t.count > 0).map(t => [t.name, Math.min(t.count, RULES.bronzeSessionsPerTheme), RULES.bronzeSessionsPerTheme, t.done ? 'Yes' : 'No'])), [55, 18, 16, 10]);
  add('Badges', [['Badge', 'Theme', 'Date earned', 'Delivery']].concat(a.badges.map(b => [b.name, S.themeMap[b.key] ? THEMES.find(t => t.id === S.themeMap[b.key]).name : '', b.date ? fmtDate(b.date) : '', b.delivery])), [60, 45, 16, 14]);
  const miss = []; [['Bronze', bronzeMissing(a)], ['Silver', silverMissing(a)]].forEach(([t, items]) => items.forEach(i => miss.push([t, i.text, i.pending ? 'Not in report' : ''])));
  add('Missing', [['Tier', 'Requirement', 'Data note']].concat(miss), [10, 80, 16]);
  XLSX.writeFile(wb, 'PD-report-' + (latinOnly(a.p.name).replace(/\s+/g, '-') || 'faculty') + '-' + fileStamp() + '.xlsx');
}
function facultyRows(list) {
  return [['Name', 'Email', 'College', 'Tier', 'Bronze Progress (6 + 1)', 'Bronze Status', 'Discipline Specific Certificate submissions', 'Courses', 'Active', 'Last badge date'].concat(THEMES.map(t => t.short + ' sessions'))]
    .concat(list.map(a => [a.p.name, a.p.email, a.p.college, tierName(a.tier), bronzeProgressFull(a), a.bronze.eligible ? 'Eligible \u2705' : 'Not Yet Eligible', a.bronze.disciplineCount, a.totalCourses, a.active ? 'Yes' : 'No', a.lastDate ? fmtDate(a.lastDate) : ''].concat(a.themes.map(t => nz(t.count)))));
}
function exportCollegePdfNative() {
  const v = S.collegeView; const pdf = new Pdf('College PD Achievement Report', `Ajman University | ${yearText()} | College: ${S.filters.college === 'all' ? 'All' : S.filters.college} | Generated ${genDate()}`);
  pdf.kpis([['Total faculty', v.list.length]].concat(v.tc.bronze ? [['Bronze', v.tc.bronze]] : []).concat(v.tc.silver ? [['Silver', v.tc.silver]] : []).concat(v.tc.none ? [['In progress', v.tc.none]] : []).concat([['Discipline submissions', v.list.filter(a => a.bronze.disciplineCount > 0).length]]));
  const imgs = renderToImages(collegeCharts(v.list, v.tc));
  pdf.h2('Tier distribution and badge achievement'); pdf.image(imgs.tier, 300); pdf.image(imgs.badge);
  pdf.h2('Participation and completion rates'); pdf.image(imgs.part); pdf.image(imgs.comp);
  pdf.h2('Leaderboard: top faculty');
  pdf.table(['#', 'Faculty', 'College', 'Tier', 'Courses', 'Bronze Progress', 'Bronze Status'], v.list.slice().sort((x, y) => y.tierRank - x.tierRank || y.progress - x.progress || y.totalCourses - x.totalCourses).slice(0, 10).map((a, i) => [i + 1, latinOnly(a.p.name) || a.p.email, a.p.college, tierName(a.tier), nz(a.totalCourses), bronzeProgressText(a), a.bronze.eligible ? 'Eligible' : 'Not Yet Eligible']), [0.5, 3, 3.6, 1.2, 1, 1.3, 1.6]);
  pdf.h2('Bronze Tier report');
  const elig = v.list.filter(a => a.bronze.eligible).sort((x, y) => String(x.p.name).localeCompare(String(y.p.name)));
  pdf.p(`${elig.length} of ${v.list.length} faculty are Bronze eligible. ${BRONZE_RULE_TEXT} Report generated: ${genDate()}.`);
  if (elig.length) pdf.table(['#', 'Faculty', 'College', 'Bronze Progress'], elig.map((a, i) => [i + 1, latinOnly(a.p.name) || a.p.email, a.p.college, bronzeProgressFull(a)]), [0.5, 3.3, 3.8, 2]);
  pdf.h2('Leaderboard: top ' + v.groupLabel.toLowerCase() + 's');
  pdf.table(['#', v.groupLabel, 'Faculty', 'Bronze or higher', 'Avg Bronze progress'], v.byGroup.slice().sort((x, y) => y.avgPts - x.avgPts).slice(0, 10).map((g, i) => [i + 1, g.name, g.n, Math.round(g.rate * g.n), g.avgPts.toFixed(1) + '/7']), [0.5, 4.2, 1.2, 1.8, 2]);
  const ins = collegeInsights(v.list, v.byGroup, v.groupLabel);
  pdf.h2('Insights'); pdf.p('Strengths', { bold: true }); pdf.bullets(ins.strengths); pdf.p('Gaps', { bold: true }); pdf.bullets(ins.gaps); pdf.p('Recommendations', { bold: true }); pdf.bullets(ins.recs);
  pdf.save('College-PD-report-' + fileStamp() + '.pdf');
}
function exportCollegeXlsx() {
  const v = S.collegeView; const wb = XLSX.utils.book_new();
  const ins = collegeInsights(v.list, v.byGroup, v.groupLabel);
  const sum = [['Measure', 'Value'], ['Report generated', genDate()], ['Year', yearText()], ['College filter', S.filters.college], ['Total faculty', v.list.length], ['Bronze achievers', v.tc.bronze], ['Silver achievers', v.tc.silver], ['In progress', v.tc.none], ['Faculty with a Discipline Specific Certificate submission', v.list.filter(a => a.bronze.disciplineCount > 0).length], ['Bronze requirement', BRONZE_RULE_TEXT], [], ['Strengths'], ...ins.strengths.map(s => [s]), [], ['Gaps'], ...ins.gaps.map(s => [s]), [], ['Recommendations'], ...ins.recs.map(s => [s])];
  const add = (n, aoa, w) => { const ws = XLSX.utils.aoa_to_sheet(aoa); ws['!cols'] = w.map(x => ({ wch: x })); XLSX.utils.book_append_sheet(wb, ws, n); };
  add('Summary', sum, [40, 60]);
  add('Faculty', facultyRows(v.list), [34, 30, 40, 12, 22, 18, 12, 9, 8, 14, 12, 12, 12, 12, 12]);
  const byN = (x, y) => (y.bronze.eligible - x.bronze.eligible) || (y.bronze.totalBronzeProgress - x.bronze.totalBronzeProgress) || String(x.p.name).localeCompare(String(y.p.name));
  add('Bronze Tier', [['Name', 'Email', 'College', 'Themes complete', 'Themes started', 'Learning Design', 'Assessment & Feedback', 'Inclusive Teaching', 'Digital Pedagogy', 'Reflective Practice', 'Discipline Specific Certificate submissions', 'Bronze Progress (6 + 1)', 'Bronze Status', 'Missing requirements']].concat(v.list.slice().sort(byN).map(a => [a.p.name, a.p.email, a.p.college, nz(Math.min(a.bronze.themesMet, 3)), a.bronze.shown.map(t => t.short + ' ' + t.count).join(', '), nz(a.bronze.themeCounts.LD), nz(a.bronze.themeCounts.AF), nz(a.bronze.themeCounts.IT), nz(a.bronze.themeCounts.DP), nz(a.bronze.themeCounts.RP), a.bronze.via === 'emc' ? 'Via EMC' : a.bronze.disciplineCount, bronzeProgressFull(a), a.bronze.eligible ? 'Eligible \u2705' : 'Not Yet Eligible', a.bronze.missing.join('; ')])), [34, 30, 40, 16, 30, 14, 18, 16, 16, 16, 16, 15, 18, 100]);
  add(v.groupLabel + 's', [[v.groupLabel, 'Faculty', 'No tier', 'Bronze', 'Silver', 'Average Bronze progress (of 7)']].concat(v.byGroup.map(g => [g.name, g.n, nz(g.tiers.none), nz(g.tiers.bronze), nz(g.tiers.silver), +g.avgPts.toFixed(1)])), [44, 9, 9, 9, 9, 26]);
  const bc = new Map(); v.list.forEach(a => a.badges.forEach(b => bc.set(b.name, (bc.get(b.name) || 0) + 1)));
  add('Badges', [['Badge', 'Faculty']].concat(Array.from(bc).sort((a, b) => b[1] - a[1])), [70, 10]);
  XLSX.writeFile(wb, 'College-PD-report-' + fileStamp() + '.xlsx');
}
/* ==========================================================================
   FACULTY SELF-SERVICE PAGE: one HTML file, built once from the three reports. Each faculty member types their own email
   address and sees only their own result. Records are encrypted (AES-GCM, key derived from the email address) so the file
   itself does not list names or results; the page asks nothing else and shows nothing else.
   ========================================================================== */
const PORTAL_CONTACT = 'm.manakavalan@ajman.ac.ae';
const normId = v => String(v == null ? '' : v).toLowerCase().replace(/[^a-z0-9]/g, '').replace(/^0+/, '');
async function portalKey(email, saltB64, empId) {
  const enc = new TextEncoder(); const salt = Uint8Array.from(atob(saltB64), c => c.charCodeAt(0));
  const base = await crypto.subtle.importKey('raw', enc.encode(email + '|' + normId(empId)), 'PBKDF2', false, ['deriveBits', 'deriveKey']);
  const bits = await crypto.subtle.deriveBits({ name: 'PBKDF2', salt, iterations: 120000, hash: 'SHA-256' }, base, 512);
  const b = new Uint8Array(bits);
  return { id: Array.from(b.slice(0, 16)).map(x => x.toString(16).padStart(2, '0')).join(''), key: await crypto.subtle.importKey('raw', b.slice(32, 64), 'AES-GCM', false, ['encrypt', 'decrypt']) };
}
function portalRecord(a) {
  const b = a.bronze; const fmt = d => d ? fmtDate(d) : '';
  if (a.p.newFaculty && nfEmailSet().has(a.p.email)) {          // new faculty: programme progress only, no tier information
    const ent = newFacultyRoster().find(e => e.email === a.p.email); const pr = nfProgress(ent);
    return { kind: 'nf', name: ent.name, college: ent.college, done: pr.done, total: pr.total, status: nfStatusText(pr), deadline: NF_DEADLINE_TEXT, left: nfDeadlineText(pr),
      reqs: pr.reqs.map(r => ({ name: r.name, done: r.done, date: r.date ? fmt(r.date) : '', count: r.count, of: r.of, children: r.children ? r.children.map(k => ({ name: k.name, done: k.done, date: k.date ? fmt(k.date) : '' })) : null })), year: yearText(), generated: genDate() };
  }
  return {
    name: (latinOnly(a.p.name) || a.p.name).replace(/\s+[.\-]+$/, ''), college: a.p.college, tier: a.tier, newFaculty: !!b.notEligible, bronzeEarned: !!b.earned, via: b.via || '',
    progress: bronzeProgressText(a), breakdown: bronzeBreakdown(a), need: BRONZE_NEED, discipline: b.disciplineCount || 0, silver: !!a.silver.earned,
    themes: a.themes.map(t => ({ name: t.name, count: Math.min(t.count, RULES.bronzeSessionsPerTheme), need: RULES.bronzeSessionsPerTheme, done: t.count >= RULES.bronzeSessionsPerTheme })),
    missing: b.missing.slice(), completed: a.themes.filter(t => t.badges.length).map(t => ({ theme: t.name, badges: t.badges.map(x => x.name + (x.date ? ' (' + fmt(x.date) + ')' : '')) })),
    awards: a.badges.filter(x => SILVER_AWARD_KEYS.includes(x.key)).map(x => x.name + (x.date ? ' (' + fmt(x.date) + ')' : '')),
    year: yearText(), generated: genDate()
  };
}
async function buildFacultyPortal() {
  if (!S.loaded || !window.crypto || !crypto.subtle) { setStatus('Load the badge report (with the Employee ID column) first (and open the dashboard over https or from a local file).', true); return; }
  setStatus('Building the faculty page...');
  const salt = btoa(String.fromCharCode.apply(null, crypto.getRandomValues(new Uint8Array(16))));
  const enc = new TextEncoder(); const recs = {};
  let noId = 0;
  for (const a of S.analyses) {
    if (!normId(a.p.empId)) { noId++; continue; }       // no Employee ID in the badge report: cannot be verified, so not included
    const { id, key } = await portalKey(a.p.email, salt, a.p.empId);
    const iv = crypto.getRandomValues(new Uint8Array(12));
    const ct = new Uint8Array(await crypto.subtle.encrypt({ name: 'AES-GCM', iv }, key, enc.encode(JSON.stringify(portalRecord(a)))));
    const all = new Uint8Array(iv.length + ct.length); all.set(iv); all.set(ct, iv.length);
    let bin = ''; all.forEach(c => { bin += String.fromCharCode(c); }); recs[id] = btoa(bin);
  }
  const data = JSON.stringify({ salt, recs, contact: PORTAL_CONTACT, year: yearText(), generated: genDate() });
  const html = PORTAL_TEMPLATE.replace('/*__DATA__*/null', () => data.replace(/</g, '\\u003c'));
  downloadBlob(new Blob([html], { type: 'text/html' }), 'AU-Faculty-PD-Progress-' + fileStamp() + '.html');
  setStatus(`Faculty page created for ${S.analyses.length - noId} faculty.` + (noId ? ` ${noId} faculty have no Employee ID in the badge report and are not included.` : '') + ' Publish this one file.');
}
const PORTAL_TEMPLATE = String.raw`<!DOCTYPE html>
<html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>AU Faculty PD Progress</title>
<style>
*{box-sizing:border-box}body{margin:0;font-family:"Segoe UI",Tahoma,Arial,sans-serif;background:#eef3f8;color:#17232e}
.wrap{max-width:760px;margin:0 auto;padding:22px 14px 40px}
.head{background:linear-gradient(110deg,#0a3d62,#0a5c8c);color:#fff;border-radius:14px;padding:20px 22px;margin-bottom:16px}
.head small{letter-spacing:1.4px;text-transform:uppercase;opacity:.85;font-size:11px}.head h1{margin:4px 0 0;font-size:24px}
.card{background:#fff;border:1px solid #d3dde6;border-radius:12px;padding:18px 20px;margin-bottom:14px}
label{font-weight:700;display:block;margin-bottom:6px}
input[type=email],input[type=text]{width:100%;padding:12px 14px;font-size:16px;border:2px solid #b9c8d6;border-radius:9px}
input[type=email]:focus,input[type=text]:focus{outline:none;border-color:#0a5c8c}
.btn{background:#0a5c8c;color:#fff;border:0;border-radius:9px;padding:12px 22px;font-size:15px;font-weight:700;cursor:pointer;margin-top:12px}
.btn.alt{background:#fff;color:#0a5c8c;border:2px solid #0a5c8c}
a.btn{display:inline-block;text-decoration:none}
.cta{border-left:7px solid #0a5c8c}
.msg{padding:12px 14px;border-radius:9px;margin-top:12px;font-size:14px}.err{background:#fdecea;border:1px solid #e6a39b}
.banner{border-radius:12px;padding:16px 18px;margin-bottom:14px;font-size:15px;line-height:1.5}
.b-bronze{background:#fbeede;border:1px solid #d9a46a;border-left:7px solid #b8692b}
.b-silver{background:#eef1f4;border:1px solid #aab4be;border-left:7px solid #8a949f}
.b-prog{background:#e8f3fb;border:1px solid #8fc4e6;border-left:7px solid #0a5c8c}
.b-new{background:#f3f6f9;border:1px solid #c4cfd9;border-left:7px solid #6b7c8c}
h2{font-size:16px;margin:0 0 10px;color:#0a3d62}
.bar{height:12px;background:#dfe8f0;border-radius:6px;overflow:hidden;margin:6px 0 4px}.bar i{display:block;height:100%;background:#0a5c8c}
table{width:100%;border-collapse:collapse;font-size:14px}th{background:#0a3d62;color:#fff;text-align:left;padding:8px}td{padding:8px;border-bottom:1px solid #e1e8ef}
.ok{color:#1b7a3a;font-weight:700}.todo{color:#a45a00;font-weight:700}
ul{margin:6px 0 0;padding-left:20px}li{margin:4px 0}.muted{color:#5a6978;font-size:13px}
.foot{font-size:13px;color:#465868;margin-top:8px}
@media print{body{background:#fff}.noprint{display:none!important}.card,.banner{break-inside:avoid}}
</style></head><body><div class="wrap">
<div class="head"><small>Ajman University &middot; Teaching &amp; Learning Center</small><h1>My Professional Development Progress</h1></div>
<div class="card noprint" id="login"><label for="em">Enter your university email address</label>
<input type="email" id="em" placeholder="name@ajman.ac.ae" autocomplete="email">
<label for="eid" style="margin-top:12px">Enter your employee ID</label>
<input type="text" id="eid" inputmode="text" placeholder="Employee ID" autocomplete="off" style="width:100%;padding:12px 14px;font-size:16px;border:2px solid #b9c8d6;border-radius:9px">
<button class="btn" id="go">View my report</button><div id="err"></div></div>
<div id="out"></div>
<p class="foot" id="help"></p>
</div>
<script>
var DATA=/*__DATA__*/null;
function el(id){return document.getElementById(id)}
function esc(t){return String(t==null?'':t).replace(/[&<>"]/g,function(c){return {'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]})}
el('help').innerHTML='If you need any assistance, please contact <a href="mailto:'+esc(DATA.contact)+'">'+esc(DATA.contact)+'</a>.';
function normId(v){return String(v==null?'':v).toLowerCase().replace(/[^a-z0-9]/g,'').replace(/^0+/,'')}
async function derive(email,eid){
  var enc=new TextEncoder(),salt=Uint8Array.from(atob(DATA.salt),function(c){return c.charCodeAt(0)});
  var base=await crypto.subtle.importKey('raw',enc.encode(email+'|'+normId(eid)),'PBKDF2',false,['deriveBits']);
  var b=new Uint8Array(await crypto.subtle.deriveBits({name:'PBKDF2',salt:salt,iterations:120000,hash:'SHA-256'},base,512));
  return {id:Array.prototype.map.call(b.slice(0,16),function(x){return ('0'+x.toString(16)).slice(-2)}).join(''),key:await crypto.subtle.importKey('raw',b.slice(32,64),'AES-GCM',false,['decrypt'])};
}
async function lookup(){
  var email=el('em').value.trim().toLowerCase(),eid=el('eid').value.trim();el('err').innerHTML='';el('out').innerHTML='';
  if(!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)){el('err').innerHTML='<div class="msg err">Please enter a valid email address.</div>';return}
  if(!normId(eid)){el('err').innerHTML='<div class="msg err">Please enter your employee ID.</div>';return}
  el('go').disabled=true;el('go').textContent='Checking...';
  try{
    var k=await derive(email,eid),rec=DATA.recs[k.id],lock=getLock();
    if(lock&&k.id!==lock){el('err').innerHTML='<div class="msg err">This browser has already been used to view another faculty member\'s report, so it cannot be used for a different email address. Please contact <a href="mailto:'+esc(DATA.contact)+'">'+esc(DATA.contact)+'</a> if you need help.</div>';return}
    if(!rec){el('err').innerHTML='<div class="msg err">We could not find a record matching this email address and employee ID. Please check both, or contact <a href="mailto:'+esc(DATA.contact)+'">'+esc(DATA.contact)+'</a>.</div>';return}
    var raw=Uint8Array.from(atob(rec),function(c){return c.charCodeAt(0)});
    var pt=await crypto.subtle.decrypt({name:'AES-GCM',iv:raw.slice(0,12)},k.key,raw.slice(12));
    setLock(k.id);show(JSON.parse(new TextDecoder().decode(pt)));
  }catch(e){el('err').innerHTML='<div class="msg err">Something went wrong. Please try again or contact <a href="mailto:'+esc(DATA.contact)+'">'+esc(DATA.contact)+'</a>.</div>'}
  finally{el('go').disabled=false;el('go').textContent='View my report'}
}
function getLock(){try{return localStorage.getItem('au-pd-lock')||''}catch(e){return ''}}
function setLock(v){try{localStorage.setItem('au-pd-lock',v)}catch(e){}}
function resetForm(){el('out').innerHTML='';el('em').value='';el('err').innerHTML='';el('em').focus()}
function showNF(r){
  var h='',nm=esc(r.name),pct=Math.round(r.done/r.total*100);
  if(r.done===r.total)h+='<div class="banner b-silver" style="background:#e9f6ee;border-color:#8fcca3;border-left-color:#1b7a3a"><b>Congratulations, '+nm+'!</b><br>You have completed all the new faculty professional development requirements.</div>';
  else h+='<div class="banner b-prog"><b>Hello '+nm+',</b><br>Here is your new faculty professional development progress. Please complete all requirements on or before <b>'+esc(r.deadline)+'</b>. '+esc(r.left)+'.</div>';
  h+='<div class="card"><h2>Your progress</h2><div><b>'+r.done+' of '+r.total+' requirements completed</b></div><div class="bar"><i style="width:'+pct+'%"></i></div></div>';
  var doneL=[],todoL=[];
  r.reqs.forEach(function(q){
    if(q.done)doneL.push('<li><span class="ok">&#10003;</span> '+esc(q.name)+(q.date?' <span class="muted">('+esc(q.date)+')</span>':'')+'</li>');
    else if(q.children){var left=q.children.filter(function(k){return !k.done}).map(function(k){return esc(k.name.split(' - ')[0])}).join(', ');todoL.push('<li><span class="todo">&#9675;</span> '+esc(q.name)+': '+q.count+' of '+q.of+' courses completed. Still needed: '+left+'</li>')}
    else todoL.push('<li><span class="todo">&#9675;</span> '+esc(q.name)+'</li>');
    if(q.children&&!q.done)q.children.forEach(function(k){if(k.done)doneL.push('<li><span class="ok">&#10003;</span> '+esc(k.name)+(k.date?' <span class="muted">('+esc(k.date)+')</span>':'')+'</li>')});
  });
  h+='<div class="card"><h2>Completed</h2>'+(doneL.length?'<ul style="list-style:none;padding-left:0">'+doneL.join('')+'</ul>':'<p>Nothing completed yet.</p>')+'</div>';
  h+='<div class="card"><h2>Still pending</h2>'+(todoL.length?'<ul style="list-style:none;padding-left:0">'+todoL.join('')+'</ul>':'<p class="ok">All requirements are completed.</p>')+'</div>';
  h+='<p class="muted">'+esc(r.college)+' &middot; Report generated '+esc(r.generated)+'. If an activity you completed is not shown, please contact the Teaching &amp; Learning Center.</p>';
  h+='<div class="noprint"><button class="btn" onclick="window.print()">Save or print my report (PDF)</button></div>';
  el('out').innerHTML=h;
}
function show(r){
  if(r.kind==='nf'){showNF(r);return}
  var h='',nm=esc(r.name);
  if(r.tier==='silver')h+='<div class="banner b-silver"><b>Congratulations, '+nm+'!</b><br>You have achieved the <b>Silver Tier</b> of the AU Faculty Professional Development Framework. Thank you for your commitment to teaching and learning.</div>';
  else if(r.tier==='bronze')h+='<div class="banner b-bronze"><b>Congratulations, '+nm+'!</b><br>You have achieved the Bronze Tier of the AU Faculty Professional Development Framework'+(r.via==='emc'?', by completing all five Essentials of Moodle Certificate courses':'')+', so you are <b>eligible for Silver Tier</b>. Your Silver Tier information is below.</div>';
  else if(r.newFaculty)h+='<div class="banner b-new"><b>Hello '+nm+',</b><br>As a new faculty member you are not eligible for Bronze Tier. Your professional development activity is shown below.</div>';
  else h+='<div class="banner b-prog"><b>Hello '+nm+',</b><br>You have not yet met all Bronze Tier requirements. Here is what is still needed.</div>';
  if(r.tier!=='silver'&&!r.newFaculty&&!r.bronzeEarned){
    var pct=Math.round(parseInt(r.progress,10)/r.need*100);
    h+='<div class="card"><h2>Bronze Tier progress</h2><div><b>'+esc(r.progress)+'</b> &nbsp;<span class="muted">('+esc(r.breakdown)+': six badges from three themes, plus the Discipline Specific Certificate)</span></div><div class="bar"><i style="width:'+Math.min(100,pct)+'%"></i></div></div>';
    h+='<div class="card"><h2>Themes</h2><table><tr><th>Theme</th><th>Badges (minimum 2)</th><th>Status</th></tr>'+r.themes.map(function(t){return '<tr><td>'+esc(t.name)+'</td><td>'+t.count+' of '+t.need+'</td><td class="'+(t.done?'ok':'todo')+'">'+(t.done?'Complete':'Not complete')+'</td></tr>'}).join('')+'</table></div>';
    if(!r.bronzeEarned&&!r.newFaculty&&!r.discipline){
      h+='<div class="card cta"><h2>Submit your Discipline Specific Certificates</h2><p style="margin:0 0 8px">Your Discipline Specific Certificate submission has not been received yet. Please follow these steps:</p><ol style="margin:0 0 4px;padding-left:20px"><li>Click the button below to open the submission activity.</li><li>Click <b>Add entry</b>.</li><li>Enter your personal information.</li><li>Upload up to <b>5</b> certificates as <b>.jpg</b> files.</li><li>Save your entry.</li></ol><p class="muted" style="margin:8px 0 0">Review takes up to 2 working days after submission.</p><a class="btn" href="https://autlc.ajman.ac.ae/mod/data/view.php?id=2088" target="_blank" rel="noopener">Submit Discipline Specific Certificates &rarr;</a></div>';
    }
    if(!r.bronzeEarned&&!r.newFaculty){
      h+='<div class="card"><h2>What you still need for Bronze Tier</h2>'+(r.missing.length?'<ul>'+r.missing.map(function(m){return '<li>'+esc(m)+'</li>'}).join('')+'</ul>':'<p>Nothing outstanding.</p>')+'</div>';
    }
  }
  if(!r.newFaculty){
    var sv='<div class="card"><h2>Silver Tier</h2>';
    if(r.tier==='silver'){
      sv+='<p style="margin:0 0 6px"><span class="ok"><b>Achieved</b></span></p>'+(r.awards.length?'<ul>'+r.awards.map(function(b){return '<li>'+esc(b)+'</li>'}).join('')+'</ul>':'<p>Your Silver Tier badge has been awarded.</p>');
    }else if(r.bronzeEarned){
      sv+='<p style="margin:0 0 8px"><span class="todo"><b>Not yet achieved</b></span> &middot; <span class="ok"><b>You are eligible to apply</b></span></p>'
        +'<p style="margin:0 0 4px"><b>What Silver Tier means</b></p><p style="margin:0 0 10px">Silver Tier (Application) recognises that you have applied what you learned in your own teaching. It is voluntary and builds on your Bronze Tier.</p>'
        +'<p style="margin:0 0 4px"><b>What you need to do</b></p><ol style="margin:0 0 10px;padding-left:20px"><li>Bronze Tier requirements: <span class="ok"><b>met</b></span>.</li><li>Show how you applied your PD learning in at least one course, through one of these:<ul><li>a revised learning activity,</li><li>a redesigned assessment, or</li><li>an enhanced Moodle course component.</li></ul></li><li>Submit one short reflective statement describing the change and its impact.</li><li>Send your application example and reflective statement to the Teaching &amp; Learning Center. The Silver Tier badge is awarded after review.</li></ol>'
        +'<p style="margin:0 0 4px"><b>Automatic Silver recognition</b></p><p style="margin:0">Completing an AU-approved Structured Development Programme qualifies you for Silver Tier without an application: Advance HE Fellowship (D1-D2), Essentials of Moodle Certificate (all five EMC courses), AU LIFT, or NearPod Educator.'+(r.via==='emc'?' You have completed all five EMC courses, so please contact the Teaching &amp; Learning Center to have your Silver Tier badge issued.':'')+'</p>';
    }else{
      sv+='<p style="margin:0 0 6px"><span class="todo"><b>Not yet achieved</b></span></p><p style="margin:0 0 4px"><b>What is needed:</b></p><ul><li>Complete the Bronze Tier requirements first (see above).</li><li>Then submit an application example and a reflective statement to the Teaching &amp; Learning Center. The Silver Tier badge is awarded after review.</li></ul>';
    }
    h+=sv+'</div>';
  }
  if(r.completed.length||r.awards.length){
    h+='<div class="card"><h2>Completed so far</h2>'+r.completed.map(function(c){return '<p style="margin:8px 0 2px"><b>'+esc(c.theme)+'</b></p><ul>'+c.badges.map(function(b){return '<li>'+esc(b)+'</li>'}).join('')+'</ul>'}).join('')+(r.awards.length?'<p style="margin:8px 0 2px"><b>Tier awards</b></p><ul>'+r.awards.map(function(b){return '<li>'+esc(b)+'</li>'}).join('')+'</ul>':'')+'</div>';
  }
  h+='<p class="muted">'+esc(r.year)+' &middot; Report generated '+esc(r.generated)+'. If something looks incorrect or you have completed activities that are not shown, please reply to the Teaching &amp; Learning Center.</p>';
  h+='<div class="noprint"><button class="btn" onclick="window.print()">Save or print my report (PDF)</button></div>';
  el('out').innerHTML=h;
}
el('go').addEventListener('click',lookup);['em','eid'].forEach(function(i){el(i).addEventListener('keydown',function(e){if(e.key==='Enter')lookup()})});
</script></body></html>`;
/* ==========================================================================
   NEW FACULTY PROGRAMME (Teaching at AU): separate reports for new faculty. No Bronze or Silver information is shown for them.
   Edit NEW_FACULTY_ROSTER to add or remove people (English names, as they appear in the reports).
   ========================================================================== */
const NEW_FACULTY_ROSTER = ['Abbas Ramdani', 'Ali Erhama Alshuweihi', 'Asad Asad', 'Bonita Fournier', 'Dorsaf Arfaoui', 'Habiba Kapaya', 'Hala Nassar Hussein', 'Hamed Hussein', 'Jawdat Al Ebraheem', 'Lama Abu Moeilak', 'Lovely Annamma', 'Mariam Elsheikh', 'Mohammad Khasawneh', 'Mohammed Mousa', 'Prathap Suganthirababu', 'Saeed Hussein', 'Shirali Kadyrov', 'Tarik Abdelrheem', 'Wafa Almazrouei', 'Zakarea Al Shara', 'Ziad Baydoun', 'Zuhier Alakayleh', 'Ghiath Mahmoud', 'Mohamed Elsayed Mohamed'];
const NF_DEADLINE = new Date(2027, 6, 31);     // 31 July 2027
const NF_DEADLINE_TEXT = '31 July 2027';
const NF_REQS = [
  { id: 'emc', name: 'Essentials of Moodle Certification (EMC 1 to EMC 5)', emc: true },
  { id: 'dec', name: 'DEC Certificate in AI for Higher Education', test: b => /dec certificate in ai for higher education/i.test(b.name) && !/leaders/i.test(b.name) },
  { id: 'nearpod', name: 'Nearpod Essentials: Build Your First Interactive Lesson', test: b => /^nearpod essentials/i.test(b.name) },
  { id: 'heart', name: 'The Heart of Teaching: Reflective Practice in Teaching and Learning', test: b => /the heart of teaching/i.test(b.name) },
  { id: 'scalable', name: 'The Scalable Blueprint: Designing Engaging Learning Experiences at Every Level', test: b => /the scalable blueprint/i.test(b.name) },
  { id: 'peer', name: 'Peer Observation for Development', test: b => /peer observation/i.test(b.name) }
];
const NF_EMC_NAMES = ['EMC 1 - Introduction to Moodle', 'EMC 2 - Create and Manage Content', 'EMC 3 - Create Assessments and Quizzes', 'EMC 4 - Manage Students Grades and Progress', 'EMC 5 - Create Interactive Activities'];
function nfTokens(name) { return latinOnly(name).toLowerCase().replace(/[^a-z ]/g, ' ').split(/\s+/).filter(w => w && !/^(dr|prof|professor|mr|mrs|ms|eng)$/.test(w)); }
function nfNameMatches(rosterName, candidate) {
  const need = nfTokens(rosterName), have = nfTokens(candidate); if (!need.length) return 0;
  const pool = have.slice();
  for (const t of need) { const i = pool.indexOf(t); if (i < 0) return 0; pool.splice(i, 1); }
  return 1 + 1 / (1 + pool.length);        // fewer unmatched words = better match
}
function newFacultyRoster() {
  const out = []; const people = Array.from(S.people.values());
  NEW_FACULTY_ROSTER.forEach(rn => {
    let best = null, score = 0;
    people.forEach(p => { const sc = nfNameMatches(rn, p.name); if (sc > score) { score = sc; best = p; } });
    if (best) { out.push({ rosterName: rn, email: best.email, name: (latinOnly(best.name) || rn).replace(/\s+[.\-]+$/, ''), college: best.college, p: best, empId: best.empId || '' }); return; }
    let att = null; score = 0;
    ((S.attendance && S.attendance.rows) || []).forEach(r => { const sc = nfNameMatches(rn, r.name); if (sc > score) { score = sc; att = r; } });
    out.push(att ? { rosterName: rn, email: att.email, name: (latinOnly(att.name) || rn).replace(/\s+[.\-]+$/, ''), college: (att.collegeClean && att.collegeClean !== UNMAPPED_COLLEGE ? att.collegeClean : att.college) || 'Not specified', p: S.people.get(att.email) || null, empId: '' }
      : { rosterName: rn, email: '', name: rn, college: 'Not specified', p: null, empId: '', unmatched: true });
  });
  return out;
}
function nfEmailSet() { return new Set(newFacultyRoster().filter(e => e.p).map(e => e.email)); }
function nfProgress(entry) {
  const badges = entry.p ? Array.from(entry.p.badges.values()) : [];
  const reqs = NF_REQS.map(rq => {
    if (rq.emc) {
      const kids = NF_EMC_NAMES.map((n, i) => { const b = badges.find(x => x.key === EMC_KEYS[i]); return { name: n, done: !!b, date: b && b.date }; });
      const n = kids.filter(k => k.done).length; const dates = kids.map(k => k.date).filter(Boolean);
      return { id: rq.id, name: rq.name, done: n === 5, count: n, of: 5, date: n === 5 && dates.length ? new Date(Math.max.apply(null, dates)) : null, children: kids };
    }
    const b = badges.find(rq.test);
    return { id: rq.id, name: rq.name, done: !!b, date: b && b.date, badge: b ? b.name : '' };
  });
  const done = reqs.filter(r => r.done).length; const days = Math.ceil((NF_DEADLINE - new Date()) / 86400000);
  return { reqs, done, total: reqs.length, complete: done === reqs.length, started: done > 0 || reqs[0].count > 0, daysLeft: days };
}
function nfStatusText(pr) { return pr.complete ? 'Completed all requirements' : pr.started ? 'In progress' : 'Not started'; }
function nfDeadlineText(pr) { return pr.complete ? '' : (pr.daysLeft >= 0 ? `${pr.daysLeft} days remaining until ${NF_DEADLINE_TEXT}` : `The deadline of ${NF_DEADLINE_TEXT} has passed`); }

/* ---- tiny ZIP writer (store, no compression) so several PDFs can be downloaded in one file ---- */
function crc32(buf) { let c, crc = -1; if (!crc32.t) { crc32.t = []; for (let n = 0; n < 256; n++) { c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1; crc32.t[n] = c; } } for (let i = 0; i < buf.length; i++) crc = crc32.t[(crc ^ buf[i]) & 255] ^ (crc >>> 8); return (crc ^ -1) >>> 0; }
function zipStore(files) {      // files: [{name, data:Uint8Array}]
  const enc = new TextEncoder(); const parts = []; const cen = []; let off = 0;
  const u16 = v => [v & 255, (v >>> 8) & 255], u32 = v => [v & 255, (v >>> 8) & 255, (v >>> 16) & 255, (v >>> 24) & 255];
  files.forEach(f => {
    const nm = enc.encode(f.name), crc = crc32(f.data), sz = f.data.length;
    const lh = new Uint8Array([0x50, 0x4b, 3, 4, 20, 0, 0, 8, 0, 0, 0, 0, 0x21, 0, ...u32(crc), ...u32(sz), ...u32(sz), ...u16(nm.length), 0, 0, ...nm]);
    parts.push(lh, f.data);
    cen.push(new Uint8Array([0x50, 0x4b, 1, 2, 20, 0, 20, 0, 0, 8, 0, 0, 0, 0, 0x21, 0, ...u32(crc), ...u32(sz), ...u32(sz), ...u16(nm.length), 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, ...u32(off), ...nm]));
    off += lh.length + sz;
  });
  const cdSize = cen.reduce((t, c) => t + c.length, 0);
  const end = new Uint8Array([0x50, 0x4b, 5, 6, 0, 0, 0, 0, ...u16(files.length), ...u16(files.length), ...u32(cdSize), ...u32(off), 0, 0]);
  return new Blob([...parts, ...cen, end], { type: 'application/zip' });
}

/* ---- element -> A4 PDF pages (header bar on pages 2+, footer on all). Used by the New Faculty report. ---- */
async function nfElementToPdf(el, headerLeft, headerRight) {
  const SCALE = 1.5; const rootTop = el.getBoundingClientRect().top;
  const rects = sel => Array.from(el.querySelectorAll(sel)).map(b => { const r = b.getBoundingClientRect(); return [r.top - rootTop, r.bottom - rootTop]; });
  const blocks = rects('.cp-block'), rowsB = rects('.nf-row');
  const breaks = blocks.map(b => b[1]).concat(rowsB.map(r => r[1]));
  const canvas = await window.html2canvas(el, { scale: SCALE, backgroundColor: '#ffffff', windowWidth: 1100, useCORS: true, logging: false });
  const { jsPDF } = window.jspdf; const doc = new jsPDF({ unit: 'pt', format: 'a4' });
  const W = 595, H = 842, M = 22, TOP = 34, BOT = 30;
  const pxPerPt = (canvas.width / SCALE) / (W - 2 * M); const availPx = (H - TOP - BOT) * pxPerPt; const totalPx = canvas.height / SCALE;
  const safe = b => !blocks.some(([t, e]) => b > t + 2 && b < e - 2 && !rowsB.some(([rt, re]) => Math.abs(re - b) < 2));
  const pages = []; let pos = 0;
  while (pos < totalPx - 1) {
    let end = Math.min(totalPx, pos + availPx);
    if (end < totalPx) { const ok = breaks.filter(b => b > pos + availPx * 0.25 && b <= end + 0.5 && safe(b)); if (ok.length) end = Math.max.apply(null, ok); }
    pages.push([pos, end]); pos = end;
  }
  pages.forEach(([a, b], i) => {
    if (i) doc.addPage();
    const top = i ? TOP : 14; const h = Math.max(1, Math.round((b - a) * SCALE));
    const tmp = document.createElement('canvas'); tmp.width = canvas.width; tmp.height = h;
    const cx = tmp.getContext('2d'); cx.fillStyle = '#fff'; cx.fillRect(0, 0, tmp.width, h); cx.drawImage(canvas, 0, Math.round(a * SCALE), canvas.width, h, 0, 0, canvas.width, h);
    doc.addImage(tmp.toDataURL('image/jpeg', 0.93), 'JPEG', M, top, W - 2 * M, (b - a) / pxPerPt);
    if (i) { doc.setFillColor(10, 61, 98); doc.rect(0, 0, W, 24, 'F'); doc.setTextColor(255); doc.setFont('helvetica', 'bold'); doc.setFontSize(10); doc.text(headerLeft, M, 16); doc.setFont('helvetica', 'normal'); doc.setFontSize(8.5); doc.text(headerRight, W - M, 16, { align: 'right' }); }
    doc.setTextColor(90, 105, 120); doc.setFont('helvetica', 'normal'); doc.setFontSize(8); doc.text('Generated ' + genDate() + '  |  Ajman University Teaching & Learning Center', M, H - 14); doc.text('Page ' + (i + 1) + ' of ' + pages.length, W - M, H - 14, { align: 'right' });
  });
  return doc;
}
function nfCollegeElement(college, entries) {
  const prs = entries.map(e => ({ e, pr: nfProgress(e) }));
  const nDone = prs.filter(x => x.pr.complete).length, nProg = prs.filter(x => !x.pr.complete && x.pr.started).length, nNot = prs.filter(x => !x.pr.started).length;
  const tick = d => d ? '<b style="color:#1b7a3a;font-size:15px">\u2713</b>' : '<span style="color:#b9c4cf">\u2013</span>';
  const matrix = cpdfTable(['Faculty member', 'EMC 1\u20135', 'DEC AI', 'Nearpod', 'Heart of Teaching', 'Scalable Blueprint', 'Peer Observation', 'Completed'],
    prs.map(({ e, pr }) => [esc(e.name)].concat(pr.reqs.map(r => r.id === 'emc' ? (r.done ? tick(true) : `<span style="color:${r.count ? '#a45a00' : '#b9c4cf'};font-weight:700">${r.count}/5</span>`) : tick(r.done))).concat([`<b>${pr.done} of ${pr.total}</b>`])),
    { dirCol: 0 }).replace(/<tr>(?!<th)/g, '<tr class="nf-row">');
  const indiv = prs.map(({ e, pr }) => {
    const col = pr.complete ? '#1b7a3a' : pr.started ? '#0a5c8c' : '#6b7c8c', bg = pr.complete ? '#e9f6ee' : pr.started ? '#e8f3fb' : '#f3f6f9';
    const doneL = pr.reqs.filter(r => r.done).map(r => `<li style="margin:3px 0"><b style="color:#1b7a3a">\u2713</b> ${esc(r.name)}${r.date ? ` <span style="color:${CPDF.muted}">(${esc(fmtDate(r.date))})</span>` : ''}</li>`);
    pr.reqs.filter(r => r.id === 'emc' && !r.done && r.count).forEach(r => r.children.filter(k => k.done).forEach(k => doneL.push(`<li style="margin:3px 0"><b style="color:#1b7a3a">\u2713</b> ${esc(k.name)}${k.date ? ` <span style="color:${CPDF.muted}">(${esc(fmtDate(k.date))})</span>` : ''}</li>`)));
    const todoL = pr.reqs.filter(r => !r.done).map(r => r.id === 'emc' ? `<li style="margin:3px 0"><b style="color:#a45a00">\u25CB</b> ${esc(r.name)}: ${r.count} of 5 courses completed. Still needed: ${esc(r.children.filter(k => !k.done).map(k => k.name.split(' - ')[0]).join(', '))}</li>` : `<li style="margin:3px 0"><b style="color:#a45a00">\u25CB</b> ${esc(r.name)}</li>`);
    return `<div class="cp-block" style="border:1px solid ${CPDF.line};border-left:6px solid ${col};border-radius:8px;padding:12px 16px;margin:0 0 12px;background:#fff">
      <div style="display:flex;justify-content:space-between;align-items:baseline"><div style="font-size:16px;font-weight:800;color:${CPDF.navy}">${esc(e.name)}</div><div style="background:${bg};color:${col};font-weight:700;font-size:12px;padding:3px 10px;border-radius:12px">${esc(nfStatusText(pr))} \u00b7 ${pr.done} of ${pr.total}</div></div>
      <div style="font-size:12px;color:${CPDF.muted};margin:2px 0 8px">${esc(e.college)}${pr.complete ? '' : ' \u00b7 ' + esc(nfDeadlineText(pr))}</div>
      <div style="display:flex;gap:18px"><div style="flex:1"><div style="font-weight:700;font-size:13px;color:#1b7a3a;margin-bottom:2px">Completed</div>${doneL.length ? `<ul style="margin:0;padding-left:4px;list-style:none;font-size:12px;line-height:1.4">${doneL.join('')}</ul>` : `<div style="font-size:12px;color:${CPDF.muted}">Nothing completed yet.</div>`}</div>
      <div style="flex:1"><div style="font-weight:700;font-size:13px;color:#a45a00;margin-bottom:2px">Still pending</div>${todoL.length ? `<ul style="margin:0;padding-left:4px;list-style:none;font-size:12px;line-height:1.4">${todoL.join('')}</ul>` : `<div style="font-size:12px;color:#1b7a3a;font-weight:700">All requirements completed. Congratulations!</div>`}</div></div></div>`;
  }).join('');
  const el = document.createElement('div');
  el.style.cssText = `position:fixed;left:-20000px;top:0;width:1100px;background:#fff;color:${CPDF.text};font-family:"Segoe UI",Tahoma,Arial,sans-serif;padding:0 10px 10px;box-sizing:border-box`;
  el.innerHTML = `
    <div class="cp-block" style="background:linear-gradient(110deg,${CPDF.navy},${CPDF.primary});color:#fff;border-radius:12px;padding:20px 24px;margin:0 0 16px;display:flex;justify-content:space-between;align-items:center">
      <div><div style="font-size:12px;letter-spacing:1.5px;text-transform:uppercase;opacity:.85">Ajman University \u00b7 Teaching &amp; Learning Center</div><div style="font-size:26px;font-weight:800;margin-top:4px">New Faculty Progress Report</div></div>
      <div style="text-align:right"><div style="font-size:20px;font-weight:700">${esc(college)}</div><div style="font-size:13px;opacity:.9;margin-top:3px">Complete by ${NF_DEADLINE_TEXT} \u00b7 ${esc(genDate())}</div></div></div>
    <div class="cp-block" style="display:flex;gap:12px;margin:0 0 16px">
      ${cpdfKpi('New Faculty', entries.length, 'In this college', '#fff', CPDF.navy).replace('border:1px solid rgba(0,0,0,.08)', `border:2px solid ${CPDF.primary}`)}
      ${cpdfKpi('Completed All', nDone, `of ${entries.length} faculty`, '#e9f6ee', '#1b7a3a')}
      ${cpdfKpi('In Progress', nProg, 'started, not finished', '#e8f3fb', CPDF.navy)}
      ${cpdfKpi('Not Started', nNot, 'nothing completed yet', '#f3f6f9', '#465868')}</div>
    <div class="cp-block" style="background:#f3f6f9;border:1px solid ${CPDF.line};border-radius:8px;padding:12px 16px;margin:0 0 16px;font-size:12.5px;line-height:1.55"><b style="color:${CPDF.navy}">Programme requirements</b> (all to be completed on or before ${NF_DEADLINE_TEXT}): Essentials of Moodle Certification (EMC 1 to EMC 5), DEC Certificate in AI for Higher Education, Nearpod Essentials, The Heart of Teaching, The Scalable Blueprint, and Peer Observation for Development.</div>
    ${cpdfSection('Programme Overview', matrix)}
    <div class="cp-block" style="margin:6px 0 10px"><h2 style="margin:0;font-size:17px;color:${CPDF.navy};border-left:5px solid ${CPDF.accent};padding-left:9px">Individual Progress</h2></div>
    ${indiv}
    <div class="cp-block" style="background:#e8f3fb;border:1px solid ${CPDF.accent};border-left:6px solid ${CPDF.primary};border-radius:8px;padding:14px 16px;margin:0"><div style="font-weight:800;color:${CPDF.navy};font-size:14px;margin-bottom:4px">Need assistance?</div><div style="font-size:13px;line-height:1.55">Completion is read from the Moodle badge records. If an activity you have completed is not shown, or you need help with any requirement, please contact the Teaching &amp; Learning Center.</div></div>`;
  return el;
}
async function exportNewFacultyPdfs() {
  if (!S.loaded) { setStatus('Load the badge report first.', true); return; }
  if (!window.html2canvas || !window.jspdf) { setStatus('The PDF libraries did not load.', true); return; }
  setStatus('Building the new faculty reports...');
  const roster = newFacultyRoster(); const missing = roster.filter(e => e.unmatched).map(e => e.rosterName);
  const groups = new Map(); roster.filter(e => !e.unmatched).forEach(e => { if (!groups.has(e.college)) groups.set(e.college, []); groups.get(e.college).push(e); });
  let names = Array.from(groups.keys()).sort();
  if (S.filters.college !== 'all') names = names.filter(c => c === S.filters.college);
  if (!names.length) { setStatus('No new faculty were found for this selection.', true); return; }
  const files = [];
  for (const c of names) {
    const el = nfCollegeElement(c, groups.get(c).sort((a, b) => a.name.localeCompare(b.name))); document.body.appendChild(el);
    try { await Promise.all(Array.from(el.querySelectorAll('img')).map(i => i.complete ? 1 : new Promise(r => { i.onload = i.onerror = r; })));
      const doc = await nfElementToPdf(el, 'New Faculty Progress Report', c); files.push({ name: 'New-Faculty-Report-' + c.replace(/[^A-Za-z0-9]+/g, '-').replace(/^-|-$/g, '') + '.pdf', data: new Uint8Array(doc.output('arraybuffer')) });
    } finally { el.remove(); }
  }
  if (files.length === 1) downloadBlob(new Blob([files[0].data], { type: 'application/pdf' }), files[0].name);
  else downloadBlob(zipStore(files), 'New-Faculty-Reports-' + fileStamp() + '.zip');
  setStatus(`New faculty reports ready: ${files.length} college${files.length === 1 ? '' : 's'}, ${roster.length - missing.length} faculty.` + (missing.length ? ` Not found in any report: ${missing.join(', ')}.` : ''));
}

/* ==========================================================================
   COLLEGE COMPARISON REPORTS (bottom of the College view). Always across ALL colleges, whatever the College filter says.
   Completion = Bronze or Silver achievers as a share of eligible faculty (new faculty are not eligible for Bronze, so they
   are listed but left out of the percentage).
   ========================================================================== */
function compareData() {
  const rows = groupBy(S.analyses.filter(a => /^college of /i.test(a.p.college || '')), a => a.p.college).map(g => {
    const newF = g.items.filter(a => a.p.newFaculty).length;
    const eligible = g.n - newF;
    const done = g.tiers.bronze + g.tiers.silver;
    const notYet = Math.max(0, eligible - done);
    return { name: g.name, total: g.n, newF, eligible, bronze: g.tiers.bronze, silver: g.tiers.silver, done, notYet, pct: eligible ? done / eligible * 100 : 0, silverPct: eligible ? g.tiers.silver / eligible * 100 : 0 };
  }).sort((x, y) => y.pct - x.pct || x.name.localeCompare(y.name));
  const sum = k => rows.reduce((t, r) => t + r[k], 0);
  const tot = { name: 'All ' + rows.length + ' colleges', total: sum('total'), newF: sum('newF'), eligible: sum('eligible'), bronze: sum('bronze'), silver: sum('silver'), done: sum('done'), notYet: sum('notYet') };
  tot.pct = tot.eligible ? tot.done / tot.eligible * 100 : 0; tot.silverPct = tot.eligible ? tot.silver / tot.eligible * 100 : 0;
  return { rows, tot };
}
const cmpPct = v => (Math.round(v * 10) / 10).toFixed(1) + '%';
const CMP_REPORTS = {
  comp: { title: 'PD completion comparison across colleges', file: 'College-PD-comparison',
    note: 'Completed = Bronze or Silver. New faculty are not eligible for Bronze, so they are shown but left out of the percentage.',
    head: ['College', 'Faculty', 'New faculty', 'Eligible faculty', 'Bronze', 'Silver', 'Completed (Bronze + Silver)', 'Not yet completed', 'Completion %'],
    row: r => [r.name, r.total, r.newF, r.eligible, r.bronze, r.silver, r.done, r.notYet, cmpPct(r.pct)] },
  pct: { title: 'Percentage of PD completion by college', file: 'College-PD-completion-percentage', chart: true,
    note: 'Completion % = (Bronze + Silver achievers) \u00f7 eligible faculty. New faculty are not counted.',
    head: ['College', 'Eligible faculty', 'Completed', 'Completion %'],
    row: r => [r.name, r.eligible, r.done, cmpPct(r.pct)] },
  silver: { title: 'Silver achievers by college', file: 'College-Silver-achievers',
    note: 'Share = Silver achievers \u00f7 eligible faculty in the college.',
    head: ['College', 'Eligible faculty', 'Silver achievers', 'Share of eligible faculty'],
    row: r => [r.name, r.eligible, r.silver, cmpPct(r.silverPct)],
    sortKey: (x, y) => y.silver - x.silver || x.name.localeCompare(y.name) }
};
function cmpRows(id) { const d = compareData(), rep = CMP_REPORTS[id]; const rows = rep.sortKey ? d.rows.slice().sort(rep.sortKey) : d.rows; return { rows, tot: d.tot, body: rows.map(rep.row), totRow: rep.row(d.tot) }; }
function cmpChartCfg(rows, P, forExport) {
  return { type: 'bar', data: { labels: rows.map(r => forExport ? r.name : short(r.name, 30)), datasets: [{ label: 'Completion %', data: rows.map(r => +r.pct.toFixed(1)), backgroundColor: P.primary }] },
    options: baseOptions(P, { indexAxis: 'y', plugins: { legend: { display: false } }, scales: { x: Object.assign(axes(P).x, { max: 100, title: { display: true, text: '% of eligible faculty', color: P.muted } }), y: axes(P).y } }) };
}
function comparisonSectionHtml() {
  const card = id => {
    const rep = CMP_REPORTS[id], d = cmpRows(id);
    return `<div class="card cmp-card"><div class="cmp-head"><h3>${esc(rep.title)}</h3><div class="actions no-print">
        <button class="btn btn-primary" type="button" data-act="cmp-pdf-${id}">Export PDF</button><button class="btn" type="button" data-act="cmp-xlsx-${id}">Export Excel</button></div></div>
      <p class="small muted">${esc(rep.note)}</p>
      ${rep.chart ? `<div class="chart-box" style="height:${Math.max(220, d.rows.length * 34 + 70)}px"><canvas id="ch-cmp-${id}" role="img" aria-label="Completion percentage by college"></canvas></div>` : ''}
      ${table(rep.head.map((h, i) => ({ h, num: i > 0 })), d.body.concat([d.totRow]).map((r, i, a) => r.map(c => i === a.length - 1 ? '<b>' + esc(c) + '</b>' : esc(c))))}</div>`;
  };
  return `<h2 class="section-title">College comparison reports</h2>
    <p class="small muted">These reports compare the colleges (units that are not colleges, such as the Teaching & Learning Center, are left out) and do not change with the College filter.</p>
    <div class="grid" style="grid-template-columns:1fr;gap:16px">${card('comp')}${card('pct')}${card('silver')}</div>`;
}
function drawComparisonCharts() {
  if (typeof Chart === 'undefined') return;
  const el = document.getElementById('ch-cmp-pct'); if (!el) return;
  if (S.charts['ch-cmp-pct']) S.charts['ch-cmp-pct'].destroy();
  S.charts['ch-cmp-pct'] = new Chart(el, finalizeCfg(cmpChartCfg(cmpRows('pct').rows, palette(false), false), false));
}
function exportComparisonXlsx(id) {
  const rep = CMP_REPORTS[id], d = cmpRows(id); const wb = XLSX.utils.book_new();
  const aoa = [[rep.title], ['Report generated', genDate()], ['Year', yearText()], [rep.note], [], rep.head].concat(d.body).concat([d.totRow]);
  const ws = XLSX.utils.aoa_to_sheet(aoa); ws['!cols'] = rep.head.map((h, i) => ({ wch: i ? Math.max(14, h.length + 2) : 44 }));
  XLSX.utils.book_append_sheet(wb, ws, 'Comparison'); XLSX.writeFile(wb, rep.file + '-' + fileStamp() + '.xlsx');
  setStatus(rep.title + ' downloaded as Excel.');
}
async function exportComparisonPdf(id) {
  const rep = CMP_REPORTS[id], d = cmpRows(id);
  const el = document.createElement('div');
  el.style.cssText = `position:fixed;left:-20000px;top:0;width:1100px;background:#fff;color:${CPDF.text};font-family:"Segoe UI",Tahoma,Arial,sans-serif;padding:0 10px 10px;box-sizing:border-box`;
  const bodyRows = d.body.concat([d.totRow]).map((r, i, a) => r.map((c, j) => i === a.length - 1 ? `<b>${esc(c)}</b>` : esc(c)));
  const chart = rep.chart ? `<div class="cp-block" style="margin:0 0 16px"><img src="${chartToImage(cmpChartCfg(d.rows, palette(true), true), 1000, Math.max(260, d.rows.length * 40 + 80))}" style="width:100%;display:block;border:1px solid ${CPDF.line};border-radius:8px"></div>` : '';
  el.innerHTML = `
    <div class="cp-block" style="background:linear-gradient(110deg,${CPDF.navy},${CPDF.primary});color:#fff;border-radius:12px;padding:20px 24px;margin:0 0 16px;display:flex;justify-content:space-between;align-items:center">
      <div><div style="font-size:12px;letter-spacing:1.5px;text-transform:uppercase;opacity:.85">Ajman University \u00b7 Teaching &amp; Learning Center</div><div style="font-size:24px;font-weight:800;margin-top:4px">${esc(rep.title)}</div></div>
      <div style="text-align:right"><div style="font-size:16px;font-weight:700">${esc(yearText())}</div><div style="font-size:13px;opacity:.9;margin-top:3px">${esc(genDate())}</div></div></div>
    <div class="cp-block" style="font-size:12px;color:${CPDF.muted};background:${CPDF.soft};border:1px solid ${CPDF.line};border-radius:8px;padding:9px 12px;margin:0 0 16px">${esc(rep.note)}</div>
    ${chart}
    <div class="cp-block" style="margin:0 0 16px">${cpdfTable(rep.head, bodyRows, { firstW: rep.head.length > 5 ? 22 : 34 })}</div>`;
  document.body.appendChild(el);
  try {
    await Promise.all(Array.from(el.querySelectorAll('img')).map(i => i.complete ? 1 : new Promise(r => { i.onload = i.onerror = r; })));
    const doc = await nfElementToPdf(el, rep.title, 'All colleges');
    doc.save(rep.file + '-' + fileStamp() + '.pdf');
  } finally { el.remove(); }
  setStatus(rep.title + ' downloaded as PDF.');
}

/* ==========================================================================
   CLOSE TO BRONZE: faculty who are only 1 or 2 badges away. "Away" = the fewest badges still needed, by either route:
   6 + 1 route: 7 points (2 + 2 + 2 themes + 1 Discipline Specific Certificate) minus the points already earned;
   EMC route: 5 minus the EMC 1-5 badges already earned (only when at least one is held).
   New faculty (not eligible) and people who already hold Bronze or Silver are left out.
   ========================================================================== */
function closeToBronzeList() {
  const col = S.filters.college;
  const kname = k => { const c = S.catalog && S.catalog.get(k); return c ? c.name : k; };
  const out = [];
  S.analyses.forEach(a => {
    if (col !== 'all' && a.p.college !== col) return;
    if (a.p.newFaculty || a.bronze.earned || a.silver.earned) return;
    const awayStd = BRONZE_NEED - a.bronze.totalBronzeProgress;
    const awayEmc = a.silver.emcHave > 0 ? EMC_KEYS.length - a.silver.emcHave : Infinity;
    const away = Math.min(awayStd, awayEmc);
    if (away < 1 || away > 2) return;
    const viaEmc = awayEmc < awayStd;
    const done = a.themes.filter(t => t.count > 0).map(t => t.short + ' ' + Math.min(t.count, RULES.bronzeSessionsPerTheme) + '/' + RULES.bronzeSessionsPerTheme).concat(a.bronze.hasDisciplineBadge ? ['Discipline Specific Certificate'] : []).join('; ');
    const need = viaEmc ? 'Complete EMC 1-5: ' + a.silver.emcMissing.map(kname).join('; ') : a.bronze.missing.join('; ');
    out.push({ a, away, route: viaEmc ? 'EMC 1-5 route' : '6 + 1 route', done, need, name: a.p.name, email: a.p.email, college: a.p.college });
  });
  return out.sort((x, y) => String(x.college).localeCompare(String(y.college)) || x.away - y.away || String(x.name).localeCompare(String(y.name)));
}
function exportCloseToBronzeXlsx() {
  const list = closeToBronzeList(), col = S.filters.college;
  const head = ['No.', 'Name', 'Email', 'College', 'Badges still needed', 'Route', 'Progress so far', 'What is still needed'];
  const rows = l => l.map((r, i) => [i + 1, r.name, r.email, r.college, r.away, r.route, r.done, r.need]);
  const colleges = groupBy(list.map(r => r.a), a => a.p.college).map(g => [g.name, g.items.filter(a => list.find(r => r.a === a).away === 1).length, g.items.filter(a => list.find(r => r.a === a).away === 2).length, g.n]).sort((x, y) => y[3] - x[3]);
  const wb = XLSX.utils.book_new();
  const add = (n, aoa, w) => { const ws = XLSX.utils.aoa_to_sheet(aoa); ws['!cols'] = w.map(x => ({ wch: x })); XLSX.utils.book_append_sheet(wb, ws, n); };
  const w = [6, 34, 32, 42, 12, 16, 46, 100];
  add('Summary', [['Measure', 'Value'], ['Report', 'Faculty close to Bronze Tier'], ['Report generated', genDate()], ['Year', yearText()], ['College filter', col === 'all' ? 'All colleges' : col],
    ['1 badge away', list.filter(r => r.away === 1).length], ['2 badges away', list.filter(r => r.away === 2).length], ['Total', list.length],
    ['Rule', 'Badges still needed = the fewest badges left to reach Bronze by either route (6 + 1, or EMC 1-5). New faculty and faculty who already hold Bronze or Silver are not listed.']], [24, 110]);
  add('All close to Bronze', [head].concat(rows(list)), w);
  add('1 badge away', [head].concat(rows(list.filter(r => r.away === 1))), w);
  add('2 badges away', [head].concat(rows(list.filter(r => r.away === 2))), w);
  add('By college', [['College', '1 badge away', '2 badges away', 'Total']].concat(colleges), [44, 14, 14, 10]);
  XLSX.writeFile(wb, 'Close-to-Bronze-' + fileStamp() + '.xlsx');
  setStatus('Close to Bronze report downloaded: ' + list.length + ' faculty.');
}
async function exportCloseToBronzePdf() {
  const list = closeToBronzeList(), col = S.filters.college;
  if (!list.length) { setStatus('No faculty are 1 or 2 badges away from Bronze in this selection.'); return; }
  setStatus('Building the Close to Bronze report\u2026');
  const el = document.createElement('div');
  el.style.cssText = `position:fixed;left:-20000px;top:0;width:1100px;background:#fff;color:${CPDF.text};font-family:"Segoe UI",Tahoma,Arial,sans-serif;padding:0 10px 10px;box-sizing:border-box`;
  const n1 = list.filter(r => r.away === 1).length, n2 = list.length - n1;
  const by = new Map(); list.forEach(r => { if (!by.has(r.college)) by.set(r.college, []); by.get(r.college).push(r); });
  const chip = n => `<span style="display:inline-block;white-space:nowrap;text-align:center;padding:3px 9px;border-radius:999px;font-weight:700;font-size:11.5px;background:${n === 1 ? '#dff3e4' : '#fdf0d5'};color:${n === 1 ? '#1d6b34' : '#8a5a00'}">${n} badge${n > 1 ? 's' : ''} away</span>`;
  const blocks = Array.from(by.entries()).map(([c, rows]) => `
    <div class="cp-block" style="margin:0 0 6px"><h2 style="margin:6px 0 8px;font-size:16px;color:${CPDF.navy};border-left:5px solid ${CPDF.accent};padding-left:9px">${esc(c)} <span style="font-weight:500;color:${CPDF.muted};font-size:13px">\u00b7 ${rows.length} faculty</span></h2></div>
    ${rows.map(r => `<div class="nf-row" style="border:1px solid ${CPDF.line};border-radius:8px;padding:9px 12px;margin:0 0 7px;display:flex;gap:14px;align-items:flex-start;font-size:12.5px;line-height:1.45">
      <div style="width:210px;flex:none"><div style="font-weight:700;color:${CPDF.navy}">${esc(latinOnly(r.name) || r.name)}</div><div style="color:${CPDF.muted};font-size:11.5px">${esc(r.email)}</div></div>
      <div style="width:112px;flex:none">${chip(r.away)}</div>
      <div style="flex:1"><div style="color:${CPDF.muted}"><b>Done:</b> ${esc(r.done || 'No badges counted yet')}</div><div><b>Still needed:</b> ${esc(r.need)}</div></div></div>`).join('')}`).join('');
  el.innerHTML = `
    <div class="cp-block" style="background:linear-gradient(110deg,${CPDF.navy},${CPDF.primary});color:#fff;border-radius:12px;padding:20px 24px;margin:0 0 16px;display:flex;justify-content:space-between;align-items:center">
      <div><div style="font-size:12px;letter-spacing:1.5px;text-transform:uppercase;opacity:.85">Ajman University \u00b7 Teaching &amp; Learning Center</div><div style="font-size:24px;font-weight:800;margin-top:4px">Faculty close to Bronze Tier</div></div>
      <div style="text-align:right"><div style="font-size:16px;font-weight:700">${esc(yearText())}</div><div style="font-size:13px;opacity:.9;margin-top:3px">${esc(genDate())}</div></div></div>
    <div class="cp-block" style="display:flex;gap:12px;margin:0 0 14px">${cpdfKpi('1 badge away', n1, 'one more badge to reach Bronze', '#e8f6ec', '#1d6b34')}${cpdfKpi('2 badges away', n2, 'two more badges to reach Bronze', '#fdf3dd', '#8a5a00')}${cpdfKpi('Total', list.length, col === 'all' ? 'all colleges' : col, '#eaf1f8', CPDF.navy)}</div>
    <div class="cp-block" style="font-size:12px;color:${CPDF.muted};background:${CPDF.soft};border:1px solid ${CPDF.line};border-radius:8px;padding:9px 12px;margin:0 0 14px">These faculty members are close to Bronze Tier. Completing the badges listed below will finish the requirement. New faculty and faculty who already hold Bronze or Silver are not listed.</div>
    ${blocks}`;
  document.body.appendChild(el);
  try { const doc = await nfElementToPdf(el, 'Faculty close to Bronze Tier', col === 'all' ? 'All colleges' : col); doc.save('Close-to-Bronze-' + fileStamp() + '.pdf'); } finally { el.remove(); }
  setStatus('Close to Bronze report downloaded: ' + list.length + ' faculty.');
}

/* Email drafts for "Close to Bronze": a ZIP of ready-to-send draft files (.eml, one per person, opened by Outlook as an unsent
   message with To, Cc, Subject and text filled in) plus a CSV of the same content for a mail merge. Nothing is sent from here. */
function ctbEmail(r) {
  const nm = latinOnly(r.name) || r.name;
  const items = (r.route === 'EMC 1-5 route' ? r.a.silver.emcMissing.map(k => { const c = S.catalog && S.catalog.get(k); return c ? c.name : k; }) : r.need.split('; ')).filter(Boolean);
  const subject = r.away === 1 ? 'You are 1 badge away from Bronze Tier' : 'You are 2 badges away from Bronze Tier';
  const lines = ['Dear ' + nm + ',', '',
    'Thank you for your engagement with the AU Faculty Professional Development Framework. You are close to earning Bronze Tier: you need only ' + (r.away === 1 ? '1 more badge' : '2 more badges') + '.', '',
    'What you have completed so far:', r.done ? r.done.split('; ').map(x => '  - ' + x).join('\n') : '  - No badges counted yet', '',
    r.route === 'EMC 1-5 route' ? 'What is still needed (Essentials of Moodle Certification, EMC 1-5):' : 'What is still needed:', items.map(x => '  - ' + x).join('\n'), '',
    'We encourage you to complete these soon so that your Bronze Tier is confirmed.', '',
    'If you need any assistance, please reply to this email.', '', 'Kind regards,', 'Teaching & Learning Center', 'Ajman University'];
  return { subject, body: lines.join('\n') };
}
function exportCloseToBronzeEmails() {
  const list = closeToBronzeList();
  if (!list.length) { setStatus('No faculty are 1 or 2 badges away from Bronze in this selection.'); return; }
  const enc = new TextEncoder(), files = [], csv = [['Name', 'Email', 'College', 'Badges still needed', 'Subject', 'Message']];
  list.forEach((r, i) => {
    const m = ctbEmail(r);
    const eml = ['X-Unsent: 1', 'To: ' + r.email, 'Cc: ' + EMAIL_CC, 'Subject: =?UTF-8?B?' + utf8b64(m.subject) + '?=', 'MIME-Version: 1.0', 'Content-Type: text/plain; charset=utf-8', 'Content-Transfer-Encoding: base64', '', wrap64(utf8b64(m.body.replace(/\n/g, '\r\n'))), ''].join('\r\n');
    const safe = (r.email.split('@')[0] || 'faculty').replace(/[^a-z0-9._-]/gi, '_');
    files.push({ name: String(i + 1).padStart(3, '0') + '-' + safe + '.eml', data: enc.encode(eml) });
    csv.push([r.name, r.email, r.college, r.away, m.subject, m.body]);
  });
  const q = v => '"' + String(v).replace(/"/g, '""') + '"';
  files.push({ name: '_Mail-merge.csv', data: enc.encode('\ufeff' + csv.map(row => row.map(q).join(',')).join('\r\n')) });
  files.push({ name: '_READ-ME.txt', data: enc.encode('Each .eml file is an unsent email draft for one faculty member (To, Cc ' + EMAIL_CC + ', Subject and message filled in).\r\nDouble-click a file to open it in Outlook, check it and press Send. The drafts are not sent automatically.\r\n_Mail-merge.csv has the same content for a Word / Outlook mail merge.\r\n') });
  downloadBlob(zipStore(files), 'Close-to-Bronze-Emails-' + fileStamp() + '.zip');
  setStatus('Email drafts created for ' + list.length + ' faculty. Open the ZIP, then double-click a .eml file to review and send it from Outlook.');
}
function exportSilverAchieversXlsx() {
  const col = S.filters.college;
  const list = S.analyses.filter(a => a.silver.earned && (col === 'all' || a.p.college === col))
    .sort((x, y) => String(x.p.college).localeCompare(String(y.p.college)) || String(x.p.name).localeCompare(String(y.p.name)));
  const aw = a => a.badges.filter(b => SILVER_AWARD_KEYS.includes(b.key));
  const uniq = arr => Array.from(new Set(arr.filter(Boolean)));
  const bronzeText = a => a.bronze.notEligible ? 'New faculty (not eligible for Bronze)' : a.bronze.via === 'emc' ? 'Met: EMC 1-5' : a.bronze.via === 'criteria+emc' ? 'Met: EMC 1-5 and 6 + 1' : a.bronze.earned ? 'Met: 6 + 1' : 'Not recorded (' + bronzeProgressFull(a) + ')';
  const dateOf = a => { const d = aw(a).map(b => b.date).filter(Boolean).sort((x, y) => x - y)[0]; return d ? fmtDate(d) : ''; };
  const themeDone = a => a.themes.filter(t => t.done).map(t => t.short).join('; ');
  const head = ['No.', 'Name', 'Email', 'College', 'Silver badge', 'Course (short name)', 'Silver awarded', 'Bronze requirement', 'Course badges earned', 'Themes completed', 'Discipline Specific Certificate submissions', 'All badges earned'];
  const rows = list.map((a, i) => [i + 1, a.p.name, a.p.email, a.p.college, uniq(aw(a).map(b => b.name)).join('; '), uniq(aw(a).map(b => b.course)).join('; '), dateOf(a), bronzeText(a), a.totalCourses, themeDone(a), a.bronze.disciplineCount, a.badges.map(b => b.name).join('; ')]);
  const by = new Map();
  list.forEach(a => aw(a).forEach(b => { const k = b.name + '||' + (b.course || ''); const o = by.get(k) || { name: b.name, course: b.course || '', n: 0 }; o.n++; by.set(k, o); }));
  const byRows = Array.from(by.values()).sort((x, y) => y.n - x.n).map(o => [o.name, o.course, o.n]);
  const colleges = groupBy(list, a => a.p.college).map(g => [g.name, g.n]).sort((x, y) => y[1] - x[1]);
  const wb = XLSX.utils.book_new();
  const add = (n, aoa, w) => { const ws = XLSX.utils.aoa_to_sheet(aoa); ws['!cols'] = w.map(x => ({ wch: x })); XLSX.utils.book_append_sheet(wb, ws, n); };
  add('Summary', [['Measure', 'Value'], ['Report', 'Silver Achievers'], ['Report generated', genDate()], ['Year', yearText()], ['College filter', col === 'all' ? 'All colleges' : col], ['Total Silver achievers', list.length], ['Silver rule', 'Silver Tier is awarded through the Silver Tier badge (Silver Tier Engagement, Silver Tier Recognition, or AU LIFT - Silver Tier Engagement).']], [30, 100]);
  add('All Silver achievers', [head].concat(rows), [6, 34, 32, 40, 40, 30, 16, 34, 12, 50, 18, 100]);
  add('By badge and course', [['Silver badge', 'Course (short name)', 'Achievers']].concat(byRows), [44, 34, 12]);
  add('By college', [['College', 'Silver achievers']].concat(colleges), [44, 16]);
  XLSX.writeFile(wb, 'Silver-Achievers-' + fileStamp() + '.xlsx');
  setStatus('Silver Achievers report downloaded: ' + list.length + ' faculty.');
}
function exportBronzeAchieversXlsx() {
  const col = S.filters.college;
  const list = S.analyses.filter(a => a.bronze.earned && (col === 'all' || a.p.college === col))
    .sort((x, y) => String(x.p.college).localeCompare(String(y.p.college)) || String(x.p.name).localeCompare(String(y.p.name)));
  const emcOf = a => a.bronze.via === 'emc' || a.bronze.via === 'criteria+emc';
  const crit = a => a.bronze.via === 'criteria' || a.bronze.via === 'criteria+emc';
  const route = a => emcOf(a) && crit(a) ? 'Both (EMC 1-5 and 6 + 1)' : emcOf(a) ? 'EMC 1-5 (all five Essentials of Moodle courses)' : '6 + 1 (6 badges from 3 themes + Discipline Specific Certificate submission)';
  const names = a => a.badges.map(b => b.name).join('; ');
  const emcNames = a => a.badges.filter(b => EMC_KEYS.includes(b.key)).map(b => b.name).join('; ');
  const themeText = a => a.bronze.shown.map(t => t.short + ' (' + t.count + ')').join('; ');
  const dateOf = a => a.bronze.date ? fmtDate(a.bronze.date) : '';
  const head = ['No.', 'Name', 'Email', 'College', 'Bronze route', 'Bronze achieved date', 'Current tier', 'Badges achieved'];
  const emcRows = list.filter(emcOf), critRows = list.filter(crit);
  const wb = XLSX.utils.book_new();
  const add = (n, aoa, w) => { const ws = XLSX.utils.aoa_to_sheet(aoa); ws['!cols'] = w.map(x => ({ wch: x })); XLSX.utils.book_append_sheet(wb, ws, n); };
  add('Summary', [['Measure', 'Value'], ['Report', 'Bronze Achievers'], ['Report generated', genDate()], ['Year', yearText()], ['College filter', col === 'all' ? 'All colleges' : col], ['Total Bronze achievers', list.length], ['Bronze via EMC 1-5', emcRows.length], ['Bronze via 6 + 1', critRows.length], ['Bronze rule', BRONZE_RULE_TEXT]], [30, 90]);
  const base = (a, i) => [i + 1, a.p.name, a.p.email, a.p.college, route(a), dateOf(a), tierName(a.tier), names(a)];
  add('All Bronze achievers', [head].concat(list.map(base)), [6, 34, 32, 40, 44, 18, 12, 100]);
  add('Bronze - EMC 1-5', [['No.', 'Name', 'Email', 'College', 'EMC badges completed', 'Bronze achieved date', 'Current tier']].concat(emcRows.map((a, i) => [i + 1, a.p.name, a.p.email, a.p.college, emcNames(a), dateOf(a), tierName(a.tier)])), [6, 34, 32, 40, 100, 18, 12]);
  add('Bronze - 6 + 1', [['No.', 'Name', 'Email', 'College', 'Themes (badges counted)', 'Badges achieved (6)', 'Discipline Specific Certificate submission', 'Bronze achieved date', 'Current tier']].concat(critRows.map((a, i) => [i + 1, a.p.name, a.p.email, a.p.college, themeText(a), a.badges.filter(b => S.themeMap[b.key]).map(b => b.name).join('; '), a.bronze.disciplineCount ? 'Submitted (' + a.bronze.disciplineCount + ')' : 'Not submitted', dateOf(a), tierName(a.tier)])), [6, 34, 32, 40, 60, 100, 26, 18, 12]);
  XLSX.writeFile(wb, 'Bronze-Achievers-' + fileStamp() + '.xlsx');
  setStatus('Bronze Achievers report downloaded: ' + list.length + ' faculty (' + emcRows.length + ' via EMC 1-5, ' + critRows.length + ' via 6 + 1).');
}
/* ==========================================================================
   11. APP WIRING
   ========================================================================== */
function showNotes() {
  const n = S.notes; const el = $('#notes'); const body = $('#notes-body');
  const items = [];
  items.push(`${n.rowsRead} rows read: ${n.definitions} badge definitions without an issue, ${n.excluded} test rows removed, ${n.duplicates} repeat issuances merged.`);
  if (n.undated) items.push(`${n.undated} issuances have no readable date and are left off the timeline.`);
  if (n.unmappedBadges.size) items.push(`${n.unmappedBadges.size} earned badges have no theme or category (they do not count toward Bronze): ${Array.from(n.unmappedBadges.keys()).slice(0, 8).join('; ')}${n.unmappedBadges.size > 8 ? '...' : ''}.`);
  items.push('Case Study Teaching and Writing counts as 2 sessions in Inclusive Teaching & Learner Support, so one completion finishes that theme.');
  { const nf = Array.from(S.people.values()).filter(p => p.newFaculty).length; if (nf) items.push(`${nf} new faculty (badges from New Faculty course offerings) are not eligible for Bronze Tier, so they show no Bronze progress.`); }
  items.push('The Heart of Teaching: the main badge and its Bonus Badge each count as 1, so holding both gives 2 badges and finishes Inclusive Teaching & Learner Support.');
  if (S.attendance) items.push(`Attendance report ${S.attendanceFile}: ${S.attendance.rows.length} attended sessions by ${S.attendance.byEmail.size} faculty. It adds the Faculty attending a session series to participation and the sessions list on individual reports; tiers, Bronze and Silver are not affected.`);
  if (S.courseFile) items.push(`Course report ${S.courseFile}: ${S.courseCount} courses aligned to categories. Categories ignored: ${(S.courseIgnored || []).join('; ') || 'none'}.`); else items.push('Using the built-in course list (from the supplied Course Report). Load your latest course report to re-align categories.');
  alignmentReview().forEach(t => items.push(t));
  if (n.unmappedColleges.size) items.push(`${Array.from(n.unmappedColleges.values()).reduce((a, b) => a + b, 0)} faculty have a college value that could not be matched (shown as "${UNMAPPED_COLLEGE}"): ${Array.from(n.unmappedColleges.keys()).slice(0, 6).join('; ')}.`);
  if (!Array.from(S.catalog.keys()).some(isDisciplineKey)) items.push(`No "${BRONZE_DISCIPLINE_NAME}" badge was found in this file, so only faculty who completed EMC 1-5 can be Bronze eligible until it appears.`);
  items.push('Rank and Silver evidence are not in the Moodle badge report.');
  body.innerHTML = '<ul>' + items.map(i => `<li>${esc(i)}</li>`).join('') + '</ul>';
  el.hidden = false;
}

function refreshAll() {
  if (!S.loaded) return;
  runAnalyses(); refreshFilters();
  $('#empty').hidden = true;
  showView(S.view, true);
}

function showView(v, noFocus) {
  S.view = v;
  ['individual', 'college'].forEach(id => {
    const on = id === v;
    const tab = $('#tab-' + id); tab.setAttribute('aria-selected', on); tab.tabIndex = on ? 0 : -1;
    $('#panel-' + id).hidden = !on || !S.loaded;
  });
  if (!S.loaded) { $('#empty').hidden = false; return; }
  if (v === 'individual') renderIndividual(); else renderCollege();
  try { history.replaceState(null, '', '#' + v); } catch (e) { /* ignore */ }
}

async function loadFile(file) {
  try {
    setStatus('Reading ' + file.name + '...');
    const raw = await readRowsFromFile(file);
    S.rows = normalizeRows(raw); S.fileName = file.name;
    S.selected = null; S.year = latestYear();
    buildModel(S.rows);
    if (!S.people.size) throw new Error('No badge issuances (rows with an email address) were found in this file.');
    refreshAll(); showNotes();
    setStatus(`Loaded ${file.name}: ${S.people.size} faculty, ${Array.from(S.people.values()).reduce((s, p) => s + p.badges.size, 0)} badge issuances.`);
  } catch (e) {
    console.error(e); setStatus('Could not load the file. ' + e.message, true);
  }
}

/* ---- Course Report (Moodle course categories) ---- */
function categoryCode(cat) {
  const c = String(cat || '').toLowerCase();
  if (/learning design/.test(c)) return 'LD';
  if (/assessment/.test(c)) return 'AF';
  if (/inclusive/.test(c)) return 'IT';
  if (/digital pedagogy/.test(c)) return 'DP';
  if (/reflective/.test(c)) return 'RP';
  if (/ai certificate/.test(c)) return 'AI';
  if (/evidence hub/.test(c)) return 'EH';
  if (/silver/.test(c)) return 'ST';
  if (/self-?\s?paced/.test(c)) return 'SP';
  return null;   // Course catalogue, master courses, information sessions, etc. are ignored
}
function parseCourseReport(raw) {
  if (!raw.length) throw new Error('The course report is empty.');
  const lk = {}; Object.keys(raw[0]).forEach(k => { lk[String(k).trim().toLowerCase()] = k; });
  const col = (...n) => n.map(x => lk[x]).find(Boolean);
  const cShort = col('course short name', 'course shortname', 'short name'), cStart = col('course start date', 'start date', 'course start');
  const starts = {};
  if (cShort && cStart) raw.forEach(r => { const d = parseDate(r[cStart]); if (d && r[cShort]) starts[courseKey(r[cShort])] = d; });
  const cCat = col('category name', 'category'), cName = col('course full name', 'course name', 'full name'), cPts = col('cpd points', 'cpd'), cPro = col('provider type'), cDel = col('type of delivery', 'delivery');
  if (!cCat || !cName) throw new Error('The course report needs "Category name" and "Course full name" columns. Found: ' + Object.keys(raw[0]).join(', '));
  const out = new Map(); const ignored = new Set();
  raw.forEach(r => {
    const code = categoryCode(r[cCat]); const name = tidyName(r[cName]);
    if (!name) return;
    if (!code) { ignored.add(String(r[cCat]).trim()); return; }
    const key = canon(name);
    if (key === 'test' || /\btest\b|duplicate/.test(key)) return;
    let e = out.get(key); if (!e) { e = [key, name, code, 0, '', '']; out.set(key, e); }
    const pts = parseFloat(r[cPts]); if (!isNaN(pts) && pts > e[3]) e[3] = pts;
    if (cPro && r[cPro] && !e[4]) e[4] = String(r[cPro]); if (cDel && r[cDel] && !e[5]) e[5] = String(r[cDel]);
  });
  if (!out.size) throw new Error('No courses in the known PD categories were found in this file.');
  return { list: Array.from(out.values()), ignored: Array.from(ignored), starts };
}
/* Compare the badge report with the course report. */
function alignmentReview() {
  const items = []; if (!S.loaded) return items;
  const miss = [];
  S.catalog.forEach(c => { if (c.count > 0 && !COURSE_BY_KEY[c.key] && !SILVER_AWARD_KEYS.includes(c.key) && !isDisciplineKey(c.key) && !SERIES_THEME_BADGES[c.key] && !HEART_RE.test(c.key)) miss.push(c.name); });
  if (miss.length) items.push(`${miss.length} earned badge(s) are not in the course report, so they have no category: ${miss.slice(0, 6).join('; ')}${miss.length > 6 ? '...' : ''}.`);
  if (!Array.from(S.catalog.values()).some(c => c.count > 0 && isDisciplineKey(c.key)) && !Object.keys(COURSE_BY_KEY).some(isDisciplineKey)) items.push('"Discipline Specific Certificates Submission" is in neither report.');
  return items;
}
async function loadCourseReport(file) {
  try {
    setStatus('Reading course report ' + file.name + '...');
    const parsed = parseCourseReport(await readRowsFromFile(file));
    S.themeMap = setCatalog(parsed.list); S.courseFile = file.name; S.courseCount = parsed.list.length; S.courseIgnored = parsed.ignored; S.courseStarts = parsed.starts;
    if (S.loaded) { applyThemeMap(); refreshAll(); showNotes(); }
    setStatus(`Course report loaded: ${parsed.list.length} courses aligned to categories.` + (S.loaded ? '' : ' Now load the badge report.'));
    const b = $('#course-state'); if (b) b.textContent = 'Course report: ' + file.name;
  } catch (e) { console.error(e); setStatus('Could not load the course report. ' + e.message, true); }
}
function parseAttendanceReport(raw) {
  if (!raw.length) throw new Error('The attendance report is empty.');
  const lk = {}; Object.keys(raw[0]).forEach(k => { lk[String(k).trim().toLowerCase()] = k; });
  const col = (...n) => n.map(x => lk[x]).find(Boolean);
  const cE = col('email address', 'email'), cC = col('college'), cN = col('course full name', 'course name'), cCat = col('category name', 'category'),
    cSes = col('session date'), cSt = col('user session status', 'status'), cStart = col('course start date', 'start date'),
    cShort = col('course short name with link', 'course short name'), cFull = col('full name with link', 'full name', 'name');
  if (!cE || !cSes) throw new Error('The attendance report needs "Email address" and "Session date" columns. Found: ' + Object.keys(raw[0]).join(', '));
  const seen = new Set(); const rows = []; let skipped = 0;
  raw.forEach(r => {
    const email = String(r[cE] || '').trim().toLowerCase(); if (!email) return;
    const st = String(cSt ? r[cSt] : 'P').trim().toUpperCase();
    if (cSt && st !== 'P') { skipped++; return; }
    const session = parseDate(r[cSes]); const start = cStart ? parseDate(r[cStart]) : null;
    const course = String(cN ? r[cN] : '').replace(/\s+/g, ' ').trim();
    const key = email + '|' + String(cShort ? r[cShort] : course).trim().toLowerCase() + '|' + (session ? session.getTime() : '');
    if (seen.has(key)) return; seen.add(key);
    rows.push({ email, name: String(cFull ? r[cFull] : '').trim(), college: String(cC ? r[cC] : '').trim(), collegeClean: cleanCollege(cC ? r[cC] : ''), course, category: String(cCat ? r[cCat] : '').trim(), short: String(cShort ? r[cShort] : '').trim(), session, start });
  });
  if (!rows.length) throw new Error('No attended sessions (status P) were found in this file.');
  const byEmail = new Map(); rows.forEach(r => { if (!byEmail.has(r.email)) byEmail.set(r.email, []); byEmail.get(r.email).push(r); });
  return { rows, byEmail, skipped };
}
async function loadAttendanceReport(file) {
  try {
    setStatus('Reading attendance report ' + file.name + '...');
    S.attendance = parseAttendanceReport(await readRowsFromFile(file)); S.attendanceFile = file.name;
    if (S.loaded) { refreshAll(); showNotes(); }
    setStatus(`Attendance report loaded: ${S.attendance.rows.length} attended sessions, ${S.attendance.byEmail.size} faculty.` + (S.loaded ? '' : ' Now load the badge report.'));
    const b = $('#att-state'); if (b) b.textContent = 'Attendance report: ' + file.name;
  } catch (e) { console.error(e); setStatus('Could not load the attendance report. ' + e.message, true); }
}
/* Drop zone: decide which report a file is. */
async function routeFile(file) {
  try {
    const raw = await readRowsFromFile(file); const keys = raw.length ? Object.keys(raw[0]).map(k => String(k).trim().toLowerCase()) : [];
    if (keys.includes('session date') || keys.includes('user session status')) return loadAttendanceReport(file);
    if (keys.includes('category name') || keys.includes('course full name')) return loadCourseReport(file);
  } catch (e) { /* fall through to the badge loader, which reports errors */ }
  return loadFile(file);
}

async function loadSidecar(file, kind) {
  try {
    const raw = await readRowsFromFile(file); if (!raw.length) throw new Error('The file is empty.');
    const lk = {}; Object.keys(raw[0]).forEach(k => { lk[k.trim().toLowerCase()] = k; });
    const col = (...names) => names.map(n => lk[n]).find(Boolean);
    if (kind === 'roster') {
      const e = col('email', 'email address'), d = col('department', 'dept'), r = col('rank', 'academic rank'), h = col('hire date', 'hire_date', 'hired');
      if (!e) throw new Error('Roster needs an "email" column.');
      S.roster = new Map();
      raw.forEach(row => { const em = String(row[e] || '').trim().toLowerCase(); if (em) S.roster.set(em, { dept: d ? String(row[d] || '').trim() : '', rank: r ? String(row[r] || '').trim() : '', hire: h ? String(row[h] || '').trim() : '' }); });
      if (S.loaded) { applyRoster(); }
      setStatus(`Roster loaded: ${S.roster.size} people.`);
    } else {
      const b = col('badge', 'name', 'badge name'), t = col('theme');
      if (!b || !t) throw new Error('Theme map needs "badge" and "theme" columns.');
      let n = 0;
      raw.forEach(row => {
        const key = canon(row[b]); let th = String(row[t] || '').trim(); if (!key || !th) return;
        let id = THEMES.find(x => x.id.toLowerCase() === th.toLowerCase() || x.name.toLowerCase() === th.toLowerCase() || x.short.toLowerCase() === th.toLowerCase());
        if (!id && /^[1-5]$/.test(th)) id = THEMES[+th - 1];
        if (id) { S.themeMap[key] = id.id; n++; }
      });
      if (S.loaded) { applyThemeMap(); showNotes(); }
      setStatus(`Theme map loaded: ${n} badges assigned.`);
    }
    if (S.loaded) refreshAll();
  } catch (e) { console.error(e); setStatus('Could not load the file. ' + e.message, true); }
}

function downloadThemeTemplate() {
  const rows = [['badge', 'theme']];
  const cats = S.loaded ? Array.from(S.catalog.values()).filter(c => c.count > 0) : Object.keys(DEFAULT_THEME_MAP).map(k => ({ name: k, key: k }));
  cats.sort((a, b) => a.name.localeCompare(b.name)).forEach(c => rows.push([c.name, S.themeMap[c.key] || '']));
  rows.push([], ['Themes: ' + THEMES.map(t => t.id + ' = ' + t.name).join('; ')]);
  const csv = rows.map(r => r.map(v => '"' + String(v).replace(/"/g, '""') + '"').join(',')).join('\r\n');
  const a = document.createElement('a'); a.href = URL.createObjectURL(new Blob([csv], { type: 'text/csv' })); a.download = 'badge-theme-map-template.csv'; document.body.appendChild(a); a.click(); a.remove();
}

/* ---- theme (light / dark) ---- */
function effectiveDark() { const t = document.documentElement.dataset.theme; return t === 'dark' || (t === 'auto' && matchMedia('(prefers-color-scheme: dark)').matches); }
function applyTheme(t) {
  document.documentElement.dataset.theme = t;
  const dark = effectiveDark(); const b = $('#btn-theme');
  b.setAttribute('aria-pressed', dark); $('#theme-icon').textContent = dark ? '☀' : '☾';
}

function runAction(act) {
  try {
    if (act === 'print') window.print();
    else if (act === 'ind-pdf') exportIndividualPdf().catch(e => setStatus('Could not create the PDF. ' + e.message, true));
    else if (act === 'ind-email') emailIndividual('dialog');
    else if (act === 'ind-web') emailIndividual('web');
    else if (act === 'ind-xlsx') exportIndividualXlsx();
    else if (act === 'college-pdf') exportCollegePdf().catch(e => setStatus('Could not create the PDF. ' + e.message, true));
    else if (act === 'college-xlsx') exportCollegeXlsx();
    else if (act === 'college-email') showBulkDialog();
    else if (act === 'bronze-xlsx') exportBronzeAchieversXlsx();
    else if (act === 'portal-build') buildFacultyPortal();
    else if (act === 'nf-pdf') exportNewFacultyPdfs();
    else if (act === 'ctb-xlsx') exportCloseToBronzeXlsx();
    else if (act === 'ctb-email') exportCloseToBronzeEmails();
    else if (act === 'ctb-pdf') exportCloseToBronzePdf().catch(e => setStatus('Could not create the PDF. ' + e.message, true));
    else if (act.startsWith('cmp-xlsx-')) exportComparisonXlsx(act.slice(9));
    else if (act.startsWith('cmp-pdf-')) exportComparisonPdf(act.slice(8)).catch(e => setStatus('Could not create the PDF. ' + e.message, true));
    else if (act === 'silver-xlsx') exportSilverAchieversXlsx();
    else if (act === 'college-records') exportFacultyRecords();
  } catch (e) { console.error(e); setStatus('Export failed. ' + e.message, true); }
}

function init() {
  const stored = safeStore('au-pd-theme'); applyTheme(stored === 'light' || stored === 'dark' ? stored : 'auto');
  $('#btn-theme').addEventListener('click', () => { const next = effectiveDark() ? 'light' : 'dark'; safeStore('au-pd-theme', next); applyTheme(next); if (S.loaded) showView(S.view, true); });
  matchMedia('(prefers-color-scheme: dark)').addEventListener('change', () => { applyTheme(document.documentElement.dataset.theme); if (S.loaded) showView(S.view, true); });

  // tabs
  const tabs = $$('[role="tab"]');
  tabs.forEach((t, i) => {
    t.addEventListener('click', () => showView(t.id.replace('tab-', '')));
    t.addEventListener('keydown', e => {
      let j = null; if (e.key === 'ArrowRight') j = (i + 1) % tabs.length; else if (e.key === 'ArrowLeft') j = (i + tabs.length - 1) % tabs.length; else if (e.key === 'Home') j = 0; else if (e.key === 'End') j = tabs.length - 1;
      if (j !== null) { e.preventDefault(); tabs[j].focus(); showView(tabs[j].id.replace('tab-', '')); }
    });
  });

  // files
  $('#file-badges').addEventListener('change', e => { if (e.target.files[0]) loadFile(e.target.files[0]); e.target.value = ''; });
  $('#file-attendance').addEventListener('change', e => { if (e.target.files[0]) loadAttendanceReport(e.target.files[0]); e.target.value = ''; });
  $('#file-course').addEventListener('change', e => { if (e.target.files[0]) loadCourseReport(e.target.files[0]); e.target.value = ''; });
  $('#file-roster').addEventListener('change', e => { if (e.target.files[0]) loadSidecar(e.target.files[0], 'roster'); e.target.value = ''; });
  $('#file-map').addEventListener('change', e => { if (e.target.files[0]) loadSidecar(e.target.files[0], 'map'); e.target.value = ''; });
  $('#btn-map-template').addEventListener('click', downloadThemeTemplate);
  const dz = $('#dropzone');
  ['dragenter', 'dragover'].forEach(ev => document.addEventListener(ev, e => { e.preventDefault(); dz.classList.add('dragging'); }));
  ['dragleave', 'drop'].forEach(ev => document.addEventListener(ev, e => { e.preventDefault(); dz.classList.remove('dragging'); }));
  document.addEventListener('drop', e => { const fs = e.dataTransfer ? Array.from(e.dataTransfer.files) : []; fs.reduce((p, f) => p.then(() => routeFile(f)), Promise.resolve()); });

  // settings
  $('#btn-settings').addEventListener('click', e => { const s = $('#settings'); const open = s.hidden; s.hidden = !open; e.currentTarget.setAttribute('aria-expanded', open); });
  $('#set-active').addEventListener('change', e => { S.activeDays = Math.max(7, Math.min(365, +e.target.value || 60)); e.target.value = S.activeDays; if (S.loaded) refreshAll(); });

  // filters
  $$('.year-select').forEach(sel => sel.addEventListener('change', e => { S.year = e.target.value; refreshAll(); }));
  $('#f-college').addEventListener('change', e => { S.filters.college = e.target.value; renderCollege(); });
  $('#f-status').addEventListener('change', e => { S.filters.status = e.target.value; renderCollege(); });

  // search
  $('#q').addEventListener('input', renderSearchResults);
  $('#q').addEventListener('keydown', e => { if (e.key === 'Enter') { const b = $('#results button'); if (b) { e.preventDefault(); selectPerson(b.dataset.email); } } });
  $('#results').addEventListener('click', e => { const b = e.target.closest('button[data-email]'); if (b) selectPerson(b.dataset.email); });

  // actions (event delegation)
  document.addEventListener('click', e => { const b = e.target.closest('[data-act]'); if (b) runAction(b.dataset.act); });

  const hash = location.hash.replace('#', '');
  S.view = ['individual', 'college'].includes(hash) ? hash : 'individual';
  showView(S.view, true);
}

if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', init); else init();
/* ---- Access screen: the dashboard opens only for the TLC administrators below. This is a convenience screen, not
   security (a static page cannot verify who someone is). Share the dashboard file only with these people. ---- */
const ADMIN_EMAILS = ['m.manakavalan@ajman.ac.ae', 'm.manakvalan@ajman.ac.ae', 'm.amin@ajman.ac.ae', 'hanin.a@ajman.ac.ae', 's.gul@ajman.ac.ae'];
function adminGate() {
  let ok = false; try { ok = sessionStorage.getItem('au-pd-admin') === '1'; } catch (e) { /* storage blocked: ask each time */ }
  if (ok) return;
  const ov = document.createElement('div');
  ov.style.cssText = 'position:fixed;inset:0;z-index:99999;background:linear-gradient(120deg,#0a3d62,#0a5c8c);display:flex;align-items:center;justify-content:center;padding:20px;font-family:"Segoe UI",Tahoma,Arial,sans-serif';
  ov.innerHTML = '<div style="background:#fff;border-radius:14px;max-width:420px;width:100%;padding:26px 24px;box-shadow:0 10px 40px rgba(0,0,0,.35)"><div style="font-size:11px;letter-spacing:1.4px;text-transform:uppercase;color:#0a5c8c">Ajman University \u00b7 Teaching &amp; Learning Center</div><h1 style="margin:6px 0 4px;font-size:22px;color:#0a3d62">Faculty PD Dashboard</h1><p style="margin:0 0 14px;color:#465868;font-size:14px">This dashboard is for TLC administrators. Enter your university email address to continue.</p><input id="gate-em" type="email" placeholder="name@ajman.ac.ae" autocomplete="email" style="width:100%;padding:12px;font-size:16px;border:2px solid #b9c8d6;border-radius:9px;box-sizing:border-box"><button id="gate-go" type="button" style="margin-top:12px;background:#0a5c8c;color:#fff;border:0;border-radius:9px;padding:12px 22px;font-size:15px;font-weight:700;cursor:pointer">Continue</button><div id="gate-err" style="margin-top:10px;color:#b3261e;font-size:14px"></div></div>';
  document.body.appendChild(ov);
  const go = () => {
    const v = ov.querySelector('#gate-em').value.trim().toLowerCase();
    if (ADMIN_EMAILS.includes(v)) { try { sessionStorage.setItem('au-pd-admin', '1'); } catch (e) { /* ignore */ } ov.remove(); }
    else ov.querySelector('#gate-err').textContent = 'This email address does not have access to the dashboard. Please contact the Teaching & Learning Center.';
  };
  ov.querySelector('#gate-go').addEventListener('click', go);
  ov.querySelector('#gate-em').addEventListener('keydown', e => { if (e.key === 'Enter') go(); });
  setTimeout(() => ov.querySelector('#gate-em').focus(), 50);
}
adminGate();
})();
