/**
 * Usage (run from any folder):
 *   node apply-education-level-patch.js <path/to/server.js> <path/to/StudentDashboard.jsx> <path/to/ManageAssessments.jsx>
 *
 * - Makes a .bak backup of every file first.
 * - Every edit must match EXACTLY ONE place; otherwise the script stops
 *   and writes nothing for that file.
 * - Safe to run only once per file (it refuses if already patched).
 */
const fs = require('fs');

function load(p) {
  const raw = fs.readFileSync(p, 'utf8');
  const crlf = raw.includes('\r\n');
  return { raw, crlf, text: raw.replace(/\r\n/g, '\n') };
}
function save(p, f, text) {
  fs.writeFileSync(p + '.bak', f.raw);
  fs.writeFileSync(p, f.crlf ? text.replace(/\n/g, '\r\n') : text);
}
function once(text, find, repl, label) {
  const parts = text.split(find);
  if (parts.length !== 2) {
    throw new Error('[' + label + '] expected exactly 1 match, found ' + (parts.length - 1));
  }
  return parts[0] + repl + parts[1];
}


function rx(text, re, fn, label) {
  const g = new RegExp(re.source, re.flags.replace('g', '') + 'g');
  const m = text.match(g);
  if (!m || m.length !== 1) {
    throw new Error('[' + label + '] expected exactly 1 match, found ' + (m ? m.length : 0));
  }
  return text.replace(re, fn);
}

/* ===================================================================== */
/*  SERVER.JS                                                             */
/* ===================================================================== */
const LEVELS_BLOCK = `/* ----------------------------------------------------------------------------
 *  EDUCATION LEVELS (dynamic) + NEXT-STEP PATHWAYS
 *  Admin can add any level (10th, 11th, 12th, Degree, Diploma, PG ...).
 *  Each CareerField stores pathways per level key. First item = best path.
 * --------------------------------------------------------------------------*/
const educationLevelSchema = new Schema({
  key: { type: String, required: true, unique: true, lowercase: true, trim: true },
  label: { type: String, required: true },
  subtitle: { type: String, default: '' },
  nextStepLabel: { type: String, default: '' },
  order: { type: Number, default: 0 },
  isActive: { type: Boolean, default: true },
}, { timestamps: true });
const EducationLevel = model('EducationLevel', educationLevelSchema);

const LEVEL_KEY_RE = /^[a-z0-9-]+$/;

const DEFAULT_LEVELS = [
  { key: '10th', label: '10th Standard (SSLC)', subtitle: 'Find the best stream or diploma after 10th', nextStepLabel: 'After 10th (SSLC)', order: 1 },
  { key: '11th', label: '11th Standard (1st PU)', subtitle: 'Plan your entrance prep and subject focus', nextStepLabel: 'During 11th (1st PU)', order: 2 },
  { key: '12th', label: '12th / PU / +2', subtitle: 'Find the best degree or course after 12th', nextStepLabel: 'After 12th (PU / +2)', order: 3 },
  { key: 'degree', label: 'Degree / Graduation', subtitle: 'Find the best masters, exam or job route', nextStepLabel: 'After Degree', order: 4 },
];

const P = (...pairs) => pairs.map(([title, detail]) => ({ title, detail }));

const DEFAULT_PATHWAYS = {
  'Engineering & Technology': {
    '10th': P(
      ['Science (PCM) in 11th–12th PU', 'The strongest route to B.E./B.Tech via KCET, JEE Main or COMEDK. Keep Maths and Physics strong; consider Computer Science as an extra subject.'],
      ['Diploma in Engineering (Polytechnic)', '3-year diploma with early hands-on skills; join B.E. in the 2nd year through lateral entry.'],
      ['ITI / technical trades', 'Short, job-oriented training for electrician, fitter, electronics and similar trades.'],
    ),
    '11th': P(
      ['Stay on PCM and start KCET / JEE / COMEDK preparation', 'Build strong Maths and Physics basics now; take regular mock tests from the 2nd PU start.'],
      ['Learn coding or electronics alongside PU', 'Python, basic web development or Arduino projects strengthen your profile for any engineering branch.'],
      ['Backup plan: BCA / B.Sc. Computer Science', 'Keep this route in mind in case the entrance rank does not match your branch choice.'],
    ),
    '12th': P(
      ['B.E. / B.Tech (CSE, ECE, Mechanical, Civil)', 'Apply through KCET, JEE Main or COMEDK. Pick the branch that matches your interest, not only the cutoff.'],
      ['BCA → MCA', 'Software-focused route for coding careers without heavy entrance pressure.'],
      ['B.Sc. Computer Science / Electronics', "Strong fundamentals before a master's degree or a tech job."],
    ),
    degree: P(
      ['M.Tech / MCA via GATE or PGCET', 'Deepen a specialization such as AI, VLSI, Data Science or Structural Engineering.'],
      ['Job-ready upskilling + campus placement', 'Cloud, full-stack, data or embedded certifications make fresh graduates much more hireable.'],
      ['MS abroad or MBA (Tech Management)', 'For research-heavy careers or a move into tech leadership.'],
    ),
  },
  'Medicine & Healthcare': {
    '10th': P(
      ['Science (PCB / PCMB) in 11th–12th PU', 'Required for MBBS, BDS, nursing, pharmacy and allied health. Build Biology and Chemistry fundamentals now.'],
      ['Paramedical diploma (DMLT, Radiology, OT Technician)', 'Shorter, job-ready healthcare programmes after 10th.'],
      ['Science (PCMB) to keep options open', 'Covers both medical and engineering paths if you are still deciding.'],
    ),
    '11th': P(
      ['Focus on Biology and Chemistry and begin NEET preparation', 'NCERT-based study plus weekly tests during 11th and 12th is the proven route.'],
      ['Join a NEET foundation course or test series', 'Structured practice helps you cover the syllabus in time.'],
      ['Backup plan: allied health (B.Sc. Nursing, BPT, B.Pharm)', 'Strong careers with shorter training if NEET rank falls short.'],
    ),
    '12th': P(
      ['MBBS / BDS / BAMS through NEET-UG', 'Consider BDS, BAMS and BHMS as alternative routes into medicine.'],
      ['B.Sc. Nursing / BPT / B.Pharm', 'High-demand healthcare careers with shorter training than MBBS.'],
      ['B.Sc. Allied Health (Lab Tech, Nutrition, Optometry)', 'Diagnostic and wellness careers that work alongside hospitals and clinics.'],
    ),
    degree: P(
      ['MD / MS through NEET-PG (for MBBS graduates)', 'Choose a specialization based on interest and lifestyle.'],
      ['M.Sc. / MPT / M.Pharm in your field', 'Specialize in clinical, research or industry roles.'],
      ['Public health or hospital administration (MPH / MHA)', 'Leadership and management route in healthcare.'],
    ),
  },
  'Commerce & Business': {
    '10th': P(
      ['Commerce stream in 11th–12th PU', 'Accountancy, Business Studies, Economics. Choose Maths or Computer Science as an elective for analytics or CA options.'],
      ['Diploma in Accounting / Business Studies', 'A practical early route into accounts and office roles.'],
      ['Science (PCM) with Economics', 'Keeps both business and technology options open.'],
    ),
    '11th': P(
      ['Choose electives smartly (Maths / Computer Science)', 'Opens analytics, CA and management paths later.'],
      ['Start CA Foundation preparation early', 'Register after 12th, but begin accounts and law basics now.'],
      ['Build Excel, Tally and small business-project experience', 'Practical skills that stand out in any commerce career.'],
    ),
    '12th': P(
      ['B.Com / BBA / BBM', 'Flexible degrees for finance, marketing, HR and management; add an elective focus from year 2.'],
      ['CA / CS / CMA Foundation', 'Professional routes you can start right after 12th alongside a degree.'],
      ['Integrated management programmes (IPMAT, CUET)', 'Top-institute programmes leading directly to an MBA.'],
    ),
    degree: P(
      ['MBA via CAT / KMAT / PGCET', 'Choose Finance, Marketing, HR or Business Analytics to match your strengths.'],
      ['CA Intermediate / CMA / CFA', 'Professional certifications that raise salary and credibility.'],
      ['Analyst roles + certifications', 'Financial modelling, digital marketing or data analytics certificates help you land a first job.'],
    ),
  },
  'Arts & Humanities': {
    '10th': P(
      ['Arts / Humanities in 11th–12th PU', 'History, Political Science, Economics, Sociology and Languages build the base for law, civil services, journalism and psychology.'],
      ['Commerce with Economics', 'Balanced choice if you like social subjects but want business options too.'],
      ['Diploma in Journalism / Languages / Fine Arts', 'Early skill-based routes for media and communication careers.'],
    ),
    '11th': P(
      ['Choose a humanities combination that fits your target (law, UPSC, media)', 'Pair History, Political Science and Economics for civil services or law.'],
      ['Start reading and CLAT / CUET basics', 'Daily newspaper reading and logical reasoning practice pay off quickly.'],
      ['Build a writing and debate portfolio', 'Blogs, school magazines and debates strengthen any arts career.'],
    ),
    '12th': P(
      ['BA LLB (5-year) through CLAT / CUET', 'The main route to a law career; prepare early for the best colleges.'],
      ['BA (Political Science / Psychology / Economics / Sociology)', 'Foundation for civil services, research, counselling and policy work.'],
      ['BJMC / Mass Communication', 'For journalism, media, PR and content careers.'],
    ),
    degree: P(
      ['LLB / LLM or MA in your subject', 'Specialize for legal practice, academia or policy research.'],
      ['UPSC / KPSC civil services or UGC NET', 'Long-term public service and teaching routes.'],
      ['M.Sc. Psychology / PG Journalism', 'Professional postgraduate routes into counselling and media.'],
    ),
  },
  'Design & Creative Media': {
    '10th': P(
      ['Any PU stream plus a design portfolio', 'Design entrances accept all streams; take PCM if you may want Architecture. Start a sketching or digital portfolio now.'],
      ['Diploma in Design / Animation / Interior Design', 'Hands-on creative training right after 10th.'],
      ['Short courses in graphic design, photography, video editing', 'Low-cost way to test your interest and grow your portfolio.'],
    ),
    '11th': P(
      ['Build your portfolio and learn tools (Figma, Photoshop, Blender)', 'A strong portfolio matters as much as exam marks.'],
      ['Prepare for UCEED / NID DAT / NIFT', 'Practice drawing, visual reasoning and design aptitude from now.'],
      ['If Architecture interests you, keep Maths and start NATA practice', 'NATA needs Maths in 12th.'],
    ),
    '12th': P(
      ['B.Des through UCEED / NID DAT / NIFT', 'Main route into UX, product, fashion and communication design.'],
      ['B.Arch through NATA / JEE Paper 2', 'For architecture; Maths in 12th required.'],
      ['BFA / Animation & Multimedia degree', 'For fine arts, animation, VFX, game art and film careers.'],
    ),
    degree: P(
      ['M.Des via CEED / NID', 'Specialize in UX, product, communication or animation design.'],
      ['Portfolio-led job (UX, graphic, motion design)', 'Build 4–5 strong case studies and apply to studios and product companies.'],
      ['PG diploma in animation / VFX / game design', 'Fast, skill-focused route into creative industries.'],
    ),
  },
  'Science & Research': {
    '10th': P(
      ['Science (PCM / PCB / PCMB) in 11th–12th PU', 'Pick the combination for the subject you enjoy most; PCMB keeps every science option open.'],
      ['Science with Computer Science / Statistics', 'Ideal for data, AI and research-based careers.'],
      ['Olympiads and science talent exams', 'Build research exposure early.'],
    ),
    '11th': P(
      ['Pick a focus subject and start small research projects', 'Science fairs and lab projects build a strong profile.'],
      ['Prepare for CUET / IISER IAT / NEST', 'Begin concept-level preparation in 11th, practice tests in 12th.'],
      ['Join Olympiads or science clubs', 'Great exposure and a clear signal for top institutes.'],
    ),
    '12th': P(
      ['B.Sc. / Integrated M.Sc. (CUET, IISER IAT, NEST)', 'Main route to research careers with strong lab exposure.'],
      ['B.Sc. Statistics / Data Science / Mathematics', 'In-demand analytical degrees leading to data and AI roles.'],
      ['B.Sc. (Hons) in Physics, Chemistry, Biology or Environmental Science', 'Subject-focused degrees leading to M.Sc., Ph.D. or applied research jobs.'],
    ),
    degree: P(
      ['M.Sc. via CUET-PG / IIT JAM', 'Specialize in your subject at top universities.'],
      ['Ph.D. / JRF through CSIR-NET or GATE', 'The research and teaching career track.'],
      ['Data science / analytics roles with certifications', 'Applied route for science graduates who want industry jobs.'],
    ),
  },
};

// Admin-edited pathways first, then built-in defaults, then the field's course list.
function pathwaysFor(fieldName, doc, levelKey) {
  const fromDb = doc && doc.pathways ? doc.pathways[levelKey] : null;
  let list = (Array.isArray(fromDb) && fromDb.length) ? fromDb : ((DEFAULT_PATHWAYS[fieldName] || {})[levelKey] || []);
  if (!list.length && doc && doc.courses && doc.courses.length) {
    list = doc.courses.slice(0, 3).map((c) => ({ title: c, detail: 'Suggested course in this field.' }));
  }
  return list.map((p) => ({ title: p.title, detail: p.detail || '' }));
}

function buildNextStep(levelDoc, topField, secondField, topDoc, secondDoc, careers) {
  const label = levelDoc.nextStepLabel || levelDoc.label;
  const primary = topField ? pathwaysFor(topField, topDoc, levelDoc.key) : [];
  const alternate = (secondField && secondField !== topField) ? pathwaysFor(secondField, secondDoc, levelDoc.key) : [];
  const bestPath = primary[0] || null;
  return {
    level: levelDoc.key,
    label,
    topField,
    headline: bestPath
      ? 'Based on your answers, "' + bestPath.title + '" is the best next step (' + label + ').'
      : 'Complete more of the assessment to get a clear recommendation.',
    bestPath,
    otherOptions: primary.slice(1),
    alternateField: alternate.length ? secondField : '',
    alternateOptions: alternate.slice(0, 2),
    futureCareers: (careers || []).slice(0, 4),
    growth: (topDoc && topDoc.growth) || '',
    workStyle: (topDoc && topDoc.workStyle) || '',
  };
}

`;

const SEED_BLOCK = `    // ---- Education levels + pathways ----
    if (await EducationLevel.countDocuments() === 0) {
      await EducationLevel.insertMany(DEFAULT_LEVELS);
      console.log('[Seed] Default education levels created');
    }
    // one-time migration from the earlier after10/after12 structure (no-op if not present)
    await CareerField.collection.updateMany({ 'pathways.after10': { $exists: true } }, { $rename: { 'pathways.after10': 'pathways.10th' } });
    await CareerField.collection.updateMany({ 'pathways.after12': { $exists: true } }, { $rename: { 'pathways.after12': 'pathways.12th' } });
    // fill default pathways wherever a level is still empty (never overwrites admin edits)
    for (const [name, lv] of Object.entries(DEFAULT_PATHWAYS)) {
      for (const [lk, list] of Object.entries(lv)) {
        await CareerField.collection.updateOne(
          { name, ['pathways.' + lk + '.0']: { $exists: false } },
          { $set: { ['pathways.' + lk]: list } }
        );
      }
    }
`;

const ROUTES_BLOCK = `/* ---- Education levels (public list for the assessment start screen) ---- */
app.get('/api/education-levels', cached('education-levels', async (req, res) => {
  const levels = await EducationLevel.find({ isActive: true }).sort({ order: 1, createdAt: 1 }).lean();
  res.set('Cache-Control', 'public, max-age=60');
  res.json({ success: true, levels });
}));

/* ---- Admin: manage education levels ---- */
app.get('/api/admin/education-levels', adminOnly, async (req, res) => {
  const levels = await EducationLevel.find().sort({ order: 1, createdAt: 1 }).lean();
  res.json({ success: true, levels });
});
app.post('/api/admin/education-levels', adminOnly, async (req, res) => {
  try {
    const key = String(req.body.key || '').trim().toLowerCase();
    if (!LEVEL_KEY_RE.test(key)) return res.status(400).json({ success: false, message: 'Key can only use lowercase letters, numbers and hyphens (e.g. 11th, degree, diploma).' });
    const level = await EducationLevel.create({
      key, label: req.body.label, subtitle: req.body.subtitle || '',
      nextStepLabel: req.body.nextStepLabel || '', order: Number(req.body.order) || 0,
      isActive: req.body.isActive !== false,
    });
    cacheInvalidate('education-levels');
    res.status(201).json({ success: true, level });
  } catch (err) {
    const dup = err.code === 11000;
    res.status(dup ? 409 : 400).json({ success: false, message: dup ? 'A level with this key already exists' : err.message });
  }
});
app.put('/api/admin/education-levels/:id', adminOnly, async (req, res) => {
  const updates = { ...req.body };
  delete updates.key; // key is permanent - pathways are stored against it
  if (updates.order !== undefined) updates.order = Number(updates.order) || 0;
  const level = await EducationLevel.findByIdAndUpdate(req.params.id, updates, { new: true, runValidators: true });
  cacheInvalidate('education-levels');
  res.json({ success: true, level });
});
app.delete('/api/admin/education-levels/:id', adminOnly, async (req, res) => {
  await EducationLevel.findByIdAndDelete(req.params.id);
  cacheInvalidate('education-levels');
  res.json({ success: true, message: 'Education level deleted' });
});

`;

function patchServer(p) {
  const f = load(p);
  let t = f.text;
  if (t.includes('EducationLevel')) throw new Error('server.js already contains EducationLevel - already patched?');
  const errors = [];
  const step = (fn) => { try { t = fn(t); } catch (e) { errors.push(e.message); } };

  // 1. CareerField schema: pathways (insert right after the schema opening line)
  step((x) => rx(x, /(const careerFieldSchema = new Schema\(\{[^\n]*\n)/,
    (m, a) => a + "  // { [levelKey]: [{ title, detail }] } - first item in each list = best path\n  pathways: { type: Schema.Types.Mixed, default: {} },\n",
    'careerFieldSchema'));

  // 2. AssessmentResult schema: educationLevel
  step((x) => rx(x, /(\n[ \t]*)careerValues: \[\{ type: String \}\],/,
    (m, a) => a + "educationLevel: { type: String, default: '' }," + a + 'careerValues: [{ type: String }],',
    'assessmentResultSchema'));

  // 3. levels block above seedDefaults
  step((x) => rx(x, /async function seedDefaults\(\) \{/, () => LEVELS_BLOCK + 'async function seedDefaults() {', 'seedDefaults anchor'));

  // 4. seed additions at the end of seedDefaults
  step((x) => rx(x, /([ \t]*)\}\s*catch\s*\(err\)\s*\{\s*console\.error\('\[Seed\] error:'/,
    (m) => SEED_BLOCK + m, 'seed end'));

  // 5. routes (placed before the assessment access route)
  step((x) => rx(x, /app\.get\('\/api\/assessment\/access'/, (m) => ROUTES_BLOCK + m, 'routes anchor'));

  // 6. submit handler
  step((x) => rx(x, /const \{\s*studentInfo,\s*academicProfile,\s*careerValues,\s*answers,\s*paymentId,\s*isFreeViaSubscription\s*\} = req\.body;/,
    () => "const { studentInfo, academicProfile, careerValues, answers, paymentId, isFreeViaSubscription, educationLevel } = req.body;\n\n" +
      "    const levelDoc = await EducationLevel.findOne({ key: String(educationLevel || ''), isActive: true }).lean();\n" +
      "    if (!levelDoc) {\n" +
      "      return res.status(400).json({ success: false, message: 'Please select your current class before starting.' });\n" +
      "    }",
    'submit destructure'));

  step((x) => rx(x, /(strengths,\s*growthAreas,)(\s*)\};/,
    (m, a, ws) => a + "\n      educationLevel: levelDoc.key,\n      nextStep: buildNextStep(levelDoc, topField, secondField, topDoc, secondDoc, top10Careers)," + ws + '};',
    'submit result object'));

  step((x) => rx(x, /(\n[ \t]*)result,\s*recommendedStreams,/,
    (m, a) => a + 'result,' + a + 'educationLevel: levelDoc.key,' + a + 'recommendedStreams,',
    'submit create'));

  if (errors.length) throw new Error('nothing written. Problems:\n   - ' + errors.join('\n   - '));
  save(p, f, t);
  console.log('OK  server.js patched (backup: server.js.bak)');
}

function patchDashboard(p) {
  const f = load(p);
  let t = f.text;
  if (t.includes('EducationPathSection')) throw new Error('StudentDashboard.jsx already patched');
  t = rx(t, /import CareerReportCard from '([^']*CareerReportCard\.jsx)';/,
    (m, path) => m + "\nimport EducationPathSection from '" + path.replace('CareerReportCard/CareerReportCard.jsx', 'EducationPathSection/EducationPathSection.jsx') + "';",
    'dashboard import');
  t = rx(t, /<CareerReportCard report=\{viewingReport\}[^>]*\/>/,
    (m) => m + '\n        <EducationPathSection report={viewingReport} />',
    'dashboard modal');
  save(p, f, t);
  console.log('OK  StudentDashboard.jsx patched');
}

function patchManageAssessments(p) {
  const f = load(p);
  let t = f.text;
  if (t.includes('r.educationLevel')) throw new Error('ManageAssessments.jsx already patched');
  t = rx(t, /<th>Student<\/th>\s*<th>Archetype<\/th>/, () => '<th>Student</th><th>Class</th><th>Archetype</th>', 'assessments header');
  t = rx(t, /<td>\{r\.result\?\.archetype \|\| '-'\}<\/td>/, (m) => "<td>{r.educationLevel || '-'}</td>\n                      " + m, 'assessments row');
  save(p, f, t);
  console.log('OK  ManageAssessments.jsx patched');
}

const [serverPath, dashPath, assessPath] = process.argv.slice(2);
if (!serverPath || !dashPath || !assessPath) {
  console.log('Usage: node apply-education-level-patch.js <server.js> <StudentDashboard.jsx> <ManageAssessments.jsx>');
  process.exit(1);
}
let failed = false;
[[patchServer, serverPath], [patchDashboard, dashPath], [patchManageAssessments, assessPath]].forEach(([fn, p]) => {
  try { fn(p); } catch (e) { failed = true; console.error('FAIL ' + p + ' -> ' + e.message); }
});
process.exit(failed ? 1 : 0);
