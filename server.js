/**
 * ============================================================================
 *  MAPMYCAREER360 - EDUCATION CONSULTANT WEBSITE
 *  BACKEND - SINGLE FILE SERVER (server.js)
 * ----------------------------------------------------------------------------
 *  Per client request: everything (DB models, auth, all API routes) lives in
 *  this one file - NO separate routes/ or middleware/ folders/files.
 *
 *  Covers every feature from "Education_Consultant_Website_Quotation_final.pdf":
 *   - Student registration / login / password reset / profile
 *   - Career Assessment (paid + free-for-subscribers) + results
 *   - Subscription plans (Monthly / Quarterly / Yearly)
 *   - Payment Gateway integration hook (Razorpay/PhonePe/Stripe) + invoices
 *   - Student Dashboard data (profile, subscription, assessments, payments)
 *   - KCET Predictor
 *   - PGCET Predictor
 *   - Referral system (assessment/subscription referrals)
 *   - College Admission Referral (separate, can be hidden from student view)
 *   - College Compare
 *   - Admin Panel: dashboard, students, subscriptions, assessments, payments,
 *     referrals, college referrals, KCET/PGCET cutoff data, colleges, courses,
 *     slider/banners, website pages/content, reports, settings
 * ============================================================================
 */

require('dotenv').config();

console.log('RAZORPAY_KEY_ID:', process.env.RAZORPAY_KEY_ID);
console.log(
  'RAZORPAY_KEY_SECRET loaded:',
  !!process.env.RAZORPAY_KEY_SECRET
);

const express = require('express');
const mongoose = require('mongoose');
const cors = require('cors');
const bcrypt = require('bcryptjs');
const jwt = require('jsonwebtoken');
const multer = require('multer');
const path = require('path');
const fs = require('fs');
const XLSX = require('xlsx');
 const nodemailer = require('nodemailer');

const dns = require('dns'); 
const { execFileSync } = require('child_process');

dns.setServers(['8.8.8.8', '1.1.1.1']);

const app = express();

/* ============================================================================
 *  BASIC CONFIG
 * ==========================================================================*/
const PORT = process.env.PORT || 5000;
const NODE_ENV = process.env.NODE_ENV || 'development';
const JWT_SECRET = process.env.JWT_SECRET || 'dev_only_change_me';
const JWT_EXPIRES_IN = process.env.JWT_EXPIRES_IN || '7d';
const MONGO_URI = process.env.MONGO_URI 

// Connection pool sizing - tune via .env as traffic grows. Mongoose/MongoDB driver
// reuses this pool for every request, so we do NOT open a new connection per request.
const DB_MAX_POOL_SIZE = Number(process.env.DB_MAX_POOL_SIZE || 20);
const DB_MIN_POOL_SIZE = Number(process.env.DB_MIN_POOL_SIZE || 2);

// Hard ceilings so no endpoint can accidentally return an unbounded dataset
const DEFAULT_PAGE_SIZE = 20;
const MAX_PAGE_SIZE = 100;
const MAX_EXPORT_ROWS = 5000;
const MAX_PREDICTOR_RESULTS = 60;


const PREDICTOR_ONE_TIME_FEE = 99; // set your price
// Dev/demo only - lets the KCET/PGCET predictors (and, separately, the
// Career Assessment page) bypass the payment/subscription check entirely.
// Gated server-side so a client can never enable this themselves by sending
// a flag - it only works if this env var is explicitly set to 'true' on
// THIS server. Never set this in a production .env file.
const ALLOW_DEV_SKIP_PAYMENT = process.env.ALLOW_DEV_SKIP_PAYMENT === 'true';

// Allowed origins - localhost for dev, mapmycareer360.com (+ www) for production.
// You can also add a raw server IP (e.g. 196.x.x.x) via CLIENT_ORIGINS in .env
const CLIENT_ORIGINS = (process.env.CLIENT_ORIGINS ||
  'http://localhost:3000,https://mapmycareer360.com,https://www.mapmycareer360.com'
).split(',').map((o) => o.trim());

app.use(cors({
  origin: function (origin, callback) {
    if (!origin) return callback(null, true); // allow server-to-server / curl / mobile apps
    if (NODE_ENV !== 'production') return callback(null, true); // relaxed in dev
    if (CLIENT_ORIGINS.includes(origin)) return callback(null, true);
    return callback(new Error('Not allowed by CORS: ' + origin));
  },
  credentials: true,
}));
app.use(express.json({
  limit: '10mb',
  // keep the raw bytes for webhook signature verification (RazorpayX payout webhooks)
  verify: (req, res, buf) => { if (req.originalUrl.startsWith('/api/webhooks/')) req.rawBody = buf; },
}));
app.use(express.urlencoded({ extended: true }));

app.use((req, res, next) => {
  if (req.path.startsWith('/api')) console.log(`[REQ] ${req.method} ${req.originalUrl}`);
  next();
});

/* ============================================================================
 *  UPLOADS (slider/banner images, college images, profile photos)
 * ==========================================================================*/
const uploadsDir = path.join(__dirname, 'uploads');
if (!fs.existsSync(uploadsDir)) fs.mkdirSync(uploadsDir, { recursive: true });
app.use('/uploads', express.static(uploadsDir));

const storage = multer.diskStorage({
  destination: (req, file, cb) => cb(null, uploadsDir),
  filename: (req, file, cb) => {
    const unique = Date.now() + '-' + Math.round(Math.random() * 1e9);
    cb(null, unique + path.extname(file.originalname));
  },
});
const upload = multer({ storage, limits: { fileSize: 5 * 1024 * 1024 } });

/* ---- KYC documents: stored privately, never under /uploads ---- */
const kycDir = path.join(__dirname, 'private-uploads', 'kyc');
if (!fs.existsSync(kycDir)) fs.mkdirSync(kycDir, { recursive: true });

const KYC_DOC_TYPES = ['passbook', 'panCard', 'aadhaarCard'];
const KYC_DOC_LABELS = { passbook: 'bank passbook', panCard: 'PAN card', aadhaarCard: 'Aadhaar card' };
const KYC_MIME_EXT = { 'image/jpeg': '.jpg', 'image/png': '.png', 'image/webp': '.webp', 'application/pdf': '.pdf' };

const kycUpload = multer({
  storage: multer.diskStorage({
    destination: (req, file, cb) => cb(null, kycDir),
    filename: (req, file, cb) => {
      // extension comes from the checked mime type, not from the user's file name
      cb(null, `${req.user.id}-${file.fieldname}-${Date.now()}${KYC_MIME_EXT[file.mimetype]}`);
    },
  }),
  limits: { fileSize: 5 * 1024 * 1024, files: 3 },
  fileFilter: (req, file, cb) => {
    if (KYC_MIME_EXT[file.mimetype]) return cb(null, true);
    cb(new Error('Only JPG, PNG, WEBP or PDF files are allowed'));
  },
}).fields(KYC_DOC_TYPES.map((name) => ({ name, maxCount: 1 })));

function runKycUpload(req, res, next) {
  kycUpload(req, res, (err) => {
    if (!err) return next();
    const message = err.code === 'LIMIT_FILE_SIZE' ? 'Each file must be 5 MB or smaller' : err.message;
    res.status(400).json({ success: false, message });
  });
}


const Razorpay = require('razorpay');
const crypto = require('crypto');

const razorpay = new Razorpay({
  key_id: process.env.RAZORPAY_KEY_ID,
  key_secret: process.env.RAZORPAY_KEY_SECRET,
});

/* ============================================================================
 *  DATABASE CONNECTION
 * ==========================================================================*/
mongoose
  .connect(MONGO_URI, {
    maxPoolSize: DB_MAX_POOL_SIZE, // reused across all requests - NOT one connection per request
    minPoolSize: DB_MIN_POOL_SIZE,
    serverSelectionTimeoutMS: 8000,
  })
  .then(() => console.log(`[MongoDB] connected ->  (pool ${DB_MIN_POOL_SIZE}-${DB_MAX_POOL_SIZE})`))
  .catch((err) => console.error('[MongoDB] connection error:', err.message));

mongoose.set('strictQuery', true);

/* ============================================================================
 *  SCHEMAS / MODELS  (all inline - no separate models/ folder)
 * ==========================================================================*/
const { Schema, model, Types } = mongoose;

// ---- Student ----
const studentSchema = new Schema({
  fullName: { type: String, required: true },
  email: { type: String, required: true, unique: true, lowercase: true, trim: true },
  phone: { type: String, required: true },
  password: { type: String, required: true },
  profilePhoto: { type: String, default: '' },
  gender: { type: String, default: '' },
  dob: { type: Date },
  address: { type: String, default: '' },
  referralCode: { type: String, unique: true }, // this student's own shareable code
  referredBy: { type: String, default: '' },    // referral code that brought this student in
  // Bank/UPI details needed to actually pay out referral earnings. Status
  // moves not_submitted -> pending (on submit) -> verified/rejected (admin).
  kyc: {
    accountHolderName: { type: String, default: '' },
    bankName: { type: String, default: '' },
    accountNumber: { type: String, default: '' },
    ifsc: { type: String, default: '' },
    panNumber: { type: String, default: '' },
    upiId: { type: String, default: '' },
    status: { type: String, enum: ['not_submitted', 'pending', 'verified', 'rejected'], default: 'not_submitted' },
    submittedAt: { type: Date },
    verifiedAt: { type: Date },
    rejectionReason: { type: String, default: '' },
        // Private file names (stored in /private-uploads/kyc, never served publicly)
    documents: {
      passbook: { type: String, default: '' },
      panCard: { type: String, default: '' },
      aadhaarCard: { type: String, default: '' },
    },
    reviewedBy: { type: Schema.Types.ObjectId, ref: 'Admin' },
  },
  resetToken: { type: String },
  resetTokenExpiry: { type: Date },
  resetCodeHash: { type: String },               // HMAC of the code, never the code itself
  resetCodeExpiry: { type: Date },
  resetCodeAttempts: { type: Number, default: 0 },
  resetCodeSentAt: { type: Date },
 
  isActive: { type: Boolean, default: true },

  // Admission details - written by admin only (Referral Levels & Payouts page)
  admission: {
    status: { type: String, enum: ['none', 'admitted'], default: 'none' },
    college: { type: String, default: '' },
    course: { type: String, default: '' },
    admittedAt: { type: Date },
    commissionAmount: { type: Number, default: 0 },
    note: { type: String, default: '' },
    markedBy: { type: Schema.Types.ObjectId, ref: 'Admin' },
  },
  // Cached RazorpayX contact / fund-account ids (so payouts don't recreate them)
  // Referral Terms & Conditions agreement - must be accepted before the student can refer / earn
  referralAgreement: {
    accepted: { type: Boolean, default: false },
    privacyConsent: { type: Boolean, default: false },
    version: { type: String, default: '' },
    acceptedAt: { type: Date },
    ip: { type: String, default: '' },
    emailedAt: { type: Date },
  },
  rzpx: {
    contactId: { type: String, default: '' },
    fundAccounts: { type: Schema.Types.Mixed, default: {} },
  },
}, { timestamps: true });

// Indexes: email/referralCode already unique-indexed via schema; add createdAt for
// admin listing sort and referredBy for referral lookups.
studentSchema.index({ createdAt: -1 });
studentSchema.index({ referredBy: 1 });

const Student = model('Student', studentSchema);

// ---- Admin ----
const adminSchema = new Schema({
  name: { type: String, default: 'Administrator' },
  email: { type: String, required: true, unique: true, lowercase: true },
  password: { type: String, required: true },
  role: { type: String, default: 'admin' }, // admin | superadmin
}, { timestamps: true });

const Admin = model('Admin', adminSchema);

// ---- Subscription Plan (admin configurable) ----
const subscriptionPlanSchema = new Schema({
  name: { type: String, required: true }, // Monthly / Quarterly / Yearly
  durationInDays: { type: Number, required: true },
  price: { type: Number, required: true },
  features: [{ type: String }],
  isActive: { type: Boolean, default: true },
}, { timestamps: true });

const SubscriptionPlan = model('SubscriptionPlan', subscriptionPlanSchema);

// ---- Student Subscription (purchase record) ----
const subscriptionSchema = new Schema({
  student: { type: Schema.Types.ObjectId, ref: 'Student', required: true },
  plan: { type: Schema.Types.ObjectId, ref: 'SubscriptionPlan', required: true },
  startDate: { type: Date, default: Date.now },
  endDate: { type: Date, required: true },
  status: { type: String, enum: ['active', 'expired', 'cancelled'], default: 'active' },
  amountPaid: { type: Number, required: true },
  paymentId: { type: Schema.Types.ObjectId, ref: 'Payment' },
}, { timestamps: true });

// Compound index supports "find this student's active subscription" lookups used
// on nearly every authenticated page (assessment access, dashboard, predictors gate).
subscriptionSchema.index({ student: 1, status: 1, endDate: -1 });
subscriptionSchema.index({ createdAt: -1 });

const Subscription = model('Subscription', subscriptionSchema);

// ---- Predictor Lead (captures every KCET/PGCET enquiry, paid or not) ----
const predictorLeadSchema = new Schema({
  name: { type: String, required: true },
  phone: { type: String, required: true },
  email: { type: String, default: '' },
  examType: { type: String, enum: ['kcet', 'pgcet'], required: true },
  rank: { type: Number, required: true },
  category: { type: String, required: true },
  course: { type: String, default: '' },
  student: { type: Schema.Types.ObjectId, ref: 'Student' }, // set if logged in
  accessType: { type: String, enum: ['subscription', 'one-time', 'dev-skip'], required: true },
  paymentId: { type: Schema.Types.ObjectId, ref: 'Payment' }, // for one-time
  resultsShown: { type: Number, default: 0 }, // how many colleges were returned
}, { timestamps: true });

predictorLeadSchema.index({ examType: 1, createdAt: -1 });
predictorLeadSchema.index({ phone: 1 });

const PredictorLead = model('PredictorLead', predictorLeadSchema);

// ---- Blog posts (admin-managed) ----
const blogPostSchema = new Schema({
  title: { type: String, required: true, trim: true },
  slug: { type: String, required: true, unique: true, lowercase: true, trim: true },
  excerpt: { type: String, default: '', maxlength: 400 },
  // Plain text. Blank line = new paragraph. A line like ![alt](/uploads/x.jpg) = inline image.
  content: { type: String, default: '' },
  coverImage: { type: String, default: '' },
  category: { type: String, default: '' },
  author: { type: String, default: 'MapMyCareer360 Team' },
  isPublished: { type: Boolean, default: true },
  publishedAt: { type: Date, default: Date.now },
}, { timestamps: true });
blogPostSchema.index({ isPublished: 1, publishedAt: -1 });

const BlogPost = model('BlogPost', blogPostSchema);

function slugify(text) {
  return String(text || '').toLowerCase().trim()
    .replace(/[^a-z0-9]+/g, '-').replace(/^-+|-+$/g, '').slice(0, 80) || 'post';
}
async function uniqueBlogSlug(base, excludeId) {
  let slug = slugify(base), n = 1;
  while (await BlogPost.exists({ slug, ...(excludeId ? { _id: { $ne: excludeId } } : {}) })) {
    n += 1; slug = `${slugify(base)}-${n}`;
  }
  return slug;
}

// images only, 5 MB
const blogUpload = multer({
  storage,
  limits: { fileSize: 5 * 1024 * 1024 },
  fileFilter: (req, file, cb) =>
    /^image\/(jpeg|png|webp|gif)$/.test(file.mimetype) ? cb(null, true) : cb(new Error('Only JPG, PNG, WEBP or GIF images are allowed')),
});


// ---- Career Assessment (questions bank + attempts) ----
// Each option now carries small per-career-field weights instead of a single
// correct answer, e.g. { label: 'Solving math puzzles', weights: { 'Engineering & Technology': 3 } }.
// This mirrors exactly what the multi-section Career Assessment frontend expects,
// so admin-authored questions can replace its local sample banks with no extra mapping.
const assessmentQuestionSchema = new Schema({
  question: { type: String, required: true },
  options: [{
    label: { type: String, required: true },
    weights: { type: Schema.Types.Mixed, default: {} }, // { 'Engineering & Technology': 3, ... }
  }],
  category: { type: String, enum: ['interest', 'aptitude', 'personality', 'adaptive'], default: 'interest' },
  // Only set for category:'adaptive' - which leading career field this question is meant to sharpen.
  adaptiveForField: { type: String, default: '' },
  isActive: { type: Boolean, default: true },
}, { timestamps: true });

assessmentQuestionSchema.index({ category: 1, isActive: 1 });

const AssessmentQuestion = model('AssessmentQuestion', assessmentQuestionSchema);

// ---- Career Database (admin-managed "career field" records) ----
// Mirrors CAREER_DB in the frontend's CareerAssessment.jsx. Once populated,
// point the frontend at GET /api/career-fields instead of its local fallback -
// this is the data source behind the "admin assessment builder" / "career
// database" advanced-plan features.
const careerFieldSchema = new Schema({
  // { [levelKey]: [{ title, detail }] } - first item in each list = best path
  pathways: { type: Schema.Types.Mixed, default: {} },
  name: { type: String, required: true, unique: true }, // e.g. 'Engineering & Technology'
  stream: { type: String, default: '' },
  careers: [{
    name: { type: String, required: true },
    blurb: { type: String, default: '' },
  }],
  courses: [{ type: String }],
  roadmap: [{
    stage: { type: String, required: true },
    detail: { type: String, default: '' },
  }],
  workStyle: { type: String, default: '' },
  growth: { type: String, default: '' },
    // { [levelKey]: [{ title, detail }] } - first item in each list = "best path"
  pathways: { type: Schema.Types.Mixed, default: {} },
  isActive: { type: Boolean, default: true },
}, { timestamps: true });

const CareerField = model('CareerField', careerFieldSchema);

// ---- Career Values (used in the "Career Values" assessment step) ----
const careerValueSchema = new Schema({
  key: { type: String, required: true, unique: true }, // e.g. 'creativity'
  label: { type: String, required: true },              // e.g. 'Creativity & Expression'
  nudge: { type: Schema.Types.Mixed, default: {} },      // { 'Design & Creative Media': 2, ... }
  isActive: { type: Boolean, default: true },
}, { timestamps: true });

const CareerValue = model('CareerValue', careerValueSchema);

const assessmentResultSchema = new Schema({
  student: { type: Schema.Types.ObjectId, ref: 'Student', required: true },

  // Legacy fields - kept so assessment records taken before the multi-section
  // rewrite still read back correctly. New submissions leave these empty and
  // populate the fields below instead.
  answers: [{ questionId: Schema.Types.ObjectId, selectedOptionIndex: Number }],
  scoreSummary: { type: Schema.Types.Mixed, default: {} }, // e.g. { Science: 80, Commerce: 40, Arts: 60 }

  // Multi-section assessment fields (current frontend)
  studentInfo: { type: Schema.Types.Mixed, default: {} },     // { fullName, className, schoolName, city }
  academicProfile: { type: Schema.Types.Mixed, default: {} }, // { board, currentStream, favoriteSubject, marksBand }
  educationLevel: { type: String, default: '' },
  careerValues: [{ type: String }],                            // selected value keys, e.g. ['creativity','learning']
  scores: { type: Schema.Types.Mixed, default: {} },           // { 'Engineering & Technology': 8, ... }
  result: { type: Schema.Types.Mixed, default: {} },           // { archetype, topField, secondField, top10Careers, top3Careers, stream, courses, roadmap, strengths, growthAreas }
  educationLevel: { type: String, default: '' },
  recommendedStreams: [{ type: String }],
  isFreeViaSubscription: { type: Boolean, default: false },
  paymentId: { type: Schema.Types.ObjectId, ref: 'Payment' },
  attemptedAt: { type: Date, default: Date.now },
}, { timestamps: true });

assessmentResultSchema.index({ student: 1, createdAt: -1 });

const AssessmentResult = model('AssessmentResult', assessmentResultSchema);

// ---- Promo Codes ----
const promoCodeSchema = new Schema({
  code: { type: String, required: true, unique: true, uppercase: true, trim: true },
  description: { type: String, default: '' },
  discountType: { type: String, enum: ['percent', 'flat'], required: true },
  discountValue: { type: Number, required: true, min: 0 },
  maxDiscount: { type: Number, default: 0 },           // cap for percent codes, 0 = no cap
  applicablePlans: [{ type: Schema.Types.ObjectId, ref: 'SubscriptionPlan' }], // empty = all plans
  usageLimit: { type: Number, default: 0 },            // total redemptions, 0 = unlimited
  usedCount: { type: Number, default: 0 },
  perStudentLimit: { type: Number, default: 1 },       // 0 = unlimited per student
  validFrom: { type: Date },
  validUntil: { type: Date },
  isActive: { type: Boolean, default: true },
}, { timestamps: true });

const PromoCode = model('PromoCode', promoCodeSchema);

const promoRedemptionSchema = new Schema({
  promo: { type: Schema.Types.ObjectId, ref: 'PromoCode', required: true },
  student: { type: Schema.Types.ObjectId, ref: 'Student', required: true },
  payment: { type: Schema.Types.ObjectId, ref: 'Payment' },
}, { timestamps: true });
promoRedemptionSchema.index({ promo: 1, student: 1 });

const PromoRedemption = model('PromoRedemption', promoRedemptionSchema);




// ---- Payments ----
const paymentSchema = new Schema({
  student: { type: Schema.Types.ObjectId, ref: 'Student', required: true },

    plan: { type: Schema.Types.ObjectId, ref: 'SubscriptionPlan' },
  promo: { type: Schema.Types.ObjectId, ref: 'PromoCode' },
  promoCode: { type: String, default: '' },
  originalAmount: { type: Number },
  discountAmount: { type: Number, default: 0 },
  // find this in paymentSchema and update it:
purpose: { type: String, enum: ['assessment', 'subscription', 'predictor', 'other'], required: true },
  amount: { type: Number, required: true },
  gateway: { type: String, enum: ['razorpay', 'phonepe', 'stripe'], default: 'razorpay' },
  gatewayOrderId: { type: String },
  gatewayPaymentId: { type: String },
  status: { type: String, enum: ['created', 'success', 'failed'], default: 'created' },
  invoiceNumber: { type: String, unique: true, sparse: true },
}, { timestamps: true });

paymentSchema.index({ student: 1, createdAt: -1 });
paymentSchema.index({ status: 1 });

const Payment = model('Payment', paymentSchema);

// ---- Referral system (Career Assessment / Subscription referrals) ----
const referralSchema = new Schema({
  referringStudent: { type: Schema.Types.ObjectId, ref: 'Student', required: true },
  referralCode: { type: String, required: true },
  referredName: { type: String },
  referredEmail: { type: String },
  referredStudent: { type: Schema.Types.ObjectId, ref: 'Student' },
  type: { type: String, enum: ['assessment', 'subscription'], required: true },
  status: { type: String, enum: ['pending', 'converted'], default: 'pending' },
}, { timestamps: true });

referralSchema.index({ referringStudent: 1, createdAt: -1 });
referralSchema.index({ referralCode: 1 });
referralSchema.index({ status: 1 });

const Referral = model('Referral', referralSchema);

// ---- College Admission Referral (separate & can hide college details) ----
const collegeReferralSchema = new Schema({
  referralLinkCode: { type: String, required: true, unique: true },
  createdByAdmin: { type: Boolean, default: true },
  ownerName: { type: String }, // e.g. referring counselor / agent
  ownerContact: { type: String },
  college: { type: Schema.Types.ObjectId, ref: 'College' },
  hideCollegeFromReferredView: { type: Boolean, default: true }, // "college reference can remain hidden"
  enquiries: [{
    name: String,
    phone: String,
    email: String,
    message: String,
    createdAt: { type: Date, default: Date.now },
  }],
  status: { type: String, enum: ['open', 'closed'], default: 'open' },
}, { timestamps: true });

collegeReferralSchema.index({ status: 1, createdAt: -1 });

const CollegeReferral = model('CollegeReferral', collegeReferralSchema);

// ---- Colleges & Courses ----
// Single unified College model - powers the one college hub page (browse,
// filter, compare) plus the college detail page and the admin "Manage
// Colleges" screen. Every field the hub/compare UI shows lives here so the
// frontend never has to stitch data from more than one place.
const collegeSchema = new Schema({
  name: { type: String, required: true },
  code: { type: String },
  location: { type: String },          // city, e.g. "Bangalore"
  state: { type: String, default: '' },
  type: { type: String, enum: ['Government', 'Government-Aided', 'Private', 'Deemed', 'Autonomous'], default: 'Private' },
  establishedYear: { type: Number },
  affiliatedUniversity: { type: String, default: '' },

  logo: { type: String, default: '' },     // square logo shown on cards
  image: { type: String, default: '' },    // banner / cover photo
  gallery: [{ type: String }],             // extra campus photos

  about: { type: String, default: '' },
  description: { type: String, default: '' }, // short one-liner used on cards

  rating: { type: Number, default: 0, min: 0, max: 5 },
  ranking: { type: Number },

  // Accreditation, e.g. ["NAAC A+", "NBA", "AICTE Approved", "UGC Approved"]
  accreditations: [{ type: String }],
  // Specializations / streams offered, e.g. ["Marketing", "Finance", "HR", "Operations", "Analytics"]
  specializations: [{ type: String }],
    // Programs ticked in admin, e.g. ["B.E.", "MBA", "PGDM"]
  programs: [{ type: String }],
  // collegeSchema.index({ programs: 1 });

    // Bangalore zone for the "Area" filter
  area: { type: String, enum: ['', 'North', 'South', 'East', 'West', 'Central'], default: '' },
  // Study modes offered - powers the Full Time / Part Time / Online filter
  courseTypes: [{ type: String, enum: ['Full Time', 'Part Time', 'Online'] }],

  coursesOffered: [{ type: Schema.Types.ObjectId, ref: 'Course' }],

  fees: {
    tuitionAnnual: { type: Number, default: 0 },   // per-year tuition
    totalCourse: { type: Number, default: 0 },      // full course fee
    applicationFee: { type: Number, default: 0 },
    annual: { type: Number, default: 0 },           // kept for backward compatibility with older data
  },

  placements: {
    highestPackage: { type: Number, default: 0 },   // in ₹ Lakhs Per Annum (LPA)
    averagePackage: { type: Number, default: 0 },   // in LPA
    placementPercentage: { type: Number, default: 0 },
    topRecruiters: [{ type: String }],
  },

  hostel: {
    available: { type: Boolean, default: false },
    twoShare: { available: { type: Boolean, default: false }, feesPerYear: { type: Number, default: 0 } },
    threeShare: { available: { type: Boolean, default: false }, feesPerYear: { type: Number, default: 0 } },
    fourShare: { available: { type: Boolean, default: false }, feesPerYear: { type: Number, default: 0 } },
  },

  facilities: [{ type: String }],   // amenities: Library, Labs, Sports Complex, Wi-Fi...

  contact: {
    phone: { type: String, default: '' },
    email: { type: String, default: '' },
    website: { type: String, default: '' },
  },
  brochureUrl: { type: String, default: '' },

  featured: { type: Boolean, default: false },
}, { timestamps: true });

collegeSchema.index({ name: 1 });
collegeSchema.index({ type: 1 });
collegeSchema.index({ location: 1 });
collegeSchema.index({ specializations: 1 });
collegeSchema.index({ programs: 1 }); 
collegeSchema.index({ featured: 1, ranking: 1 });

const College = model('College', collegeSchema);

const courseSchema = new Schema({
  name: { type: String, required: true }, // e.g. Computer Science Engineering
  level: { type: String, enum: ['UG', 'PG', 'Diploma'], default: 'UG' },
  durationYears: { type: Number, default: 4 },
}, { timestamps: true });

const Course = model('Course', courseSchema);

// ---- KCET / PGCET Cutoff data (uploaded by admin, used by predictors) ----
const kcetCutoffSchema = new Schema({
  year: { type: Number, required: true },
  college: { type: Schema.Types.ObjectId, ref: 'College', required: true },
  course: { type: Schema.Types.ObjectId, ref: 'Course', required: true },
  category: { type: String, required: true }, // GM, 2A, 2B, 3A, 3B, SC, ST, 1G, ...
  round: { type: String, default: 'Round 1' },
  cutoffRank: { type: Number, required: true },
  is371J: { type: Boolean, default: false }, // 371J / Hyderabad-Karnataka reservation
}, { timestamps: true });

// This compound index mirrors the exact filter+sort used by /api/predictors/kcet
// (category + cutoffRank range, sorted by cutoffRank) so predictor queries stay
// index-covered even once cutoff data grows into the hundreds of thousands of rows.
kcetCutoffSchema.index({ category: 1, cutoffRank: 1 });
kcetCutoffSchema.index({ year: 1, category: 1, cutoffRank: 1 });
kcetCutoffSchema.index({ college: 1 });
kcetCutoffSchema.index({ course: 1 });

const KcetCutoff = model('KcetCutoff', kcetCutoffSchema);

const pgcetCutoffSchema = new Schema({
  year: { type: Number, required: true },
  college: { type: Schema.Types.ObjectId, ref: 'College', required: true },
  course: { type: Schema.Types.ObjectId, ref: 'Course', required: true },
  category: { type: String, required: true },
  collegeType: { type: String, enum: ['Government', 'Private', 'Autonomous'], default: 'Private' },
  cutoffRank: { type: Number, required: true },
}, { timestamps: true });

pgcetCutoffSchema.index({ category: 1, cutoffRank: 1 });
pgcetCutoffSchema.index({ year: 1, category: 1, cutoffRank: 1 });
pgcetCutoffSchema.index({ college: 1 });
pgcetCutoffSchema.index({ course: 1 });

const PgcetCutoff = model('PgcetCutoff', pgcetCutoffSchema);

// ---- Home page slider / banners ----
// ---- Home page slider / banners ----
const sliderSchema = new Schema({
  title: { type: String, default: '' },
  subtitle: { type: String, default: '' },
  image: { type: String, required: true },
  ctaText: { type: String, default: 'Take Free Career Assessment' },
  ctaLink: { type: String, default: '/career-assessment' },
  imageOnly: { type: Boolean, default: false }, // NEW: image-only slide, no text/link overlay
  order: { type: Number, default: 0 },
  isActive: { type: Boolean, default: true },
}, { timestamps: true });

const Slider = model('Slider', sliderSchema);

// ---- Website pages / general content (About, Services, Contact, etc.) ----
const pageContentSchema = new Schema({
  slug: { type: String, required: true, unique: true }, // e.g. 'home', 'about-us', 'services'
  title: { type: String, default: '' },
  content: { type: Schema.Types.Mixed, default: {} }, // flexible JSON block editable from admin
}, { timestamps: true });

const PageContent = model('PageContent', pageContentSchema);

// ---- Contact messages ----
const contactMessageSchema = new Schema({
  name: String,
  email: String,
  phone: String,
  message: String,
  status: { type: String, enum: ['new', 'read', 'resolved'], default: 'new' },
}, { timestamps: true });

contactMessageSchema.index({ status: 1, createdAt: -1 });

const ContactMessage = model('ContactMessage', contactMessageSchema);

// ---- College Interest Enquiry (lead capture before viewing/comparing colleges) ----
const collegeInterestSchema = new Schema({
  name: { type: String, required: true },
  phone: { type: String, required: true },
  email: { type: String, default: '' },
  student: { type: Schema.Types.ObjectId, ref: 'Student' }, // set automatically if logged in
  colleges: [{ type: Schema.Types.ObjectId, ref: 'College' }], // which college(s) they were interested in
  context: { type: String, enum: ['compare', 'view'], default: 'compare' },
  status: { type: String, enum: ['new', 'contacted', 'closed'], default: 'new' },
}, { timestamps: true });

collegeInterestSchema.index({ createdAt: -1 });
collegeInterestSchema.index({ status: 1 });

const CollegeInterest = model('CollegeInterest', collegeInterestSchema);


const reviewSchema = new Schema({
  fullName: { type: String, required: true, trim: true },
  // "Ananya Rao" -> "Ananya R." — computed once on create so the public
  // endpoint never has to hand out a full name.
  displayName: { type: String, default: '' },
  email: { type: String, default: '', lowercase: true, trim: true },
  phone: { type: String, default: '' },
 
  // Free-text context line under the name, e.g. "Engineering · Bangalore"
  course: { type: String, default: '' },
  city: { type: String, default: '' },
 
  // Which product they're talking about — drives the little tag on the card
  source: { type: String, enum: ['KCET', 'PGCET', 'Assessment', 'Counselling', 'Colleges', 'Other'], default: 'Other' },
 
  rating: { type: Number, required: true, min: 1, max: 5 },
  review: { type: String, required: true, trim: true, maxlength: 1000 },
 
  student: { type: Schema.Types.ObjectId, ref: 'Student' }, // set if logged in
 
  // Explicit, recorded permission to publish. Required — no consent, no insert.
  consentToPublish: { type: Boolean, required: true },
  consentAt: { type: Date },
 
  status: { type: String, enum: ['pending', 'approved', 'rejected'], default: 'pending' },
  featured: { type: Boolean, default: false }, // the big pull-quote at the top
  order: { type: Number, default: 0 },
  adminNote: { type: String, default: '' },
  approvedAt: { type: Date },
}, { timestamps: true });
 
reviewSchema.index({ status: 1, featured: -1, order: 1, createdAt: -1 });
reviewSchema.index({ createdAt: -1 });
 
function toDisplayName(fullName) {
  const parts = String(fullName || '').trim().split(/\s+/).filter(Boolean);
  if (!parts.length) return 'Student';
  if (parts.length === 1) return parts[0];
  return `${parts[0]} ${parts[parts.length - 1][0].toUpperCase()}.`;
}
 
const Review = model('Review', reviewSchema);

/* ============================================================================
 *  MULTI-LEVEL REFERRAL NETWORK  (levels, cashback wallet, admission
 *  commission, trip milestones, Razorpay payouts)
 * ----------------------------------------------------------------------------
 *  LEVEL RULES
 *   - A student who joined WITHOUT a referral code is Level 0 (the root).
 *   - Whoever they refer is Level 1, whoever Level 1 refers is Level 2, etc.
 *   - When a referred student SUBSCRIBES, the DIRECT referrer earns the
 *     direct cashback (default Rs 1000).
 *   - When a LEVEL 2 student subscribes, the Level 0 root also earns an
 *     override (default 20% of the direct cashback). From Level 3 onwards
 *     only the direct referrer earns - there is no override for Level 0.
 *   - Admission commission is added by admin once a candidate is admitted.
 *  All numbers are editable by admin (ReferralSettings) - nothing is hard-coded.
 * ==========================================================================*/

const referralSettingsSchema = new Schema({
  key: { type: String, default: 'default', unique: true },
  directAmount: { type: Number, default: 1000 },     // cashback to the direct referrer per subscribed candidate
  overridePercent: { type: Number, default: 20 },    // % of directAmount to the Level 0 root...
  overrideLevel: { type: Number, default: 2 },       // ...only when the subscriber is at this level
  admissionCommission: { type: Number, default: 0 }, // default commission pre-filled in the admission form
  resortTarget: { type: Number, default: 10 },       // subscribed direct referrals -> resort trip
  internationalTarget: { type: Number, default: 25 },// subscribed direct referrals -> international trip
  minPayout: { type: Number, default: 1 },
  videoUrl: { type: String, default: '' },           // client's referral explainer video (YouTube / Vimeo / .mp4)
  videoTitle: { type: String, default: 'How Refer & Earn works' },
  videoDescription: { type: String, default: '' },
}, { timestamps: true });
const ReferralSettings = model('ReferralSettings', referralSettingsSchema);

async function getReferralSettings() {
  return ReferralSettings.findOneAndUpdate(
    { key: 'default' },
    { $setOnInsert: { key: 'default' } },
    { new: true, upsert: true, setDefaultsOnInsert: true }
  ).lean();
}

/* ---- Individual (pay-per-tool) prices, editable from Admin > Subscriptions ---- */
const toolPriceSchema = new Schema({
  key: { type: String, default: 'default', unique: true },
  assessment: { type: Number, default: 199, min: 1 },
  kcet: { type: Number, default: 99, min: 1 },
  pgcet: { type: Number, default: 99, min: 1 },
}, { timestamps: true });
const ToolPrice = model('ToolPrice', toolPriceSchema);

async function getToolPrices() {
  const doc = await ToolPrice.findOneAndUpdate(
    { key: 'default' },
    { $setOnInsert: { key: 'default' } },
    { new: true, upsert: true, setDefaultsOnInsert: true }
  ).lean();
  return { assessment: doc.assessment, kcet: doc.kcet, pgcet: doc.pgcet };
}

const referralEarningSchema = new Schema({
  beneficiary: { type: Schema.Types.ObjectId, ref: 'Student', required: true },
  sourceStudent: { type: Schema.Types.ObjectId, ref: 'Student', required: true }, // the candidate who triggered it
  kind: { type: String, enum: ['subscription', 'subscription_override', 'admission'], required: true },
  level: { type: Number, default: 1 },          // level of the sourceStudent in the tree
  amount: { type: Number, required: true },
  status: { type: String, enum: ['approved', 'processing', 'paid', 'cancelled'], default: 'approved' },
  payout: { type: Schema.Types.ObjectId, ref: 'ReferralPayout' },
  paidAt: { type: Date },
  note: { type: String, default: '' },
}, { timestamps: true });
// one reward of each kind per (beneficiary, candidate) - makes crediting idempotent
referralEarningSchema.index({ beneficiary: 1, sourceStudent: 1, kind: 1 }, { unique: true });
referralEarningSchema.index({ beneficiary: 1, status: 1 });
referralEarningSchema.index({ createdAt: -1 });
const ReferralEarning = model('ReferralEarning', referralEarningSchema);

const referralPayoutSchema = new Schema({
  student: { type: Schema.Types.ObjectId, ref: 'Student', required: true },
  amount: { type: Number, required: true },
  mode: { type: String, enum: ['NEFT', 'IMPS', 'UPI'], required: true },
  status: { type: String, enum: ['processing', 'processed', 'failed', 'reversed', 'cancelled'], default: 'processing' },
  rzpStatus: { type: String, default: '' },
  razorpayPayoutId: { type: String, default: '' },
  razorpayFundAccountId: { type: String, default: '' },
  utr: { type: String, default: '' },
  failureReason: { type: String, default: '' },
  initiatedBy: { type: Schema.Types.ObjectId, ref: 'Admin' },
  earningsCount: { type: Number, default: 0 },
}, { timestamps: true });
referralPayoutSchema.index({ createdAt: -1 });
referralPayoutSchema.index({ student: 1, createdAt: -1 });
referralPayoutSchema.index({ razorpayPayoutId: 1 });
const ReferralPayout = model('ReferralPayout', referralPayoutSchema);

// Walks UP the referral chain. Returns [directReferrer, theirReferrer, ... root].
// chain.length === the student's own level (root = 0). Loop-safe and depth-capped.
async function getReferralChain(student, maxDepth = 30) {
  const chain = [];
  const seen = new Set([String(student._id)]);
  let code = student.referredBy;
  while (code && chain.length < maxDepth) {
    const parent = await Student.findOne({ referralCode: code }).select('_id fullName referredBy referralCode').lean();
    if (!parent || seen.has(String(parent._id))) break;
    seen.add(String(parent._id));
    chain.push(parent);
    code = parent.referredBy;
  }
  return chain;
}

async function addEarning(doc) {
  // Only students who accepted the Referral Terms are eligible to earn
  const eligible = await Student.exists({ _id: doc.beneficiary, 'referralAgreement.accepted': true, 'referralAgreement.version': REFERRAL_TERMS_VERSION });
  if (!eligible) return null;
  try {
    return await ReferralEarning.create(doc);
  } catch (err) {
    if (err && err.code === 11000) return null; // already credited - idempotent
    throw err;
  }
}

// Called when a referred student's subscription becomes active.
async function creditSubscriptionRewards(studentId) {
  const student = await Student.findById(studentId).select('_id referredBy fullName').lean();
  if (!student || !student.referredBy) return;
  const chain = await getReferralChain(student);
  if (!chain.length) return;
  const settings = await getReferralSettings();
  const level = chain.length; // level of the student who just subscribed

  await addEarning({
    beneficiary: chain[0]._id, sourceStudent: student._id, kind: 'subscription',
    level, amount: settings.directAmount,
  });

  // Level 0 root earns the override ONLY when the subscriber is exactly at the override level (default 2).
  if (level === settings.overrideLevel && chain[level - 1]) {
    const amount = Math.round((settings.directAmount * settings.overridePercent) / 100);
    if (amount > 0) {
      await addEarning({
        beneficiary: chain[level - 1]._id, sourceStudent: student._id, kind: 'subscription_override',
        level, amount,
      });
    }
  }
}

// Called by admin when a candidate's admission is confirmed.
async function creditAdmissionCommission(student, amount, adminId) {
  if (!student.referredBy || !(amount > 0)) return null;
  const chain = await getReferralChain(student);
  if (!chain.length) return null;
  return addEarning({
    beneficiary: chain[0]._id, sourceStudent: student._id, kind: 'admission',
    level: chain.length, amount, note: 'Admission commission',
  });
}

/* ---------------- RazorpayX payouts (NEFT / IMPS / UPI) ---------------- */
// Uses the same key id/secret as checkout. Needs RAZORPAYX_ACCOUNT_NUMBER (your RazorpayX current account number).
async function rzpRequest(method, urlPath, body, extraHeaders = {}) {
  const auth = Buffer.from(`${process.env.RAZORPAY_KEY_ID}:${process.env.RAZORPAY_KEY_SECRET}`).toString('base64');
  const r = await fetch('https://api.razorpay.com/v1' + urlPath, {
    method,
    headers: { Authorization: `Basic ${auth}`, 'Content-Type': 'application/json', ...extraHeaders },
    body: body ? JSON.stringify(body) : undefined,
  });
  const data = await r.json().catch(() => ({}));
  if (!r.ok) {
    const e = new Error(data?.error?.description || `Razorpay error ${r.status}`);
    e.status = r.status; e.data = data;
    throw e;
  }
  return data;
}

async function ensureFundAccount(student, mode) {
  const k = student.kyc || {};
  const isUpi = mode === 'UPI';
  const fingerprint = crypto.createHash('sha256')
    .update(isUpi ? `upi:${k.upiId}` : `bank:${k.accountNumber}:${k.ifsc}:${k.accountHolderName}`)
    .digest('hex').slice(0, 24);

  let contactId = student.rzpx?.contactId;
  if (!contactId) {
    const contact = await rzpRequest('POST', '/contacts', {
      name: k.accountHolderName || student.fullName,
      email: student.email, contact: student.phone,
      type: 'customer', reference_id: String(student._id),
    });
    contactId = contact.id;
    await Student.updateOne({ _id: student._id }, { $set: { 'rzpx.contactId': contactId } });
  }

  const existing = student.rzpx?.fundAccounts?.[fingerprint];
  if (existing) return existing;

  const fa = await rzpRequest('POST', '/fund_accounts', isUpi
    ? { contact_id: contactId, account_type: 'vpa', vpa: { address: k.upiId } }
    : { contact_id: contactId, account_type: 'bank_account',
        bank_account: { name: k.accountHolderName, ifsc: k.ifsc, account_number: k.accountNumber } });
  await Student.updateOne({ _id: student._id }, { $set: { [`rzpx.fundAccounts.${fingerprint}`]: fa.id } });
  return fa.id;
}

// Applies a Razorpay payout entity ({id,status,utr,failure_reason}) to our records. Idempotent.
async function applyPayoutStatus(payout, entity) {
  const rzp = String(entity.status || '').toLowerCase();
  payout.rzpStatus = rzp;
  if (entity.utr) payout.utr = entity.utr;

  if (rzp === 'processed') {
    if (payout.status !== 'processed') {
      payout.status = 'processed';
      await ReferralEarning.updateMany({ payout: payout._id, status: 'processing' }, { status: 'paid', paidAt: new Date() });
    }
  } else if (['failed', 'reversed', 'rejected', 'cancelled'].includes(rzp)) {
    if (!['failed', 'reversed', 'cancelled'].includes(payout.status)) {
      payout.status = rzp === 'reversed' ? 'reversed' : rzp === 'cancelled' ? 'cancelled' : 'failed';
      payout.failureReason = entity.failure_reason || entity.status_details?.description || rzp;
      // money did not leave - put the earnings back in the wallet
      await ReferralEarning.updateMany({ payout: payout._id, status: { $in: ['processing', 'paid'] } },
        { $set: { status: 'approved' }, $unset: { payout: 1, paidAt: 1 } });
    }
  } else {
    payout.status = 'processing'; // queued / pending / processing
  }
  await payout.save();
  return payout;
}

function maskAccount(n) {
  const s = String(n || '');
  return s ? 'XXXXXX' + s.slice(-4) : '';
}
function escapeRegex(s) { return String(s).replace(/[.*+?^${}()|[\]\\]/g, '\\$&'); }
function shortName(name) { return toDisplayName(name); }

/* ============================================================================
 *  AUTH HELPERS (kept inline - not a separate middleware file)
 * ==========================================================================*/
function generateToken(payload) {
  return jwt.sign(payload, JWT_SECRET, { expiresIn: JWT_EXPIRES_IN });
}

function authRequired(req, res, next) {
  try {
    const header = req.headers.authorization || '';
    const token = header.startsWith('Bearer ') ? header.slice(7) : null;
    if (!token) return res.status(401).json({ success: false, message: 'No token provided' });
    const decoded = jwt.verify(token, JWT_SECRET);
    req.user = decoded; // { id, role: 'student' | 'admin' }
    next();
  } catch (err) {
    return res.status(401).json({ success: false, message: 'Invalid or expired token' });
  }
}

function adminOnly(req, res, next) {
  authRequired(req, res, () => {
    if (req.user.role !== 'admin') {
      return res.status(403).json({ success: false, message: 'Admin access only' });
    }
    next();
  });
}

function makeReferralCode(name) {
  const base = (name || 'MMC').replace(/[^a-zA-Z]/g, '').toUpperCase().slice(0, 5) || 'MMC';
  return base + Math.floor(1000 + Math.random() * 9000);
}

function makeInvoiceNumber() {
  return 'INV-' + Date.now() + '-' + Math.floor(100 + Math.random() * 900);
}

// Reused by predictors, assessment, and the dashboard - single source of truth
// for "does this student currently have paid access".
async function getActiveSubscription(studentId) {
  return Subscription.findOne({ student: studentId, status: 'active', endDate: { $gte: new Date() } })
    .populate('plan', 'name price durationInDays')
    .lean();
}


/* ---------------- PROMO HELPERS ---------------- */
// Same rounding rule as the frontend: whole rupees, ₹1 floor unless fully free.
function applyDiscount(price, promo) {
  let discount = promo.discountType === 'percent'
    ? (price * promo.discountValue) / 100
    : promo.discountValue;
  if (promo.maxDiscount > 0) discount = Math.min(discount, promo.maxDiscount);
  const raw = Math.max(0, price - discount);
  if (raw === 0) return 0;
  return Math.max(1, Math.round(raw));
}

// Returns { ok, message, promo, finalPrice, discount }
async function checkPromo(rawCode, plan, studentId) {
  const code = String(rawCode || '').trim().toUpperCase();
  if (!code) return { ok: false, message: 'Enter a promo code first.' };

  const promo = await PromoCode.findOne({ code, isActive: true });
  if (!promo) return { ok: false, message: 'Invalid or expired promo code.' };

  const now = new Date();
  if (promo.validFrom && now < promo.validFrom) return { ok: false, message: 'This promo code is not active yet.' };
  if (promo.validUntil && now > promo.validUntil) return { ok: false, message: 'This promo code has expired.' };
  if (promo.usageLimit > 0 && promo.usedCount >= promo.usageLimit) {
    return { ok: false, message: 'This promo code has been fully redeemed.' };
  }
  if (plan && promo.applicablePlans.length && !promo.applicablePlans.some((id) => String(id) === String(plan._id))) {
    return { ok: false, message: 'This promo code is not valid for the selected plan.' };
  }
  if (studentId && promo.perStudentLimit > 0) {
    const used = await PromoRedemption.countDocuments({ promo: promo._id, student: studentId });
    if (used >= promo.perStudentLimit) return { ok: false, message: 'You have already used this promo code.' };
  }

  const finalPrice = plan ? applyDiscount(plan.price, promo) : null;
  return { ok: true, promo, finalPrice, discount: plan ? plan.price - finalPrice : 0 };
}

// Atomic: only increments if the usage limit still has room.
async function redeemPromo(promoId, studentId, paymentId) {
  const r = await PromoCode.updateOne(
    { _id: promoId, $or: [{ usageLimit: 0 }, { $expr: { $lt: ['$usedCount', '$usageLimit'] } }] },
    { $inc: { usedCount: 1 } }
  );
  if (!r.modifiedCount) return false;
  await PromoRedemption.create({ promo: promoId, student: studentId, payment: paymentId });
  return true;
}

async function activateSubscription(payment, plan) {
  const endDate = new Date(Date.now() + plan.durationInDays * 24 * 60 * 60 * 1000);
  const sub = await Subscription.create({
    student: payment.student, plan: plan._id, endDate, amountPaid: payment.amount, paymentId: payment._id,
  });
  await Referral.updateMany(
    { referredStudent: payment.student, type: 'subscription', status: 'pending' },
    { status: 'converted' }
  );
  // Multi-level cashback: only for real (paid) subscriptions, never 100%-off promo ones
  if (payment.amount > 0) {
    try { await creditSubscriptionRewards(payment.student); }
    catch (e) { console.error('[Referral rewards failed]', e.message); }
  }
  return sub;
}




/* ----------------------------------------------------------------------------
 *  PAGINATION HELPER
 *  Every admin "list" endpoint uses this instead of returning the full
 *  collection, so response size stays bounded no matter how much data exists.
 * --------------------------------------------------------------------------*/
function getPagination(req) {
  let page = parseInt(req.query.page, 10);
  let limit = parseInt(req.query.limit, 10);
  if (!Number.isFinite(page) || page < 1) page = 1;
  if (!Number.isFinite(limit) || limit < 1) limit = DEFAULT_PAGE_SIZE;
  if (limit > MAX_PAGE_SIZE) limit = MAX_PAGE_SIZE;
  return { page, limit, skip: (page - 1) * limit };
}

function paginatedResponse(res, { data, total, page, limit, extraKey = 'data' }) {
  return res.json({
    success: true,
    [extraKey]: data,
    pagination: { page, limit, total, totalPages: Math.max(1, Math.ceil(total / limit)) },
  });
}

/* ----------------------------------------------------------------------------
 *  LIGHTWEIGHT INPUT VALIDATION HELPER (no extra dependency)
 *  rules: { fieldName: { required, type, min, max, enum } }
 * --------------------------------------------------------------------------*/
function validateBody(body, rules) {
  const errors = [];
  for (const [field, rule] of Object.entries(rules)) {
    const value = body[field];
    if (rule.required && (value === undefined || value === null || value === '')) {
      errors.push(`${field} is required`);
      continue;
    }
    if (value === undefined || value === null || value === '') continue;
    if (rule.type === 'number' && Number.isNaN(Number(value))) errors.push(`${field} must be a number`);
    if (rule.type === 'email' && !/^\S+@\S+\.\S+$/.test(String(value))) errors.push(`${field} must be a valid email`);
    if (rule.min !== undefined && Number(value) < rule.min) errors.push(`${field} must be >= ${rule.min}`);
    if (rule.enum && !rule.enum.includes(value)) errors.push(`${field} must be one of: ${rule.enum.join(', ')}`);
    if (rule.minLength && String(value).length < rule.minLength) errors.push(`${field} must be at least ${rule.minLength} characters`);
  }
  return errors;
}

function validate(rules) {
  return (req, res, next) => {
    const errors = validateBody(req.body, rules);
    if (errors.length) return res.status(400).json({ success: false, message: 'Validation failed', errors });
    next();
  };
}

/* ----------------------------------------------------------------------------
 *  SIMPLE IN-MEMORY CACHE (per-process)
 *  Good enough for a single-instance deployment. For multi-instance/production
 *  scale, swap this for Redis (same get/set/invalidate call sites).
 *  Used only for public, read-heavy, rarely-changing endpoints (sliders,
 *  colleges, subscription plans, courses, page content).
 * --------------------------------------------------------------------------*/
const cacheStore = new Map();
const CACHE_TTL_MS = Number(process.env.CACHE_TTL_MS || 60 * 1000); // 60s default

function cacheGet(key) {
  const entry = cacheStore.get(key);
  if (!entry) return null;
  if (Date.now() > entry.expiresAt) { cacheStore.delete(key); return null; }
  return entry.value;
}
function cacheSet(key, value, ttl = CACHE_TTL_MS) {
  cacheStore.set(key, { value, expiresAt: Date.now() + ttl });
}
function cacheInvalidate(prefix) {
  for (const key of cacheStore.keys()) {
    if (key.startsWith(prefix)) cacheStore.delete(key);
  }
}
// Wrap a public GET handler with caching in one line: cached('colleges', handler)
function cached(keyPrefix, handler) {
  return async (req, res) => {
    const cacheKey = keyPrefix + ':' + JSON.stringify(req.query);
    const hit = cacheGet(cacheKey);
    if (hit) {
      res.set('X-Cache', 'HIT');
      return res.json(hit);
    }
    res.set('X-Cache', 'MISS');
    const originalJson = res.json.bind(res);
    res.json = (body) => { cacheSet(cacheKey, body); return originalJson(body); };
    return handler(req, res);
  };
}

/* ============================================================================
 *  SEED DEFAULT ADMIN + SUBSCRIPTION PLANS ON STARTUP
 * ==========================================================================*/
/* ----------------------------------------------------------------------------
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

async function seedDefaults() {
  try {
    const adminEmail = (process.env.ADMIN_EMAIL || 'admin@mapmycareer360.com').toLowerCase();
    const existingAdmin = await Admin.findOne({ email: adminEmail });
    if (!existingAdmin) {
      const hashed = await bcrypt.hash(process.env.ADMIN_PASSWORD || 'Admin@12345', 10);
      await Admin.create({ name: 'MapMyCareer360 Admin', email: adminEmail, password: hashed, role: 'superadmin' });
      console.log(`[Seed] Default admin created -> ${adminEmail}`);
    }

    const planCount = await SubscriptionPlan.countDocuments();
    if (planCount === 0) {
      // LAUNCH PRICING: all plans temporarily ₹1 while the site is new -
      // change via Admin Panel → Subscriptions → Plans whenever you're ready.
      await SubscriptionPlan.insertMany([
        { name: 'Monthly', durationInDays: 30, price: 1, features: ['Career Assessment access', 'KCET Predictor', 'PGCET Predictor'] },
        { name: 'Quarterly', durationInDays: 90, price: 1, features: ['Career Assessment access', 'KCET Predictor', 'PGCET Predictor', 'Priority support'] },
        { name: 'Yearly', durationInDays: 365, price: 1, features: ['Career Assessment access', 'KCET Predictor', 'PGCET Predictor', 'Priority support', '1-on-1 counselling session'] },
      ]);
      console.log('[Seed] Default subscription plans created (launch pricing ₹1)');
    }

    const sliderCount = await Slider.countDocuments();
    if (sliderCount === 0) {
      await Slider.insertMany([
        { title: 'Map Your Career With Confidence', subtitle: 'Take our scientific Career Assessment and discover the path that fits you.', image: '/images/banner-1.jpg', ctaText: 'Take Free Career Assessment', ctaLink: '/career-assessment', order: 1 },
        { title: 'From Student to Professional', subtitle: 'We guide you every step of the way.', image: '/images/student-to-professional.png', ctaText: 'Explore Subscription Plans', ctaLink: '/subscription', order: 2 },
      ]);
      console.log('[Seed] Default sliders created');
    }

    // Seed the career database with the same 6 fields the frontend already
    // ships as a local fallback, so /api/career-fields isn't empty on launch.
    // Admins can edit/expand these from the Admin Panel at any time.
    const careerFieldCount = await CareerField.countDocuments();
    if (careerFieldCount === 0) {
      await CareerField.insertMany([
        {
          name: 'Engineering & Technology',
          stream: 'Science (PCM) leading into Engineering or Computer Science',
          careers: [
            { name: 'Software Engineer', blurb: 'Builds the applications and systems people use every day.' },
            { name: 'Mechanical Engineer', blurb: 'Designs and improves machines, vehicles, and manufacturing systems.' },
            { name: 'Electronics Engineer', blurb: 'Works on circuits, devices, and embedded systems.' },
            { name: 'Data Engineer', blurb: 'Builds the pipelines that move and organize large datasets.' },
          ],
          courses: ['B.E./B.Tech (CSE, ECE, Mechanical)', 'BCA', 'Diploma in Engineering'],
          roadmap: [
            { stage: 'Class 11-12', detail: 'Take PCM; start basic coding or electronics as a hobby.' },
            { stage: 'Entrance exam', detail: 'Prepare for KCET / JEE / COMEDK.' },
            { stage: "Bachelor's degree", detail: 'B.E./B.Tech in a chosen specialization.' },
            { stage: 'Internship', detail: 'Get hands-on project or internship experience in the final year.' },
            { stage: 'First role', detail: 'Join as a junior engineer/developer and specialize over 2-3 years.' },
          ],
          workStyle: 'Structured, problem-solving, often project- or team-based.',
          growth: 'Broad and steadily growing, especially in software and electronics.',
        },
        {
          name: 'Medicine & Healthcare',
          stream: 'Science (PCB) leading into Medicine or Allied Health',
          careers: [
            { name: 'Doctor (MBBS)', blurb: 'Diagnoses and treats patients across general or specialized care.' },
            { name: 'Physiotherapist', blurb: 'Helps patients recover movement and manage physical pain.' },
            { name: 'Medical Lab Technologist', blurb: 'Runs diagnostic tests that guide treatment decisions.' },
            { name: 'Nutritionist', blurb: 'Designs diet and wellness plans for individuals or clinics.' },
          ],
          courses: ['MBBS', 'BPT (Physiotherapy)', 'B.Sc. Nursing', 'B.Sc. Medical Lab Technology'],
          roadmap: [
            { stage: 'Class 11-12', detail: 'Take PCB; build strong biology and chemistry fundamentals.' },
            { stage: 'Entrance exam', detail: 'Prepare for NEET or the relevant allied-health entrance test.' },
            { stage: "Bachelor's degree", detail: 'MBBS / BPT / B.Sc. in the chosen specialization.' },
            { stage: 'Clinical training', detail: 'Internship or residency under supervision.' },
            { stage: 'Practice', detail: 'Begin practice, then pursue further specialization if desired.' },
          ],
          workStyle: 'People-focused, high responsibility, often long training periods.',
          growth: 'Consistently in demand, with many specialization paths.',
        },
        {
          name: 'Commerce & Business',
          stream: 'Commerce leading into Business, Finance, or Management',
          careers: [
            { name: 'Chartered Accountant', blurb: 'Manages accounts, audits, and tax compliance for businesses.' },
            { name: 'Business Analyst', blurb: 'Studies data and processes to guide business decisions.' },
            { name: 'Entrepreneur', blurb: 'Builds and runs a business, from idea to operations.' },
            { name: 'Marketing Manager', blurb: 'Plans how a product or brand reaches its customers.' },
          ],
          courses: ['B.Com', 'BBA', 'CA / CS / CMA', 'BBA in Marketing or Finance'],
          roadmap: [
            { stage: 'Class 11-12', detail: 'Take Commerce; build comfort with numbers and current affairs.' },
            { stage: 'Entrance/foundation', detail: 'CA Foundation, CUET, or direct BBA/B.Com admission.' },
            { stage: "Bachelor's degree", detail: 'B.Com / BBA, with a chosen elective focus.' },
            { stage: 'Internship', detail: 'Internship in finance, operations, or marketing.' },
            { stage: 'First role', detail: 'Join as an analyst/associate and move into specialization or leadership.' },
          ],
          workStyle: 'Analytical and people-facing, mixes numbers with communication.',
          growth: 'Wide range of roles across every industry.',
        },
        {
          name: 'Arts & Humanities',
          stream: 'Arts / Humanities leading into Law, Civil Services, or Social Sciences',
          careers: [
            { name: 'Lawyer', blurb: 'Advises and represents people on legal matters.' },
            { name: 'Civil Services Officer', blurb: 'Administers public policy and government services.' },
            { name: 'Journalist', blurb: 'Researches and reports on current events.' },
            { name: 'Psychologist', blurb: 'Studies behaviour and supports mental well-being.' },
          ],
          courses: ['BA LLB', 'BA (Political Science / Economics / Psychology)', 'Mass Communication'],
          roadmap: [
            { stage: 'Class 11-12', detail: 'Take Arts/Humanities; read widely and follow current affairs.' },
            { stage: 'Entrance exam', detail: 'CLAT (law), CUET, or direct BA admission.' },
            { stage: "Bachelor's degree", detail: 'BA / BA LLB in the chosen specialization.' },
            { stage: 'Practical exposure', detail: 'Internship, moot courts, or fieldwork depending on the path.' },
            { stage: 'First role', detail: 'Join a firm, newsroom, or civil-services preparation track.' },
          ],
          workStyle: 'Reading- and discussion-heavy, values clear communication.',
          growth: 'Steady, with strong long-term paths in law and public service.',
        },
        {
          name: 'Design & Creative Media',
          stream: 'Design or Creative Media foundation programme',
          careers: [
            { name: 'UX/UI Designer', blurb: 'Shapes how digital products look, feel, and work.' },
            { name: 'Graphic Designer', blurb: 'Creates visual content for brands and media.' },
            { name: 'Animator', blurb: 'Brings characters and stories to life on screen.' },
            { name: 'Architect', blurb: 'Designs buildings and spaces people live and work in.' },
          ],
          courses: ['B.Des', 'Bachelor of Fine Arts', 'B.Arch', 'Animation & Multimedia diploma'],
          roadmap: [
            { stage: 'Class 11-12', detail: 'Build a portfolio; explore sketching, digital tools, or photography.' },
            { stage: 'Entrance exam', detail: 'NID/NIFT/UCEED or portfolio-based admission.' },
            { stage: "Bachelor's degree", detail: 'B.Des / B.Arch / BFA in the chosen craft.' },
            { stage: 'Studio experience', detail: 'Internship at a studio, agency, or firm.' },
            { stage: 'First role', detail: 'Join as a junior designer and build a specialization.' },
          ],
          workStyle: 'Visual and iterative, mixes independent work with feedback rounds.',
          growth: 'Growing fast in digital product and animation fields.',
        },
        {
          name: 'Science & Research',
          stream: 'Science (PCM/PCB) leading into pure sciences or research',
          careers: [
            { name: 'Research Scientist', blurb: 'Runs experiments to expand knowledge in a chosen field.' },
            { name: 'Data Scientist', blurb: 'Finds patterns in data to answer real-world questions.' },
            { name: 'Environmental Scientist', blurb: 'Studies ecosystems and climate to inform policy.' },
            { name: 'Astrophysicist', blurb: 'Studies the physics of stars, planets, and the universe.' },
          ],
          courses: ['B.Sc. (Physics/Chemistry/Biology/Statistics)', 'Integrated M.Sc.', 'B.S. Research programmes'],
          roadmap: [
            { stage: 'Class 11-12', detail: 'Take Science; build strong fundamentals in the subject of interest.' },
            { stage: 'Entrance exam', detail: 'CUET or institute-specific research-track entrance exams.' },
            { stage: "Bachelor's/Integrated degree", detail: 'B.Sc. or integrated M.Sc. in the chosen subject.' },
            { stage: 'Research exposure', detail: 'Lab projects, papers, or a research internship.' },
            { stage: 'Specialization', detail: 'Pursue M.Sc./Ph.D. or move into applied data roles.' },
          ],
          workStyle: 'Curiosity-driven, methodical, often lab- or data-based.',
          growth: 'Strong in data-driven fields; slower but stable in pure research.',
        },
      ]);
      console.log('[Seed] Default career fields created');
    }

    const careerValueCount = await CareerValue.countDocuments();
    if (careerValueCount === 0) {
      await CareerValue.insertMany([
        { key: 'stability', label: 'Money & Stability', nudge: { 'Commerce & Business': 2, 'Medicine & Healthcare': 1 } },
        { key: 'creativity', label: 'Creativity & Expression', nudge: { 'Design & Creative Media': 2, 'Arts & Humanities': 1 } },
        { key: 'helping', label: 'Helping Others', nudge: { 'Medicine & Healthcare': 2, 'Arts & Humanities': 1 } },
        { key: 'leadership', label: 'Leadership & Influence', nudge: { 'Commerce & Business': 2, 'Arts & Humanities': 1 } },
        { key: 'independence', label: 'Independence & Flexibility', nudge: { 'Design & Creative Media': 1, 'Commerce & Business': 1 } },
        { key: 'learning', label: 'Continuous Learning', nudge: { 'Science & Research': 2, 'Engineering & Technology': 1 } },
        { key: 'structure', label: 'Structure & Routine', nudge: { 'Engineering & Technology': 1, 'Medicine & Healthcare': 1 } },
        { key: 'adventure', label: 'Adventure & Variety', nudge: { 'Arts & Humanities': 1, 'Design & Creative Media': 1 } },
      ]);
      console.log('[Seed] Default career values created');
    }

    // Seed a real starter question bank across all 4 sections so the
    // assessment works out of the box - admins can edit/replace these from
    // the Admin Panel's Career Assessment > Question Bank tab at any time.
    // Weight keys must match CareerField.name exactly.
    const questionCount = await AssessmentQuestion.countDocuments();
    if (questionCount === 0) {
      const ENGG = 'Engineering & Technology', MED = 'Medicine & Healthcare', COM = 'Commerce & Business',
        ARTS = 'Arts & Humanities', DESIGN = 'Design & Creative Media', SCI = 'Science & Research';
      await AssessmentQuestion.insertMany([
        // ---- INTEREST ----
        { category: 'interest', question: 'Which activity would you enjoy most on a free weekend?', options: [
          { label: 'Fixing a broken gadget or building something', weights: { [ENGG]: 3, [SCI]: 1 } },
          { label: 'Reading about diseases, the body, or fitness', weights: { [MED]: 3 } },
          { label: 'Planning how a small business could make money', weights: { [COM]: 3 } },
          { label: 'Sketching, editing videos, or designing something', weights: { [DESIGN]: 3 } },
        ] },
        { category: 'interest', question: 'Which school subject do you look forward to the most?', options: [
          { label: 'Mathematics or Physics', weights: { [ENGG]: 2, [SCI]: 2 } },
          { label: 'Biology', weights: { [MED]: 3 } },
          { label: 'Economics or Business Studies', weights: { [COM]: 3 } },
          { label: 'History, Civics, or Languages', weights: { [ARTS]: 3 } },
        ] },
        { category: 'interest', question: 'Which of these videos would you click on first?', options: [
          { label: '"How rockets actually work"', weights: { [ENGG]: 2, [SCI]: 3 } },
          { label: '"A day in the life of a surgeon"', weights: { [MED]: 3 } },
          { label: '"How this startup grew to ₹100 crore"', weights: { [COM]: 3 } },
          { label: '"Behind the scenes of a movie poster design"', weights: { [DESIGN]: 3 } },
        ] },
        { category: 'interest', question: 'In a general-knowledge quiz, which round would you pick?', options: [
          { label: 'Science & Technology', weights: { [SCI]: 3, [ENGG]: 1 } },
          { label: 'Current Affairs & Politics', weights: { [ARTS]: 3 } },
          { label: 'Business & Economy', weights: { [COM]: 3 } },
          { label: 'Art, Films & Design', weights: { [DESIGN]: 3 } },
        ] },
        { category: 'interest', question: 'Which cause would you most want to volunteer for?', options: [
          { label: 'A free health check-up camp', weights: { [MED]: 3 } },
          { label: 'Teaching coding to school kids', weights: { [ENGG]: 2, [SCI]: 1 } },
          { label: 'A legal-aid or awareness drive', weights: { [ARTS]: 3 } },
          { label: 'Designing posters for a local NGO', weights: { [DESIGN]: 3 } },
        ] },

        // ---- APTITUDE ----
        { category: 'aptitude', question: 'A pattern shows 2, 6, 12, 20, 30 ... what comes next?', options: [
          { label: '42', weights: { [ENGG]: 3, [SCI]: 2 } },
          { label: '40', weights: { [COM]: 1 } },
          { label: '38', weights: {} },
          { label: 'Not sure, I\'d rather estimate', weights: { [ARTS]: 1 } },
        ] },
        { category: 'aptitude', question: 'You\'re given a messy room and 15 minutes. What do you do first?', options: [
          { label: 'Make a quick plan/order before touching anything', weights: { [ENGG]: 2, [COM]: 2 } },
          { label: 'Start grouping similar items by type', weights: { [SCI]: 2, [MED]: 1 } },
          { label: 'Focus on making it look good, not just tidy', weights: { [DESIGN]: 3 } },
          { label: 'Ask what the room is actually needed for', weights: { [ARTS]: 2 } },
        ] },
        { category: 'aptitude', question: 'Which puzzle would you enjoy solving the most?', options: [
          { label: 'A logic/number puzzle (like Sudoku)', weights: { [ENGG]: 2, [SCI]: 2 } },
          { label: 'A word or riddle-based puzzle', weights: { [ARTS]: 3 } },
          { label: 'A visual jigsaw or spot-the-difference', weights: { [DESIGN]: 3 } },
          { label: 'A "who profits from this" business case', weights: { [COM]: 3 } },
        ] },
        { category: 'aptitude', question: 'How comfortable are you memorising detailed diagrams (e.g. the human body)?', options: [
          { label: 'Very - I enjoy detailed diagrams', weights: { [MED]: 3, [SCI]: 1 } },
          { label: 'Fairly, if it\'s a system I can logically map out', weights: { [ENGG]: 2 } },
          { label: 'I prefer big-picture ideas over fine detail', weights: { [ARTS]: 2, [COM]: 1 } },
          { label: 'I\'d rather visualise it as an image/diagram myself', weights: { [DESIGN]: 2 } },
        ] },
        { category: 'aptitude', question: 'You have to explain a complex idea to a 10-year-old. You\'d:', options: [
          { label: 'Break it into clear logical steps', weights: { [ENGG]: 2, [SCI]: 1 } },
          { label: 'Use a story or real-life example', weights: { [ARTS]: 3 } },
          { label: 'Draw a picture or diagram', weights: { [DESIGN]: 3 } },
          { label: 'Relate it to something they\'d "buy" or want', weights: { [COM]: 2 } },
        ] },

        // ---- PERSONALITY ----
        { category: 'personality', question: 'In a group project, you naturally end up:', options: [
          { label: 'Organising tasks and keeping things on track', weights: { [ENGG]: 2, [COM]: 2 } },
          { label: 'Taking care that everyone feels included', weights: { [MED]: 2, [ARTS]: 1 } },
          { label: 'Pitching ideas and leading the direction', weights: { [COM]: 3 } },
          { label: 'Making the final output look/sound great', weights: { [DESIGN]: 3 } },
        ] },
        { category: 'personality', question: 'When something goes wrong, your first instinct is to:', options: [
          { label: 'Diagnose exactly what broke, step by step', weights: { [ENGG]: 3, [SCI]: 1 } },
          { label: 'Check on the people affected first', weights: { [MED]: 3 } },
          { label: 'Think about how to prevent it happening again (a policy/rule)', weights: { [ARTS]: 2 } },
          { label: 'Figure out the cost/impact and next steps', weights: { [COM]: 2 } },
        ] },
        { category: 'personality', question: 'Which environment would you thrive in?', options: [
          { label: 'A quiet lab or workshop, deep-focus work', weights: { [SCI]: 2, [ENGG]: 2 } },
          { label: 'A busy hospital or clinic, always moving', weights: { [MED]: 3 } },
          { label: 'A fast-paced office with targets and deals', weights: { [COM]: 3 } },
          { label: 'A creative studio full of ideas and visuals', weights: { [DESIGN]: 3 } },
        ] },
        { category: 'personality', question: 'How do you usually make decisions?', options: [
          { label: 'Data and evidence first', weights: { [SCI]: 3, [ENGG]: 1 } },
          { label: 'Gut feeling and empathy for people involved', weights: { [MED]: 2, [ARTS]: 1 } },
          { label: 'Risk vs. reward, like a business call', weights: { [COM]: 3 } },
          { label: 'What feels right creatively/aesthetically', weights: { [DESIGN]: 2 } },
        ] },
        { category: 'personality', question: 'Which best describes you under pressure?', options: [
          { label: 'Calm and methodical - I follow a process', weights: { [ENGG]: 2, [MED]: 1 } },
          { label: 'I stay composed to reassure others', weights: { [MED]: 2, [ARTS]: 1 } },
          { label: 'I get energised and push for a quick decision', weights: { [COM]: 2 } },
          { label: 'I need space to think before reacting', weights: { [SCI]: 1, [DESIGN]: 1 } },
        ] },

        // ---- CAREER ORIENTATION (adaptive) ----
        { category: 'adaptive', adaptiveForField: ENGG, question: 'If you lean technical: which excites you more?', options: [
          { label: 'Designing/building physical or digital systems', weights: { [ENGG]: 3 } },
          { label: 'Researching how or why something works', weights: { [SCI]: 3 } },
          { label: 'Making technology easy and beautiful to use', weights: { [DESIGN]: 2, [ENGG]: 1 } },
          { label: 'Selling or managing tech products', weights: { [COM]: 2, [ENGG]: 1 } },
        ] },
        { category: 'adaptive', adaptiveForField: MED, question: 'If you lean people-focused: which role fits best?', options: [
          { label: 'Directly treating/caring for patients', weights: { [MED]: 3 } },
          { label: 'Advocating for people\'s rights or wellbeing', weights: { [ARTS]: 3 } },
          { label: 'Leading a team that serves customers', weights: { [COM]: 2, [MED]: 1 } },
          { label: 'Researching what helps people, at scale', weights: { [SCI]: 2, [MED]: 1 } },
        ] },
        { category: 'adaptive', adaptiveForField: COM, question: 'If you lean business-minded: what\'s more "you"?', options: [
          { label: 'Building and growing your own venture', weights: { [COM]: 3 } },
          { label: 'Making sharp, well-reasoned calls with numbers', weights: { [COM]: 2, [SCI]: 1 } },
          { label: 'Leading people through change', weights: { [ARTS]: 2, [COM]: 1 } },
          { label: 'Designing the brand/product people buy', weights: { [DESIGN]: 2, [COM]: 1 } },
        ] },
        { category: 'adaptive', adaptiveForField: DESIGN, question: 'If you lean creative: which appeals most?', options: [
          { label: 'Designing how digital products look and feel', weights: { [DESIGN]: 3 } },
          { label: 'Telling stories through writing or media', weights: { [ARTS]: 3 } },
          { label: 'Designing physical spaces or products', weights: { [DESIGN]: 2, [ENGG]: 1 } },
          { label: 'Bringing a creative business idea to market', weights: { [COM]: 2, [DESIGN]: 1 } },
        ] },
      ]);
      console.log('[Seed] Default assessment question bank created');
    }
    // ---- Education levels + pathways ----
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
  } catch (err) {
    console.error('[Seed] error:', err.message);
  }
}
mongoose.connection.once('open', seedDefaults);

/* ----------------------------------------------------------------------------
 *  EXCEL CUTOFF-DATA IMPORT HELPERS
 *  Expected columns (header row, case-insensitive, order doesn't matter):
 *    KCET:  Year, College, Course, Category, Round, CutoffRank, 371J
 *    PGCET: Year, College, Course, Category, CollegeType, CutoffRank
 * --------------------------------------------------------------------------*/
const MAX_EXCEL_ROWS = 20000; // hard ceiling per upload to protect the server/DB

/**
 * KEA (Karnataka Examinations Authority) publishes KCET/PGCET cutoff PDFs as
 * one block per college, with course rows whose numbers only stay lined up
 * under their category column when the whitespace layout is preserved -
 * so text is extracted via the `pdftotext -layout` CLI (poppler-utils)
 * rather than a pure-JS PDF library, which loses that column alignment.
 * Requires poppler-utils installed on the server (`apt-get install poppler-utils`).
 */
function extractPdfTextViaPoppler(filePath) {
  try {
    return execFileSync('pdftotext', ['-layout', filePath, '-'], { maxBuffer: 50 * 1024 * 1024 }).toString('utf8');
  } catch (err) {
    if (err.code === 'ENOENT') {
      throw new Error('poppler-utils is not installed on this server. Run: apt-get install -y poppler-utils');
    }
    throw new Error('Could not extract text from PDF: ' + err.message);
  }
}

// Source layout (one block per college):
//   College: E003 B M S College of Engineering, Basavanagudi, Bangalore ...
//   Course Name    1G   1K   1R   2AG   2AK  ...  STR
//   MECHANICAL     13911  --   --  12437   --  ...  --
//   ENGINEERING
// Course names that don't fit one line wrap onto following lines with no
// numbers on them ("ENGINEERING" above) - those get appended to the
// previous data row's name. Every page repeats a footer line and the first
// page has a banner - both are stripped as noise before parsing.
const KEA_PDF_NOISE_PATTERNS = [
  /SC sub category abbreviation/i,
  /^\s*Page \d+ of \d+/i,
  /KARNATAKA EXAMINATIONS AUTHORITY/i,
  /Non-Interactive Admission System/i,
  /ALLOTMENT CUT-OFF RANKS/i,
  /^Seat Type:/i,
];
// Footer fragments that pdftotext glues onto other lines at page breaks
const KEA_GENERATED_RE = /Generated on:\s*[\d-]+\s+[\d:]+/gi;
const KEA_PAGE_RE = /\bPage\s*(\d+\s*)?of(\s*\d+)?/gi;
const KEA_COLLEGE_RE = /^College:\s*(\S+)\s+(.*)$/;
const KEA_HEADER_RE = /^Course Name\s+(.*)$/;
const KEA_VALUE_TOKEN_RE = /^(--|\d+(\.\d+)?)$/;

function cleanKeaCourseName(raw) {
  return raw
    .replace(/Generated on:.*$/i, '')   // safety net: cut any leaked footer/college text
    .replace(/College:.*$/i, '')
    .replace(/\s+/g, ' ')
    .replace(/\s+(\d{1,2})\s+/g, ' ')
    .trim();
}

function parseKeaCutoffPdfText(text) {
  const lines = text
    .split(/\r?\n/)
    .map((ln) => ln.replace(KEA_GENERATED_RE, ' ').replace(KEA_PAGE_RE, ' ').trim()) // trim leading spaces so ^College: matches
    .filter((ln) => ln && !KEA_PDF_NOISE_PATTERNS.some((re) => re.test(ln)));

  const rows = [];
  let currentCollege = null;
  let categories = null;
  let pendingNameParts = [];
  let pendingValues = null;

  const flush = () => {
    if (pendingNameParts.length && pendingValues && currentCollege && categories) {
      const course = cleanKeaCourseName(pendingNameParts.join(' '));
      categories.forEach((cat, i) => {
        const val = pendingValues[i];
        if (val && val !== '--') rows.push({ college: currentCollege, course, category: cat, cutoffrank: Number(val) });
      });
    }
    pendingNameParts = [];
    pendingValues = null;
  };

  for (const raw of lines) {
    const line = raw.trimEnd();
    if (!line.trim()) continue;

    const collegeMatch = KEA_COLLEGE_RE.exec(line);
    if (collegeMatch) {
      flush();
      currentCollege = collegeMatch[2].trim().replace(/\s+/g, ' ');
      categories = null;
      continue;
    }

    const headerMatch = KEA_HEADER_RE.exec(line);
    if (headerMatch) {
      flush();
      categories = headerMatch[1].trim().split(/\s+/);
      continue;
    }

    if (!categories) continue; // stray line before we've seen a header yet

    const tokens = line.trim().split(/\s+/);
    if (tokens.length >= categories.length + 1) {
      const trailing = tokens.slice(-categories.length);
      if (trailing.every((t) => KEA_VALUE_TOKEN_RE.test(t))) {
        flush();
        pendingNameParts = [tokens.slice(0, tokens.length - categories.length).join(' ')];
        pendingValues = trailing;
        continue;
      }
    }

    if (pendingValues) pendingNameParts.push(line.trim()); // wrapped course-name continuation
  }
  flush();

  return rows;
}

function parseExcelRows(filePath) {
  try {
    const workbook = XLSX.readFile(filePath);
    const firstSheetName = workbook.SheetNames[0];
    const sheet = workbook.Sheets[firstSheetName];
    const rows = XLSX.utils.sheet_to_json(sheet, { defval: '' });
    if (rows.length > MAX_EXCEL_ROWS) {
      throw new Error(`File has ${rows.length} rows - please split into batches of ${MAX_EXCEL_ROWS} or fewer`);
    }
    // Normalize every row's keys to lowercase/trimmed so "College Name" / "college" / " College " all match
    return rows.map((row) => {
      const normalized = {};
      Object.entries(row).forEach(([key, value]) => {
        normalized[key.trim().toLowerCase().replace(/\s+/g, '')] = typeof value === 'string' ? value.trim() : value;
      });
      return normalized;
    });
  } finally {
    // Uploaded file was only needed transiently for parsing - remove it immediately
    fs.unlink(filePath, () => {});
  }
}

// Resolves college/course names to ObjectIds in bulk (1 query per collection,
// not one per row), auto-creating any college/course names not seen before.
async function resolveCollegeAndCourseIds(rows) {
  const collegeNames = [...new Set(rows.map((r) => String(r.college || '').trim()).filter(Boolean))];
  const courseNames = [...new Set(rows.map((r) => String(r.course || '').trim()).filter(Boolean))];

  const [existingColleges, existingCourses] = await Promise.all([
    College.find({ name: { $in: collegeNames.map((n) => new RegExp(`^${n.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}$`, 'i')) } }).select('_id name').lean(),
    Course.find({ name: { $in: courseNames.map((n) => new RegExp(`^${n.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}$`, 'i')) } }).select('_id name').lean(),
  ]);

  const collegeMap = new Map(existingColleges.map((c) => [c.name.toLowerCase(), c._id]));
  const courseMap = new Map(existingCourses.map((c) => [c.name.toLowerCase(), c._id]));

  const newColleges = collegeNames.filter((n) => !collegeMap.has(n.toLowerCase())).map((name) => ({ name }));
  const newCourses = courseNames.filter((n) => !courseMap.has(n.toLowerCase())).map((name) => ({ name }));

  if (newColleges.length) {
    const created = await College.insertMany(newColleges, { ordered: false });
    created.forEach((c) => collegeMap.set(c.name.toLowerCase(), c._id));
  }
  if (newCourses.length) {
    const created = await Course.insertMany(newCourses, { ordered: false });
    created.forEach((c) => courseMap.set(c.name.toLowerCase(), c._id));
  }

  return { collegeMap, courseMap };
}

async function bulkUpsertCutoffRows(rows, type) {
  const Model = type === 'kcet' ? KcetCutoff : PgcetCutoff;
  const errors = [];
  const validRows = rows.filter((r, idx) => {
    if (!r.year || !r.college || !r.course || !r.category || !r.cutoffrank) {
      errors.push(`Row ${idx + 2}: missing required field(s)`); // +2 accounts for header row + 0-index
      return false;
    }
    return true;
  });

  if (!validRows.length) return { insertedCount: 0, skipped: rows.length, errors };

  const { collegeMap, courseMap } = await resolveCollegeAndCourseIds(validRows);

  const docs = validRows.map((r) => {
    const base = {
      year: Number(r.year),
      college: collegeMap.get(String(r.college).toLowerCase()),
      course: courseMap.get(String(r.course).toLowerCase()),
      category: String(r.category).toUpperCase(),
      cutoffRank: Number(r.cutoffrank),
    };
    if (type === 'kcet') {
      base.round = r.round || 'Round 1';
    }
    return base;
  });

  // Attach type-specific fields without cluttering the shared mapping above
  validRows.forEach((r, i) => {
    if (type === 'kcet') {
      docs[i].is371J = String(r['371j'] || '').toLowerCase().startsWith('y');
    } else {
      docs[i].collegeType = r.collegetype || 'Private';
    }
  });

  // insertMany with ordered:false lets valid rows succeed even if a few rows fail,
  // and is far faster than looping .create() per row for large sheets.
  const insertResult = await Model.insertMany(docs, { ordered: false }).catch((err) => {
    // Some rows may still have been inserted before the batch error - surface a count if available
    if (err.insertedDocs) return err.insertedDocs;
    errors.push('Some rows failed to insert: ' + err.message);
    return [];
  });

  return {
    insertedCount: Array.isArray(insertResult) ? insertResult.length : 0,
    skipped: rows.length - validRows.length,
    errors,
  };
}

/* ============================================================================
 *  HEALTH CHECK
 * ==========================================================================*/
app.get('/api/health', (req, res) => {
  res.json({ success: true, message: 'MapMyCareer360 API is running', env: NODE_ENV, time: new Date() });
});

/* ============================================================================
 *  STUDENT AUTH: register / login / forgot-password / reset-password / profile
 * ==========================================================================*/
app.post('/api/auth/register', validate({
  fullName: { required: true, minLength: 2 },
  email: { required: true, type: 'email' },
  phone: { required: true, minLength: 10 },
  password: { required: true, minLength: 6 },
}), async (req, res) => {
  try {
    const { fullName, email, phone, password, referredBy } = req.body;
    const existing = await Student.findOne({ email: email.toLowerCase() }).select('_id').lean();
    if (existing) return res.status(409).json({ success: false, message: 'Email already registered' });

    const hashed = await bcrypt.hash(password, 10);
    let referralCode;
    do { referralCode = makeReferralCode(fullName); } while (await Student.findOne({ referralCode }));

    const student = await Student.create({
      fullName, email: email.toLowerCase(), phone, password: hashed, referralCode, referredBy: referredBy || '',
    });

    // If this registration came through a referral link, log it
    if (referredBy) {
      const referrer = await Student.findOne({ referralCode: referredBy });
      if (referrer) {
        await Referral.create({
          referringStudent: referrer._id, referralCode: referredBy,
          referredName: fullName, referredEmail: email, referredStudent: student._id,
          type: 'subscription', status: 'pending',
        });
      }
    }

    const token = generateToken({ id: student._id, role: 'student' });
    res.status(201).json({ success: true, token, student: sanitizeStudent(student) });
  } catch (err) {
    res.status(500).json({ success: false, message: err.message });
  }
});

app.post('/api/auth/login', validate({
  email: { required: true, type: 'email' },
  password: { required: true },
}), async (req, res) => {
  try {
    const { email, password } = req.body;
    const student = await Student.findOne({ email: (email || '').toLowerCase() });
    if (!student) return res.status(401).json({ success: false, message: 'Invalid credentials' });
    const match = await bcrypt.compare(password, student.password);
    if (!match) return res.status(401).json({ success: false, message: 'Invalid credentials' });
    const token = generateToken({ id: student._id, role: 'student' });
    res.json({ success: true, token, student: sanitizeStudent(student) });
  } catch (err) {
    res.status(500).json({ success: false, message: err.message });
  }
});

const RESET_CODE_TTL_MS = 10 * 60 * 1000;      // code valid for 10 minutes
const RESET_CODE_MAX_ATTEMPTS = 5;             // wrong guesses before the code is burned
const RESET_CODE_RESEND_GAP_MS = 30 * 1000;    // min gap between two code requests
const RESET_SESSION_MS = 15 * 60 * 1000;       // time allowed to set the new password
 
/* ---------- Email transport (nodemailer) ---------- */
const MAIL_CONFIGURED = !!(process.env.SMTP_HOST && process.env.SMTP_USER && process.env.SMTP_PASS);
 
const mailer = MAIL_CONFIGURED
  ? nodemailer.createTransport({
      host: process.env.SMTP_HOST,
      port: Number(process.env.SMTP_PORT || 465),
      secure: String(process.env.SMTP_SECURE || 'true') === 'true', // true for 465, false for 587
      // Gmail shows app passwords as "abcd efgh ijkl mnop" - spaces must be removed
      auth: { user: process.env.SMTP_USER, pass: String(process.env.SMTP_PASS).replace(/\s+/g, '') },
      // fail fast instead of hanging the request when the port is blocked
      connectionTimeout: 10000,
      greetingTimeout: 10000,
      socketTimeout: 15000,
    })
  : null;
 
console.log('[Mail] configured:', MAIL_CONFIGURED, '| NODE_ENV:', NODE_ENV,
  '| host:', process.env.SMTP_HOST || '-', '| port:', process.env.SMTP_PORT || '-', '| user:', process.env.SMTP_USER || '-');
 
if (mailer) {
  mailer.verify()
    .then(() => console.log('[Mail] SMTP login OK ->', process.env.SMTP_USER))
    .catch((err) => console.error('[Mail] SMTP connection/login FAILED:', err.code || '', err.message));
} else {
  console.warn('[Mail] SMTP_* values are missing in .env - NO emails can be sent.');
}
 
function resetEmailHtml(name, code) {
  const first = String(name || 'there').split(' ')[0];
  return `
  <div style="background:#e7ecf3;padding:32px 16px;font-family:Arial,Helvetica,sans-serif;">
    <div style="max-width:440px;margin:0 auto;background:#ffffff;border-radius:20px;padding:32px 28px;text-align:center;">
      <h2 style="margin:0 0 6px;color:#1f2a3c;font-size:22px;">MapMyCareer360</h2>
      <p style="margin:0 0 22px;color:#6b7a90;font-size:14px;">Password reset verification</p>
      <p style="margin:0 0 14px;color:#1f2a3c;font-size:15px;">Hi ${first}, use this code to reset your password:</p>
      <div style="display:inline-block;padding:14px 24px;border-radius:14px;background:#eef3fb;color:#1e6fe0;
                  font-size:32px;font-weight:700;letter-spacing:10px;">${code}</div>
      <p style="margin:22px 0 0;color:#6b7a90;font-size:13px;line-height:1.5;">
        This code expires in 10 minutes. If you didn't request a password reset, you can safely ignore this email.
      </p>
    </div>
  </div>`;
}
 
// Sends the code. Throws if the mail provider rejects it.
async function sendResetCode(student, code) {
  if (!mailer) {
    console.log(`[Reset code - SMTP not configured] ${student.email} -> ${code}`);
    return;
  }
  const info = await mailer.sendMail({
    from: process.env.MAIL_FROM || process.env.SMTP_USER,
    to: student.email,
    subject: `${code} is your MapMyCareer360 verification code`,
    text: `Hi ${student.fullName || ''}, your MapMyCareer360 verification code is ${code}. It expires in 10 minutes. If you didn't request this, ignore this email.`,
    html: resetEmailHtml(student.fullName, code),
  });
  console.log('[Mail] sent ->', student.email, '| accepted:', info.accepted, '| rejected:', info.rejected, '| id:', info.messageId);
  if (info.rejected && info.rejected.length) {
    throw new Error('Mail server rejected: ' + info.rejected.join(', '));
  }
}
 
/* ---------- Code helpers ---------- */
function generateResetCode() {
  return String(crypto.randomInt(0, 1000000)).padStart(6, '0');
}
function hashResetCode(email, code) {
  return crypto.createHmac('sha256', JWT_SECRET).update(`${email}:${code}`).digest('hex');
}
function clearResetCode(student) {
  student.resetCodeHash = undefined;
  student.resetCodeExpiry = undefined;
  student.resetCodeAttempts = 0;
}
 
/* ---------- Step 1: request a code (emails it) ---------- */
app.post('/api/auth/forgot-password', async (req, res) => {
  try {
    const email = String(req.body.email || '').trim().toLowerCase();
    console.log('[Reset] forgot-password hit for:', JSON.stringify(email));   // <-- add
    const generic = { success: true, message: 'If that email is registered, a 6-digit verification code has been sent.' };

    const student = await Student.findOne({ email });
    if (!student) {
      console.warn(`[Reset] No student account found for "${email}" - no email sent.`);
      // dev only: tell the browser what really happened
      return res.json(NODE_ENV !== 'production' ? { ...generic, devNote: 'No account with this email' } : generic);  // <-- change
    }
 
    if (!mailer && NODE_ENV === 'production') {
      console.error('[Reset] SMTP is not configured on this server - cannot send the code.');
      return res.status(500).json({ success: false, message: 'Email service is not set up on the server yet. Please contact support.' });
    }
 
    if (student.resetCodeSentAt && Date.now() - student.resetCodeSentAt.getTime() < RESET_CODE_RESEND_GAP_MS) {
      return res.status(429).json({ success: false, message: 'Please wait a few seconds before requesting another code.' });
    }
 
    const code = generateResetCode();
    student.resetCodeHash = hashResetCode(email, code);
    student.resetCodeExpiry = new Date(Date.now() + RESET_CODE_TTL_MS);
    student.resetCodeAttempts = 0;
    student.resetCodeSentAt = new Date();
    student.resetToken = undefined;
    student.resetTokenExpiry = undefined;
    await student.save();
 
    try {
      await sendResetCode(student, code);
    } catch (mailErr) {
      console.error('[Mail] could not send reset code:', mailErr.code || '', mailErr.message, mailErr.response || '');
      // let the student retry immediately instead of waiting out the resend gap
      student.resetCodeSentAt = undefined;
      await student.save();
      return res.status(500).json({ success: false, message: 'We could not send the email right now. Please try again in a moment.' });
    }
 
    // Dev convenience: show the code on screen ONLY when not in production AND email isn't configured.
    const showDevCode = NODE_ENV !== 'production' && !MAIL_CONFIGURED;
    res.json(showDevCode ? { ...generic, devCode: code } : generic);
  } catch (err) {
    console.error('[Reset] forgot-password crashed:', err);
    res.status(500).json({ success: false, message: err.message });
  }
});
 
/* ---------- Step 2: check the code, hand back a short-lived reset token ---------- */
app.post('/api/auth/verify-reset-code', async (req, res) => {
  try {
    const email = String(req.body.email || '').trim().toLowerCase();
    const code = String(req.body.code || '').trim();
    const fail = (message) => res.status(400).json({ success: false, message });
 
    if (!/^\d{6}$/.test(code)) return fail('Enter the 6-digit code.');
 
    const student = await Student.findOne({ email });
    if (!student || !student.resetCodeHash || !student.resetCodeExpiry || student.resetCodeExpiry < new Date()) {
      return fail('This code is invalid or has expired. Request a new one.');
    }
    if (student.resetCodeAttempts >= RESET_CODE_MAX_ATTEMPTS) {
      clearResetCode(student);
      await student.save();
      return fail('Too many incorrect attempts. Request a new code.');
    }
 
    const given = Buffer.from(hashResetCode(email, code));
    const stored = Buffer.from(student.resetCodeHash);
    const match = given.length === stored.length && crypto.timingSafeEqual(given, stored);
 
    if (!match) {
      student.resetCodeAttempts += 1;
      const left = RESET_CODE_MAX_ATTEMPTS - student.resetCodeAttempts;
      if (left <= 0) clearResetCode(student);
      await student.save();
      return fail(left > 0
        ? `Incorrect code. ${left} attempt${left === 1 ? '' : 's'} left.`
        : 'Too many incorrect attempts. Request a new code.');
    }
 
    const resetToken = jwt.sign({ id: student._id, purpose: 'password-reset' }, JWT_SECRET, { expiresIn: '15m' });
    student.resetToken = resetToken;
    student.resetTokenExpiry = new Date(Date.now() + RESET_SESSION_MS);
    clearResetCode(student); // a code can only be used once
    await student.save();
 
    res.json({ success: true, resetToken });
  } catch (err) {
    res.status(500).json({ success: false, message: err.message });
  }
});
 
/* ---------- Step 3: set the new password (same URL and body as before) ---------- */
app.post('/api/auth/reset-password', async (req, res) => {
  try {
    const { resetToken, newPassword } = req.body;
    if (!newPassword || String(newPassword).length < 6) {
      return res.status(400).json({ success: false, message: 'Password must be at least 6 characters.' });
    }
    const decoded = jwt.verify(resetToken, JWT_SECRET);
    if (decoded.purpose !== 'password-reset') throw new Error('wrong token type');
 
    const student = await Student.findOne({ _id: decoded.id, resetToken });
    if (!student || student.resetTokenExpiry < new Date()) {
      return res.status(400).json({ success: false, message: 'Your reset session expired. Please request a new code.' });
    }
    student.password = await bcrypt.hash(newPassword, 10);
    student.resetToken = undefined;
    student.resetTokenExpiry = undefined;
    clearResetCode(student);
    await student.save();
    res.json({ success: true, message: 'Password updated successfully' });
  } catch (err) {
    res.status(400).json({ success: false, message: 'Your reset session expired. Please request a new code.' });
  }
});
 

app.get('/api/students/me', authRequired, async (req, res) => {
  if (req.user.role !== 'student') return res.status(403).json({ success: false, message: 'Students only' });
  const student = await Student.findById(req.user.id);
  if (!student) return res.status(404).json({ success: false, message: 'Not found' });
  res.json({ success: true, student: sanitizeStudent(student) });
});

app.put('/api/students/me', authRequired, upload.single('profilePhoto'), async (req, res) => {
  if (req.user.role !== 'student') return res.status(403).json({ success: false, message: 'Students only' });
  const allowed = ['fullName', 'phone', 'gender', 'dob', 'address'];
  const updates = {};
  allowed.forEach((k) => { if (req.body[k] !== undefined) updates[k] = req.body[k]; });
  if (req.file) updates.profilePhoto = '/uploads/' + req.file.filename;
  const student = await Student.findByIdAndUpdate(req.user.id, updates, { new: true });
  res.json({ success: true, student: sanitizeStudent(student) });
});

// KYC (bank/UPI details) — required before referral earnings can be paid out.
// Submitting always resets status to "pending" so admin re-reviews any change.
app.put('/api/students/kyc', authRequired, runKycUpload, async (req, res) => {
  const uploaded = Object.values(req.files || {}).flat();
  console.log('[KYC] files received:', Object.keys(req.files || {}), 'dir:', kycDir);
  const discard = () => uploaded.forEach((f) => fs.unlink(f.path, () => {}));
  try {
    if (req.user.role !== 'student') { discard(); return res.status(403).json({ success: false, message: 'Students only' }); }

    const errors = validateBody(req.body, {
      accountHolderName: { required: true, minLength: 2 },
      bankName: { required: true, minLength: 2 },
      accountNumber: { required: true, minLength: 6 },
      ifsc: { required: true, minLength: 6 },
      panNumber: { required: true, minLength: 10 },
    });
    const ifsc = String(req.body.ifsc || '').trim().toUpperCase();
    const pan = String(req.body.panNumber || '').trim().toUpperCase();
    if (!errors.length && !/^[A-Z]{4}0[A-Z0-9]{6}$/.test(ifsc)) errors.push('Enter a valid 11-character IFSC code');
    if (!errors.length && !/^[A-Z]{5}[0-9]{4}[A-Z]$/.test(pan)) errors.push('Enter a valid 10-character PAN');
  if (errors.length) {
  discard();
  console.log('[KYC] rejected:', errors, 'body keys:', Object.keys(req.body));
  return res.status(400).json({ success: false, message: errors.join('. '), errors });
}

    // Every document must exist: either freshly uploaded now, or already on file from before.
    const existing = await Student.findById(req.user.id).select('kyc.documents').lean();
    const oldDocs = existing?.kyc?.documents || {};
    const docs = { passbook: oldDocs.passbook || '', panCard: oldDocs.panCard || '', aadhaarCard: oldDocs.aadhaarCard || '' };
    const replaced = [];
    for (const type of KYC_DOC_TYPES) {
      const file = req.files?.[type]?.[0];
      if (file) {
        if (docs[type]) replaced.push(docs[type]);
        docs[type] = file.filename;
      } else if (!docs[type]) {
        discard();
        return res.status(400).json({ success: false, message: `Please upload your ${KYC_DOC_LABELS[type]}` });
      }
    }

    const student = await Student.findByIdAndUpdate(req.user.id, {
      kyc: {
        accountHolderName: String(req.body.accountHolderName).trim(),
        bankName: String(req.body.bankName).trim(),
        accountNumber: String(req.body.accountNumber).trim(),
        ifsc,
        panNumber: pan,
        upiId: (req.body.upiId || '').trim(),
        documents: docs,
        status: 'pending',
        submittedAt: new Date(),
        verifiedAt: null,
        rejectionReason: '',
      },
    }, { new: true });

    // remove files that were replaced by new uploads
    replaced.forEach((name) => fs.unlink(path.join(kycDir, path.basename(name)), () => {}));
    res.json({ success: true, student: sanitizeStudent(student) });
  } catch (err) {
  discard();
  console.error('[KYC submit failed]', err);
  const status = err.name === 'ValidationError' || err.name === 'CastError' ? 400 : 500;
  res.status(status).json({ success: false, message: err.message });
}
});

function sanitizeStudent(s) {
  const obj = s.toObject ? s.toObject() : s;
  delete obj.password;
  delete obj.resetToken;
  delete obj.resetTokenExpiry;
  delete obj.resetCodeHash;
  delete obj.resetCodeExpiry;
  delete obj.resetCodeAttempts;
  delete obj.resetCodeSentAt;
  if (obj.kyc) {
    const d = obj.kyc.documents || {};
    // the student only needs to know which documents are on file
    obj.kyc.documents = { passbook: !!d.passbook, panCard: !!d.panCard, aadhaarCard: !!d.aadhaarCard };
    delete obj.kyc.reviewedBy;
  }
  return obj;
}

/* ============================================================================
 *  STUDENT DASHBOARD (aggregated: profile + subscription + assessments + payments)
 * ==========================================================================*/
app.get('/api/students/dashboard', authRequired, async (req, res) => {
  if (req.user.role !== 'student') return res.status(403).json({ success: false, message: 'Students only' });
  const studentId = req.user.id;
  const [student, subscription, assessments, payments, predictorLeads, collegeInterests, toolPrices] = await Promise.all([
    Student.findById(studentId).lean(),
    Subscription.findOne({ student: studentId, status: 'active', endDate: { $gte: new Date() } }).populate('plan').lean(),
    // Dashboard only needs recent history at a glance - full history lives behind
    // the paginated "Assessments"/"Payments" tabs if we add pagination there later.
    AssessmentResult.find({ student: studentId }).select('-answers').sort({ createdAt: -1 }).limit(25).lean(),
    Payment.find({ student: studentId }).sort({ createdAt: -1 }).limit(25).lean(),
    // examType + accessType tell us, per exam, whether this student has ever
    // unlocked it (via subscription or a one-time payment) - used to render
    // the "Career Tools" access cards without changing how gating works.
    PredictorLead.find({ student: studentId }).select('examType accessType createdAt').sort({ createdAt: -1 }).lean(),
    CollegeInterest.find({ student: studentId }).populate('colleges', 'name location image logo ranking rating').sort({ createdAt: -1 }).limit(12).lean(),
    getToolPrices(),
  ]);

  const subscriptionActive = !!subscription;
  const assessmentUnlocked = subscriptionActive || payments.some((p) => p.purpose === 'assessment' && p.status === 'success');
  const kcetUnlocked = subscriptionActive || predictorLeads.some((p) => p.examType === 'kcet');
  const pgcetUnlocked = subscriptionActive || predictorLeads.some((p) => p.examType === 'pgcet');

  // Flatten + de-duplicate the colleges pulled from this student's compare/view interest history.
  const seen = new Set();
  const myColleges = [];
  collegeInterests.forEach((ci) => {
    (ci.colleges || []).forEach((c) => {
      const id = String(c._id);
      if (!c || seen.has(id)) return;
      seen.add(id);
      myColleges.push(c);
    });
  });

  res.json({
    success: true,
    profile: sanitizeStudent(student),
    activeSubscription: subscription,
    assessmentHistory: assessments,
    paymentHistory: payments,
    toolPrices,
    moduleAccess: {
      subscription: subscriptionActive,
      assessment: assessmentUnlocked,
      kcet: kcetUnlocked,
      pgcet: pgcetUnlocked,
    },
    myColleges: myColleges.slice(0, 8),
  });
});

/* ============================================================================
 *  SUBSCRIPTION PLANS + PURCHASE
 * ==========================================================================*/
app.get('/api/subscription-plans', cached('subscription-plans', async (req, res) => {
  const plans = await SubscriptionPlan.find({ isActive: true }).sort({ price: 1 }).lean();
  res.set('Cache-Control', 'public, max-age=300');
  res.json({ success: true, plans });
}));

// Lightweight check used by predictor pages to decide whether to show
// results or a "subscribe to unlock" paywall.
app.get('/api/subscriptions/status', authRequired, async (req, res) => {
  if (req.user.role !== 'student') return res.status(403).json({ success: false, message: 'Students only' });
  const active = await getActiveSubscription(req.user.id);
  res.json({ success: true, active: !!active, subscription: active || null });
});

app.post('/api/subscriptions/purchase', authRequired, validate({ planId: { required: true } }), async (req, res) => {
  try {
    if (req.user.role !== 'student') return res.status(403).json({ success: false, message: 'Students only' });
    const { planId, referralCode, promoCode } = req.body;
    const plan = await SubscriptionPlan.findById(planId).lean();
    if (!plan) return res.status(404).json({ success: false, message: 'Plan not found' });

    let promo = null;
    let finalPrice = plan.price;
    if (promoCode) {
      const check = await checkPromo(promoCode, plan, req.user.id);
      if (!check.ok) return res.status(400).json({ success: false, message: check.message });
      promo = check.promo;
      finalPrice = check.finalPrice;
    }

    const promoFields = promo
      ? { promo: promo._id, promoCode: promo.code, originalAmount: plan.price, discountAmount: plan.price - finalPrice }
      : {};

    // ---- 100% discount: no gateway, activate immediately ----
    if (finalPrice === 0) {
      const payment = await Payment.create({
        student: req.user.id, purpose: 'subscription', plan: plan._id, amount: 0,
        gateway: 'razorpay', gatewayPaymentId: 'PROMO-FREE',
        status: 'success', invoiceNumber: makeInvoiceNumber(), ...promoFields,
      });
      const redeemed = await redeemPromo(promo._id, req.user.id, payment._id);
      if (!redeemed) {
        await Payment.findByIdAndDelete(payment._id);
        return res.status(400).json({ success: false, message: 'This promo code has been fully redeemed.' });
      }
      const subscription = await activateSubscription(payment, plan);
      return res.json({ success: true, free: true, payment, plan, subscription, amount: 0 });
    }

    // ---- Normal paid flow ----
    const rzpOrder = await razorpay.orders.create({
      amount: finalPrice * 100, // paise
      currency: 'INR',
      receipt: makeInvoiceNumber(),
    });

    const payment = await Payment.create({
      student: req.user.id, purpose: 'subscription', plan: plan._id, amount: finalPrice,
      gateway: 'razorpay', gatewayOrderId: rzpOrder.id,
      status: 'created', invoiceNumber: rzpOrder.receipt, ...promoFields,
    });

    res.json({
      success: true, payment, plan,
      razorpayOrderId: rzpOrder.id,
      razorpayKeyId: process.env.RAZORPAY_KEY_ID,
      amount: rzpOrder.amount,
      currency: rzpOrder.currency,
    });

    if (referralCode) {
      const referrer = await Student.findOne({ referralCode });
      if (referrer) {
        await Referral.create({
          referringStudent: referrer._id, referralCode, referredStudent: req.user.id,
          type: 'subscription', status: 'pending',
        });
      }
    }
  } catch (err) {
    console.error('[Razorpay order.create failed - subscriptions/purchase]', err.error || err);
    res.status(500).json({
      success: false,
      message: err.error?.description || err.message || 'Payment gateway error',
    });
  }
});
app.post('/api/promo-codes/validate', async (req, res) => {
  try {
    let studentId;
    const header = req.headers.authorization || '';
    const token = header.startsWith('Bearer ') ? header.slice(7) : null;
    if (token) {
      try { studentId = jwt.verify(token, JWT_SECRET).id; } catch { /* guest */ }
    }

    const check = await checkPromo(req.body.code, null, studentId);
    if (!check.ok) return res.json({ success: true, valid: false, message: check.message });

    const p = check.promo;
    res.json({
      success: true,
      valid: true,
      code: p.code,
      discountType: p.discountType,
      discountValue: p.discountValue,
      maxDiscount: p.maxDiscount || 0,
      applicablePlans: p.applicablePlans.map(String),
      message: `Promo code ${p.code} applied.`,
    });
  } catch (err) {
    res.status(500).json({ success: false, valid: false, message: 'Could not validate promo code' });
  }
});




// Confirm payment (called after gateway success callback) -> activates subscription
app.post('/api/payments/verify', async (req, res) => {
  try {
    const { paymentId, razorpay_order_id, razorpay_payment_id, razorpay_signature } = req.body;

    const payment = await Payment.findById(paymentId);
    if (!payment) return res.status(404).json({ success: false, message: 'Payment not found' });
    if (payment.gatewayOrderId !== razorpay_order_id) {
      return res.status(400).json({ success: false, message: 'Payment verification failed' });
    }

    const expectedSignature = crypto
      .createHmac('sha256', process.env.RAZORPAY_KEY_SECRET)
      .update(razorpay_order_id + '|' + razorpay_payment_id)
      .digest('hex');
    if (expectedSignature !== razorpay_signature) {
      return res.status(400).json({ success: false, message: 'Payment verification failed' });
    }

    // Idempotent: a repeated call must not create a second subscription
    if (payment.status === 'success') return res.json({ success: true, payment });

    payment.status = 'success';
    payment.gatewayPaymentId = razorpay_payment_id;
    await payment.save();

    if (payment.promo) {
      const ok = await redeemPromo(payment.promo, payment.student, payment._id);
      if (!ok) console.warn('[Promo] limit reached during checkout race for payment', String(payment._id));
      // customer already paid, so the subscription is still activated
    }

    if (payment.purpose === 'subscription' && payment.plan) {
      const plan = await SubscriptionPlan.findById(payment.plan);
      const sub = await activateSubscription(payment, plan);
      return res.json({ success: true, payment, subscription: sub });
    }

    res.json({ success: true, payment });
  } catch (err) {
    res.status(500).json({ success: false, message: err.message });
  }
}); 


/* ---- Individual tool prices ---- */
app.get('/api/tool-prices', async (req, res) => {
  try {
    res.set('Cache-Control', 'no-store');
    res.json({ success: true, prices: await getToolPrices() });
  } catch (err) {
    res.status(500).json({ success: false, message: err.message });
  }
});

app.get('/api/admin/tool-prices', adminOnly, async (req, res) => {
  try {
    res.json({ success: true, prices: await getToolPrices() });
  } catch (err) {
    res.status(500).json({ success: false, message: err.message });
  }
});

app.put('/api/admin/tool-prices', adminOnly, async (req, res) => {
  try {
    const updates = {};
    for (const f of ['assessment', 'kcet', 'pgcet']) {
      if (req.body[f] === undefined) continue;
      const v = Math.round(Number(req.body[f]));
      if (!Number.isFinite(v) || v < 1) {
        return res.status(400).json({ success: false, message: f + ' price must be at least Rs 1' });
      }
      updates[f] = v;
    }
    await getToolPrices(); // make sure the document exists
    await ToolPrice.updateOne({ key: 'default' }, { $set: updates });
    res.json({ success: true, prices: await getToolPrices() });
  } catch (err) {
    res.status(500).json({ success: false, message: err.message });
  }
});

/* ---- Manage Promo Codes ---- */
app.get('/api/admin/promo-codes', adminOnly, async (req, res) => {
  const { page, limit, skip } = getPagination(req);
  const [codes, total] = await Promise.all([
    PromoCode.find().populate('applicablePlans', 'name').sort({ createdAt: -1 }).skip(skip).limit(limit).lean(),
    PromoCode.countDocuments(),
  ]);
  paginatedResponse(res, { data: codes, total, page, limit, extraKey: 'promoCodes' });
});

app.post('/api/admin/promo-codes', adminOnly, validate({
  code: { required: true, minLength: 3 },
  discountType: { required: true, enum: ['percent', 'flat'] },
  discountValue: { required: true, type: 'number', min: 0 },
}), async (req, res) => {
  try {
    const body = { ...req.body, code: String(req.body.code).trim().toUpperCase() };
    if (body.discountType === 'percent' && Number(body.discountValue) > 100) {
      return res.status(400).json({ success: false, message: 'Percent discount cannot exceed 100' });
    }
    const promo = await PromoCode.create(body);
    res.status(201).json({ success: true, promo });
  } catch (err) {
    const dup = err.code === 11000;
    res.status(dup ? 409 : 400).json({ success: false, message: dup ? 'That code already exists' : err.message });
  }
});

app.put('/api/admin/promo-codes/:id', adminOnly, async (req, res) => {
  const updates = { ...req.body };
  delete updates.usedCount;
  if (updates.code) updates.code = String(updates.code).trim().toUpperCase();
  const promo = await PromoCode.findByIdAndUpdate(req.params.id, updates, { new: true, runValidators: true });
  res.json({ success: true, promo });
});

app.delete('/api/admin/promo-codes/:id', adminOnly, async (req, res) => {
  await PromoCode.findByIdAndDelete(req.params.id);
  res.json({ success: true, message: 'Promo code deleted' });
});


/* ============================================================================
 *  BLOG (public + admin)
 * ==========================================================================*/
app.get('/api/blogs', cached('blogs', async (req, res) => {
  const { page, limit, skip } = getPagination(req);
  const filter = { isPublished: true };
  if (req.query.category) filter.category = req.query.category;
  const [posts, total] = await Promise.all([
    BlogPost.find(filter).select('-content').sort({ publishedAt: -1 }).skip(skip).limit(limit).lean(),
    BlogPost.countDocuments(filter),
  ]);
  res.set('Cache-Control', 'public, max-age=60');
  paginatedResponse(res, { data: posts, total, page, limit, extraKey: 'posts' });
}));

app.get('/api/blogs/:slug', cached('blog-post', async (req, res) => {
  const post = await BlogPost.findOne({ slug: req.params.slug, isPublished: true }).lean();
  if (!post) return res.status(404).json({ success: false, message: 'Post not found' });
  res.json({ success: true, post });
}));

/* ---- Admin ---- */
app.get('/api/admin/blogs', adminOnly, async (req, res) => {
  const { page, limit, skip } = getPagination(req);
  const filter = {};
  if (req.query.search) filter.title = { $regex: escapeRegex(String(req.query.search).slice(0, 60)), $options: 'i' };
  const [posts, total] = await Promise.all([
    BlogPost.find(filter).sort({ createdAt: -1 }).skip(skip).limit(limit).lean(),
    BlogPost.countDocuments(filter),
  ]);
  paginatedResponse(res, { data: posts, total, page, limit, extraKey: 'posts' });
});

// Upload an image to place INSIDE the article content - returns its URL
app.post('/api/admin/blogs/upload-image', adminOnly, (req, res) => {
  blogUpload.single('image')(req, res, (err) => {
    if (err) return res.status(400).json({ success: false, message: err.code === 'LIMIT_FILE_SIZE' ? 'Image must be 5 MB or smaller' : err.message });
    if (!req.file) return res.status(400).json({ success: false, message: 'No image received' });
    res.status(201).json({ success: true, url: '/uploads/' + req.file.filename });
  });
});

app.post('/api/admin/blogs', adminOnly, (req, res, next) => {
  blogUpload.single('coverImage')(req, res, (err) => err ? res.status(400).json({ success: false, message: err.message }) : next());
}, async (req, res) => {
  try {
    const { title, slug, excerpt, content, category, author, isPublished } = req.body;
    if (!String(title || '').trim()) return res.status(400).json({ success: false, message: 'Title is required' });
    const post = await BlogPost.create({
      title: String(title).trim(),
      slug: await uniqueBlogSlug(slug || title),
      excerpt: excerpt || '', content: content || '',
      category: category || '', author: author || 'MapMyCareer360 Team',
      isPublished: isPublished === 'true' || isPublished === true,
      coverImage: req.file ? '/uploads/' + req.file.filename : '',
    });
    cacheInvalidate('blog');
    res.status(201).json({ success: true, post });
  } catch (err) {
    res.status(400).json({ success: false, message: err.message });
  }
});

app.put('/api/admin/blogs/:id', adminOnly, (req, res, next) => {
  blogUpload.single('coverImage')(req, res, (err) => err ? res.status(400).json({ success: false, message: err.message }) : next());
}, async (req, res) => {
  try {
    const updates = {};
    ['title', 'excerpt', 'content', 'category', 'author'].forEach((k) => { if (req.body[k] !== undefined) updates[k] = req.body[k]; });
    if (req.body.isPublished !== undefined) updates.isPublished = req.body.isPublished === 'true' || req.body.isPublished === true;
    if (req.body.slug) updates.slug = await uniqueBlogSlug(req.body.slug, req.params.id);
    if (req.body.removeCover === 'true') updates.coverImage = '';
    if (req.file) updates.coverImage = '/uploads/' + req.file.filename;
    const post = await BlogPost.findByIdAndUpdate(req.params.id, updates, { new: true, runValidators: true });
    if (!post) return res.status(404).json({ success: false, message: 'Post not found' });
    cacheInvalidate('blog');
    res.json({ success: true, post });
  } catch (err) {
    res.status(400).json({ success: false, message: err.message });
  }
});

app.delete('/api/admin/blogs/:id', adminOnly, async (req, res) => {
  await BlogPost.findByIdAndDelete(req.params.id);
  cacheInvalidate('blog');
  res.json({ success: true, message: 'Post deleted' });
});



/* ============================================================================
 *  CAREER ASSESSMENT
 * ==========================================================================*/
app.get('/api/assessment/questions', authRequired, async (req, res) => {
  // Grouped by category so the frontend wizard can use these directly wherever
  // it currently falls back to its own local sample question banks.
  const docs = await AssessmentQuestion.find({ isActive: true }).lean();
  const shape = (q) => ({
    id: String(q._id),
    question: q.question,
    options: (q.options || []).map((o) => ({ label: o.label, weights: o.weights || {} })),
  });
  const interest = docs.filter((q) => q.category === 'interest').map(shape);
  const aptitude = docs.filter((q) => q.category === 'aptitude').map(shape);
  const personality = docs.filter((q) => q.category === 'personality').map(shape);
  const adaptive = docs.filter((q) => q.category === 'adaptive')
    .map((q) => ({ ...shape(q), adaptiveForField: q.adaptiveForField || '' }));
  res.json({ success: true, interest, aptitude, personality, adaptive });
});

/* ----------------------------------------------------------------------------
 *  CAREER DATABASE - public read endpoints (fields + values)
 *  Backs the "Career Database" advanced-plan feature. Admins manage these via
 *  /api/admin/career-fields and /api/admin/career-values further down; the
 *  frontend's local CAREER_DB/VALUES objects are just a fallback until these
 *  are populated (they're seeded with matching defaults on first launch).
 * --------------------------------------------------------------------------*/
app.get('/api/career-fields', cached('career-fields', async (req, res) => {
  const fields = await CareerField.find({ isActive: true }).lean();
  res.set('Cache-Control', 'public, max-age=120');
  res.json({ success: true, fields });
}));

app.get('/api/career-values', cached('career-values', async (req, res) => {
  const values = await CareerValue.find({ isActive: true }).lean();
  res.set('Cache-Control', 'public, max-age=120');
  res.json({ success: true, values });
}));

// Start assessment: checks if student has an active subscription (free access) or must pay first
/* ---- Education levels (public list for the assessment start screen) ---- */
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

app.get('/api/assessment/access', authRequired, async (req, res) => {
  if (req.user.role !== 'student') return res.status(403).json({ success: false, message: 'Students only' });
  const activeSub = await Subscription.findOne({ student: req.user.id, status: 'active', endDate: { $gte: new Date() } });
  res.json({ success: true, freeAccess: !!activeSub, assessmentFee: (await getToolPrices()).assessment });
});

app.post('/api/assessment/pay', authRequired, async (req, res) => {
  let assessmentFee = 199;
  try { assessmentFee = (await getToolPrices()).assessment; } catch (e) { /* fall back to default */ }
  try {
    const rzpOrder = await razorpay.orders.create({
      amount: assessmentFee * 100,
      currency: 'INR',
      receipt: makeInvoiceNumber(),
    });
    const payment = await Payment.create({
      student: req.user.id, purpose: 'assessment', amount: assessmentFee, gateway: 'razorpay',
      gatewayOrderId: rzpOrder.id, status: 'created', invoiceNumber: rzpOrder.receipt,
    });
    res.json({
      success: true, payment,
      razorpayOrderId: rzpOrder.id,
      razorpayKeyId: process.env.RAZORPAY_KEY_ID,
      amount: rzpOrder.amount,
      currency: rzpOrder.currency,
    });
  } catch (err) {
    // Razorpay SDK errors are nested - log the real cause, not just err.message
    console.error('[Razorpay order.create failed]', err.error || err);
    res.status(500).json({
      success: false,
      message: err.error?.description || err.message || 'Payment gateway error',
    });
  }
});

// Friendly "archetype" label from the top 1-2 scoring fields - purely cosmetic,
// makes the report feel personal rather than just a list of scores.
const ARCHETYPE_MAP = {
  'Engineering & Technology': 'The Builder', 'Medicine & Healthcare': 'The Healer',
  'Commerce & Business': 'The Strategist', 'Arts & Humanities': 'The Communicator',
  'Design & Creative Media': 'The Creator', 'Science & Research': 'The Explorer',
};
function archetypeFor(topField, secondField) {
  const top = ARCHETYPE_MAP[topField] || 'The All-Rounder';
  if (!secondField || secondField === topField) return top;
  const secondWord = (ARCHETYPE_MAP[secondField] || '').replace('The ', '');
  return secondWord ? `${top} with a touch of ${secondWord}` : top;
}

app.post('/api/assessment/submit', authRequired, async (req, res) => {
  try {
    if (req.user.role !== 'student') return res.status(403).json({ success: false, message: 'Students only' });
    const { studentInfo, academicProfile, careerValues, answers, paymentId, isFreeViaSubscription, educationLevel } = req.body;

    const levelDoc = await EducationLevel.findOne({ key: String(educationLevel || ''), isActive: true }).lean();
    if (!levelDoc) {
      return res.status(400).json({ success: false, message: 'Please select your current class before starting.' });
    }
    // answers: [{ questionId, selectedOptionIndex }] across all 4 sections combined

    if (!isFreeViaSubscription) {
      const payment = await Payment.findById(paymentId);
      if (!payment || payment.status !== 'success') {
        return res.status(402).json({ success: false, message: 'Payment required before submitting assessment' });
      }
    }

    const questionIds = (answers || []).map((a) => a.questionId).filter((id) => mongoose.isValidObjectId(id));
    const [questions, allValues] = await Promise.all([
      AssessmentQuestion.find({ _id: { $in: questionIds } }).lean(),
      CareerValue.find({ key: { $in: careerValues || [] } }).lean(),
    ]);

    // 1) Tally weighted scores per career field, and per section (for strengths/growth text)
    const scores = {};
    const sectionTotals = { interest: 0, aptitude: 0, personality: 0, adaptive: 0 };
    (answers || []).forEach((a) => {
      const q = questions.find((qq) => String(qq._id) === String(a.questionId));
      const opt = q?.options?.[a.selectedOptionIndex];
      if (!q || !opt) return;
      sectionTotals[q.category] = (sectionTotals[q.category] || 0) + 1;
      Object.entries(opt.weights || {}).forEach(([field, w]) => {
        scores[field] = (scores[field] || 0) + Number(w || 0);
      });
    });
    allValues.forEach((v) => {
      Object.entries(v.nudge || {}).forEach(([field, w]) => {
        scores[field] = (scores[field] || 0) + Number(w || 0);
      });
    });

    const ranked = Object.entries(scores).sort((a, b) => b[1] - a[1]);
    const topField = ranked[0]?.[0] || '';
    const secondField = ranked[1]?.[0] || '';
    const recommendedStreams = ranked.slice(0, 3).map(([field]) => field);

    // 2) Pull the matching CareerField docs for careers/courses/roadmap
    const [topDoc, secondDoc] = await Promise.all([
      topField ? CareerField.findOne({ name: topField, isActive: true }).lean() : null,
      secondField ? CareerField.findOne({ name: secondField, isActive: true }).lean() : null,
    ]);

    const top10Careers = [
      ...(topDoc?.careers || []),
      ...(secondDoc?.careers || []),
    ].slice(0, 10);
    const top3Careers = top10Careers.slice(0, 3);

    const strengths = [];
    const growthAreas = [];
    if (sectionTotals.aptitude >= 3) strengths.push('Strong logical & analytical reasoning');
    else growthAreas.push('Practice structured problem-solving to sharpen analytical thinking');
    if (sectionTotals.interest >= 3) strengths.push('Clear, well-formed interests to build a career around');
    if (sectionTotals.personality >= 3) strengths.push('Good self-awareness of working style and preferences');
    if (!topDoc) growthAreas.push('Explore a wider range of subjects to discover stronger interest signals');
    if (strengths.length === 0) strengths.push('A balanced, adaptable profile across multiple fields');

    const result = {
      archetype: archetypeFor(topField, secondField),
      topField,
      secondField,
      top10Careers,
      top3Careers,
      stream: topDoc?.stream || '',
      courses: topDoc?.courses || [],
      roadmap: topDoc?.roadmap || [],
      workStyle: topDoc?.workStyle || '',
      growth: topDoc?.growth || '',
      strengths,
      growthAreas,
      educationLevel: levelDoc.key,
      nextStep: buildNextStep(levelDoc, topField, secondField, topDoc, secondDoc, top10Careers),
    };

    const created = await AssessmentResult.create({
      student: req.user.id,
      studentInfo: studentInfo || {},
      academicProfile: academicProfile || {},
      careerValues: careerValues || [],
      scores,
      result,
      educationLevel: levelDoc.key,
      recommendedStreams,
      isFreeViaSubscription: !!isFreeViaSubscription,
      paymentId: paymentId || undefined,
    });

    res.status(201).json({ success: true, result: created });
  } catch (err) {
    res.status(500).json({ success: false, message: err.message });
  }
});

app.get('/api/assessment/results/:id', authRequired, async (req, res) => {
  const result = await AssessmentResult.findById(req.params.id);
  if (!result) return res.status(404).json({ success: false, message: 'Not found' });
  res.json({ success: true, result });
});

/* ============================================================================
 *  KCET PREDICTOR
 *  Gated: student must be logged in AND have an active subscription before
 *  results are returned - predictor form can be filled in freely, but
 *  clicking "Predict" for a logged-out/unsubscribed student returns 402 with
 *  a clear next step instead of leaking real cutoff data for free.
 * ==========================================================================*/

// Drives the predictor form's category/course/year dropdowns from whatever
// data has actually been uploaded - so the form can never again offer a
// category (like the old hardcoded "2A"/"SC"/"ST") that doesn't exist in
// the real KEA data and silently returns zero results.
app.get('/api/kcet-cutoffs/meta', cached('kcet-meta', async (req, res) => {
  const [categories, years, courseIds] = await Promise.all([
    KcetCutoff.distinct('category'),
    KcetCutoff.distinct('year'),
    KcetCutoff.distinct('course'),
  ]);
const courses = await Course.find({
  _id: { $in: courseIds },
  name: { $not: /Generated on|College:|Page\s+of/i },
}).select('name').sort({ name: 1 }).lean();

// de-duplicate identical names
const seen = new Set();
const uniqueCourses = courses.filter((c) => {
  const k = c.name.toLowerCase();
  if (seen.has(k)) return false;
  seen.add(k);
  return true;
});

res.json({
  success: true,
  categories: categories.sort(),
  years: years.sort((a, b) => b - a),
  courses: uniqueCourses.map((c) => ({ id: c._id, name: c.name })),
});
}));

app.post('/api/predictors/kcet', validate({
  name: { required: true, minLength: 2 },
  phone: { required: true, minLength: 8 },
  rank: { required: true, type: 'number', min: 1 },
  category: { required: true },
}), async (req, res) => {
  try {
    const { rank, category, is371J, course, year, name, phone, email, paymentId } = req.body;

    // optional auth - logged-in students get checked for an active subscription
    let studentId;
    const header = req.headers.authorization || '';
    const token = header.startsWith('Bearer ') ? header.slice(7) : null;
    if (token) {
      try { studentId = jwt.verify(token, JWT_SECRET).id; } catch { /* not logged in, still allow one-time */ }
    }

    let accessType = null;
    if (studentId) {
      const activeSub = await getActiveSubscription(studentId);
      if (activeSub) accessType = 'subscription';
    }
    if (!accessType && ALLOW_DEV_SKIP_PAYMENT && req.body.devSkipPayment) {
      accessType = 'dev-skip';
    }
    if (!accessType) {
      if (!paymentId) {
        return res.status(402).json({
          success: false,
          subscriptionRequired: true,
          oneTimeFee: (await getToolPrices()).kcet,
          message: 'Subscribe or pay a one-time fee to unlock KCET college predictions',
        });
      }
      const payment = await Payment.findById(paymentId);
      if (!payment || payment.status !== 'success' || payment.purpose !== 'predictor') {
        return res.status(402).json({ success: false, message: 'Payment not verified' });
      }
      accessType = 'one-time';
    }

    const filter = { category, cutoffRank: { $gte: Number(rank) } };
    if (year) filter.year = Number(year);
    if (course) filter.course = course;
    if (is371J) filter.is371J = true;

    const matches = await KcetCutoff.find(filter)
      .select('year category round cutoffRank is371J college course')
      .populate('college', 'name location type image ranking')
      .populate('course', 'name level durationYears')
      .sort({ cutoffRank: 1 })
      .limit(MAX_PREDICTOR_RESULTS)
      .lean();

    const withZone = matches.map((m) => {
      const diff = m.cutoffRank - Number(rank);
      let zone = 'Dream';
      if (diff > 3000) zone = 'Safe';
      else if (diff > 500) zone = 'Moderate';
      return { ...m, zone };
    });

    // always log the enquiry, regardless of access path
    await PredictorLead.create({
      name, phone, email: email || '', examType: 'kcet', rank, category, course: course || '',
      student: studentId, accessType, paymentId: accessType === 'one-time' ? paymentId : undefined,
      resultsShown: withZone.length,
    });

    res.json({
      success: true,
      inputRank: rank,
      safe: withZone.filter((m) => m.zone === 'Safe'),
      moderate: withZone.filter((m) => m.zone === 'Moderate'),
      dream: withZone.filter((m) => m.zone === 'Dream'),
    });
  } catch (err) {
    res.status(500).json({ success: false, message: err.message });
  }
});

/* ============================================================================
 *  PGCET PREDICTOR
 *  Same subscription gate as KCET above.
 * ==========================================================================*/
// app.post('/api/predictors/pgcet', authRequired, validate({
//   rank: { required: true, type: 'number', min: 1 },
//   category: { required: true },
// }), async (req, res) => {
//   try {
//     if (req.user.role !== 'student') return res.status(403).json({ success: false, message: 'Students only' });
//     const activeSub = await getActiveSubscription(req.user.id);
//     if (!activeSub) {
//       return res.status(402).json({
//         success: false,
//         subscriptionRequired: true,
//         message: 'Subscribe to unlock PGCET college predictions',
//       });
//     }

//     const { rank, category, course, collegeType, year } = req.body;

//     const filter = { category, cutoffRank: { $gte: Number(rank) } };
//     if (year) filter.year = Number(year);
//     if (course) filter.course = course;
//     if (collegeType) filter.collegeType = collegeType;

//     const matches = await PgcetCutoff.find(filter)
//       .select('year category collegeType cutoffRank college course')
//       .populate('college', 'name location type image ranking')
//       .populate('course', 'name level durationYears')
//       .sort({ cutoffRank: 1 })
//       .limit(MAX_PREDICTOR_RESULTS)
//       .lean();

//     const withZone = matches.map((m) => {
//       const diff = m.cutoffRank - Number(rank);
//       let zone = 'Dream';
//       if (diff > 2000) zone = 'Safe';
//       else if (diff > 300) zone = 'Moderate';
//       return { ...m, zone };
//     });

//     res.json({
//       success: true,
//       inputRank: rank,
//       safe: withZone.filter((m) => m.zone === 'Safe'),
//       moderate: withZone.filter((m) => m.zone === 'Moderate'),
//       dream: withZone.filter((m) => m.zone === 'Dream'),
//     });
//   } catch (err) {
//     res.status(500).json({ success: false, message: err.message });
//   }
// });


// Same "drive the form from real data" meta endpoint as KCET above.
app.get('/api/pgcet-cutoffs/meta', cached('pgcet-meta', async (req, res) => {
  const [categories, years, courseIds] = await Promise.all([
    PgcetCutoff.distinct('category'),
    PgcetCutoff.distinct('year'),
    PgcetCutoff.distinct('course'),
  ]);
  const courses = await Course.find({ _id: { $in: courseIds } }).select('name').sort({ name: 1 }).lean();
  res.set('Cache-Control', 'public, max-age=300');
  res.json({
    success: true,
    categories: categories.sort(),
    years: years.sort((a, b) => b - a),
    courses: courses.map((c) => ({ id: c._id, name: c.name })),
  });
}));

app.post('/api/predictors/pgcet', validate({
  name: { required: true, minLength: 2 },
  phone: { required: true, minLength: 8 },
  rank: { required: true, type: 'number', min: 1 },
  category: { required: true },
}), async (req, res) => {
  try {
    const { rank, category, is371J, course, year, collegeType, name, phone, email, paymentId } = req.body;

    // optional auth - logged-in students get checked for an active subscription
    let studentId;
    const header = req.headers.authorization || '';
    const token = header.startsWith('Bearer ') ? header.slice(7) : null;
    if (token) {
      try { studentId = jwt.verify(token, JWT_SECRET).id; } catch { /* not logged in, still allow one-time */ }
    }

    let accessType = null;
    if (studentId) {
      const activeSub = await getActiveSubscription(studentId);
      if (activeSub) accessType = 'subscription';
    }
    if (!accessType && ALLOW_DEV_SKIP_PAYMENT && req.body.devSkipPayment) {
      accessType = 'dev-skip';
    }
    if (!accessType) {
      if (!paymentId) {
        return res.status(402).json({
          success: false,
          subscriptionRequired: true,
          oneTimeFee: (await getToolPrices()).pgcet,
          message: 'Subscribe or pay a one-time fee to unlock PGCET college predictions',
        });
      }
      const payment = await Payment.findById(paymentId);
      if (!payment || payment.status !== 'success' || payment.purpose !== 'predictor') {
        return res.status(402).json({ success: false, message: 'Payment not verified' });
      }
      accessType = 'one-time';
    }

    const filter = { category, cutoffRank: { $gte: Number(rank) } };
    if (year) filter.year = Number(year);
    if (course) filter.course = course;
    if (is371J) filter.is371J = true;
    if (collegeType) filter.collegeType = collegeType;

    const matches = await PgcetCutoff.find(filter)
      .select('year category round cutoffRank is371J college course')
      .populate('college', 'name location type image ranking')
      .populate('course', 'name level durationYears')
      .sort({ cutoffRank: 1 })
      .limit(MAX_PREDICTOR_RESULTS)
      .lean();

    const withZone = matches.map((m) => {
      const diff = m.cutoffRank - Number(rank);
      let zone = 'Dream';
      if (diff > 3000) zone = 'Safe';
      else if (diff > 500) zone = 'Moderate';
      return { ...m, zone };
    });

    // always log the enquiry, regardless of access path
    await PredictorLead.create({
      name, phone, email: email || '', examType: 'pgcet', rank, category, course: course || '',
      student: studentId, accessType, paymentId: accessType === 'one-time' ? paymentId : undefined,
      resultsShown: withZone.length,
    });

    res.json({
      success: true,
      inputRank: rank,
      safe: withZone.filter((m) => m.zone === 'Safe'),
      moderate: withZone.filter((m) => m.zone === 'Moderate'),
      dream: withZone.filter((m) => m.zone === 'Dream'),
    });
  } catch (err) {
    res.status(500).json({ success: false, message: err.message });
  }
});

app.post('/api/predictors/pay', async (req, res) => {
  let predictorFee = PREDICTOR_ONE_TIME_FEE;
  try { predictorFee = (await getToolPrices())[req.body && req.body.examType === 'pgcet' ? 'pgcet' : 'kcet']; } catch (e) { /* fall back to default */ }
  try {
    const header = req.headers.authorization || '';
    const token = header.startsWith('Bearer ') ? header.slice(7) : null;
    let studentId;
    if (token) {
      try { studentId = jwt.verify(token, JWT_SECRET).id; } catch { /* guest checkout, fine */ }
    }

    const rzpOrder = await razorpay.orders.create({
      amount: predictorFee * 100,
      currency: 'INR',
      receipt: makeInvoiceNumber(),
    });

    const payment = await Payment.create({
      student: studentId, purpose: 'predictor', amount: predictorFee,
      gateway: 'razorpay', gatewayOrderId: rzpOrder.id, status: 'created', invoiceNumber: rzpOrder.receipt,
    });

    res.json({
      success: true, payment,
      razorpayOrderId: rzpOrder.id,
      razorpayKeyId: process.env.RAZORPAY_KEY_ID,
      amount: rzpOrder.amount,
      currency: rzpOrder.currency,
    });
  } catch (err) {
    // Razorpay SDK errors are nested - log the real cause, not just err.message
    console.error('[Razorpay order.create failed - predictors/pay]', err.error || err);
    res.status(500).json({
      success: false,
      message: err.error?.description || err.message || 'Payment gateway error',
    });
  }
});






/* ============================================================================
 *  COLLEGES / COURSES / COLLEGE COMPARE (public)
 * ==========================================================================*/
// Paginated + cached: colleges list can grow large, so never returned in full.
// Supports the filters the college hub page needs: text search, type,
// location, specialization and a minimum rating - all optional.
app.get('/api/colleges', cached('colleges', async (req, res) => {
  const { page, limit, skip } = getPagination(req);
  const filter = {};
  if (req.query.search) filter.name = { $regex: String(req.query.search).slice(0, 60), $options: 'i' };
  if (req.query.type) filter.type = req.query.type;
  if (req.query.location) filter.location = req.query.location;
  if (req.query.specialization) filter.specializations = { $regex: String(req.query.specialization).slice(0, 60), $options: 'i' };
  if (req.query.minRating) filter.rating = { $gte: Number(req.query.minRating) || 0 };

  const sortMap = {
    ranking: { ranking: 1 },
    'fees-asc': { 'fees.tuitionAnnual': 1 },
    'fees-desc': { 'fees.tuitionAnnual': -1 },
    rating: { rating: -1 },
    placement: { 'placements.highestPackage': -1 },
  };
  const sort = sortMap[req.query.sort] || { featured: -1, ranking: 1 };

  const [colleges, total] = await Promise.all([
    College.find(filter)
      .populate('coursesOffered', 'name level')
      .sort(sort)
      .skip(skip).limit(limit)
      .lean(),
    College.countDocuments(filter),
  ]);
  res.set('Cache-Control', 'public, max-age=60');
  paginatedResponse(res, { data: colleges, total, page, limit, extraKey: 'colleges' });
}));

// Lightweight endpoint that hands the hub page the distinct filter-chip
// values (locations, specializations) so it doesn't need to page through
// every college just to build its filter bar.
app.get('/api/colleges/meta/filters', cached('college-filters', async (req, res) => {
  const [locations, specializations, types] = await Promise.all([
    College.distinct('location'),
    College.distinct('specializations'),
    College.distinct('type'),
  ]);
  res.set('Cache-Control', 'public, max-age=300');
  res.json({
    success: true,
    locations: locations.filter(Boolean).sort(),
    specializations: specializations.filter(Boolean).sort(),
    types: types.filter(Boolean),
  });
}));

app.get('/api/colleges/:id', async (req, res) => {
  const college = await College.findById(req.params.id).populate('coursesOffered').lean();
  if (!college) return res.status(404).json({ success: false, message: 'Not found' });
  res.json({ success: true, college });
});

// Compare is capped to 4 colleges on the frontend, but enforce it server-side too.
// Highlights are generated in positive-only language for every college shown -
// we never say one college is "worse", only what each one is good for.
app.post('/api/colleges/compare', async (req, res) => {
  const collegeIds = Array.isArray(req.body.collegeIds) ? req.body.collegeIds.slice(0, 4) : [];
  if (!collegeIds.length) return res.status(400).json({ success: false, message: 'collegeIds is required' });
  const colleges = await College.find({ _id: { $in: collegeIds } }).populate('coursesOffered', 'name level').lean();

  const withHighlights = colleges.map((c) => {
    const highlights = [];
    if (c.ranking && c.ranking <= 20) highlights.push('🏆 Top-Ranked Institution');
    if (c.rating && c.rating >= 4.2) highlights.push('⭐ Highly Rated by Students');
    if (c.placements?.highestPackage >= 10) highlights.push('💼 Strong Placement Record');
    if ((c.fees?.tuitionAnnual || c.fees?.annual) && (c.fees.tuitionAnnual || c.fees.annual) <= 100000) highlights.push('💰 Great Value for Money');
    if ((c.accreditations || []).length >= 2) highlights.push('🎖️ Well Accredited');
    if ((c.coursesOffered || []).length >= 3) highlights.push('📚 Wide Range of Courses');
    if ((c.specializations || []).length >= 3) highlights.push('🎯 Diverse Specializations');
    if (c.hostel?.available) highlights.push('🏠 On-Campus Hostel');
    if ((c.facilities || []).length >= 3) highlights.push('🏫 Well-Equipped Campus');
    if (c.type === 'Government' || c.type === 'Government-Aided') highlights.push('🏛️ Government-Backed Trust');
    if (!highlights.length) highlights.push('✅ Solid All-Round Choice');
    return { ...c, highlights };
  });

  res.json({ success: true, colleges: withHighlights });
});

app.get('/api/courses', cached('courses', async (req, res) => {
  const courses = await Course.find().select('name level durationYears').limit(500).lean();
  res.set('Cache-Control', 'public, max-age=300');
  res.json({ success: true, courses });
}));

/* ============================================================================
 *  COLLEGE INTEREST LEAD CAPTURE
 *  Frontend shows a short form (name/phone/email) before revealing the
 *  compare table or a college's full detail card. This captures which
 *  college(s) each visitor is interested in for the admin to follow up.
 *  Not tied to auth - works for logged-out visitors too, but attaches the
 *  student record automatically if they happen to be logged in.
 * ==========================================================================*/
app.post('/api/college-interest', validate({
  name: { required: true, minLength: 2 },
  phone: { required: true, minLength: 8 },
}), async (req, res) => {
  const { name, phone, email, collegeIds, context } = req.body;
  const header = req.headers.authorization || '';
  const token = header.startsWith('Bearer ') ? header.slice(7) : null;
  let studentId;
  if (token) {
    try { studentId = jwt.verify(token, JWT_SECRET).id; } catch { /* not logged in / invalid - fine, still capture the lead */ }
  }
  // collegeIds can include demo/mock IDs (e.g. "mock-rvce") when the public
  // pages are showing fallback sample data because no real colleges have
  // been added yet - filter those out instead of letting a bad ObjectId
  // crash the whole lead submission. The lead itself is still captured.
  const validCollegeIds = (Array.isArray(collegeIds) ? collegeIds : [])
    .filter((id) => mongoose.isValidObjectId(id))
    .slice(0, 4);
  const entry = await CollegeInterest.create({
    name, phone, email: email || '', student: studentId,
    colleges: validCollegeIds,
    context: context === 'view' ? 'view' : 'compare',
  });
  res.status(201).json({ success: true, message: 'Thanks! Here are your results.', interestId: entry._id });
});

/* ============================================================================
 *  REFERRAL SYSTEM (Career Assessment / Subscription)
 * ==========================================================================*/
app.get('/api/referrals/my', authRequired, async (req, res) => {
  if (req.user.role !== 'student') return res.status(403).json({ success: false, message: 'Students only' });
  const student = await Student.findById(req.user.id);
  const referrals = await Referral.find({ referringStudent: req.user.id }).sort({ createdAt: -1 });
  res.json({ success: true, referralCode: student.referralCode, referrals, agreementAccepted: hasAcceptedCurrentTerms(student) });
});

app.post('/api/referrals/track', async (req, res) => {
  // Called when someone lands on a referral link, before they register
  const { referralCode, name, email, type } = req.body;
  const referrer = await Student.findOne({ referralCode });
  if (!referrer) return res.status(404).json({ success: false, message: 'Invalid referral code' });
  const ref = await Referral.create({
    referringStudent: referrer._id, referralCode, referredName: name, referredEmail: email,
    type: type || 'assessment', status: 'pending',
  });
  res.json({ success: true, referral: ref });
});

/* ============================================================================
 *  COLLEGE ADMISSION REFERRAL (separate, independent link, admin-managed)
 * ==========================================================================*/
app.get('/api/college-referral/:code', async (req, res) => {
  const ref = await CollegeReferral.findOne({ referralLinkCode: req.params.code }).populate('college');
  if (!ref) return res.status(404).json({ success: false, message: 'Referral link not found' });
  const payload = ref.toObject();
  if (ref.hideCollegeFromReferredView) delete payload.college; // hide college details from referred customer
  res.json({ success: true, referral: payload });
});

app.post('/api/college-referral/:code/enquire', async (req, res) => {
  const { name, phone, email, message } = req.body;
  const ref = await CollegeReferral.findOne({ referralLinkCode: req.params.code });
  if (!ref) return res.status(404).json({ success: false, message: 'Referral link not found' });
  ref.enquiries.push({ name, phone, email, message });
  await ref.save();
  res.status(201).json({ success: true, message: 'Enquiry submitted successfully' });
});

/* ============================================================================
 *  CONTACT US (public)
 * ==========================================================================*/
app.post('/api/contact', validate({
  name: { required: true, minLength: 2 },
  email: { required: true, type: 'email' },
  message: { required: true, minLength: 5 },
}), async (req, res) => {
  const { name, email, phone, message } = req.body;
  const msg = await ContactMessage.create({ name, email, phone, message });
  res.status(201).json({ success: true, message: 'Message received, we will get back to you soon.', data: msg });
});

/* ============================================================================
 *  PUBLIC HOME PAGE CONTENT (slider + pages)
 * ==========================================================================*/
app.get('/api/sliders', cached('sliders', async (req, res) => {
  const sliders = await Slider.find({ isActive: true }).sort({ order: 1 }).lean();
  res.set('Cache-Control', 'public, max-age=60');
  res.json({ success: true, sliders });
}));

app.get('/api/pages/:slug', cached('page', async (req, res) => {
  const page = await PageContent.findOne({ slug: req.params.slug }).lean();
  res.set('Cache-Control', 'public, max-age=120');
  res.json({ success: true, page: page || null });
}));

/* ============================================================================
 *  ADMIN AUTH
 * ==========================================================================*/
app.post('/api/admin/login', async (req, res) => {
  try {
    const { email, password } = req.body;
    const admin = await Admin.findOne({ email: (email || '').toLowerCase() });
    if (!admin) return res.status(401).json({ success: false, message: 'Invalid credentials' });
    const match = await bcrypt.compare(password, admin.password);
    if (!match) return res.status(401).json({ success: false, message: 'Invalid credentials' });
    const token = generateToken({ id: admin._id, role: 'admin' });
    res.json({ success: true, token, admin: { id: admin._id, name: admin.name, email: admin.email, role: admin.role } });
  } catch (err) {
    res.status(500).json({ success: false, message: err.message });
  }
});

/* ============================================================================
 *  ADMIN DASHBOARD (aggregated stats)
 * ==========================================================================*/
app.get('/api/admin/dashboard', adminOnly, async (req, res) => {
  const [studentCount, activeSubs, totalAssessments, totalRevenueAgg, pendingReferrals, openEnquiries] = await Promise.all([
    Student.countDocuments(),
    Subscription.countDocuments({ status: 'active', endDate: { $gte: new Date() } }),
    AssessmentResult.countDocuments(),
    Payment.aggregate([{ $match: { status: 'success' } }, { $group: { _id: null, total: { $sum: '$amount' } } }]),
    Referral.countDocuments({ status: 'pending' }),
    CollegeReferral.countDocuments({ status: 'open' }),
    Student.countDocuments({ 'kyc.status': 'pending' })
  ]);
  res.json({
    success: true,
    stats: {
      studentCount, activeSubscriptions: activeSubs, totalAssessments,
      totalRevenue: totalRevenueAgg[0]?.total || 0, pendingReferrals, openCollegeReferrals: openEnquiries,
    },
  });
});

/* ---- Manage Students ---- */
app.get('/api/admin/students', adminOnly, async (req, res) => {
  const { page, limit, skip } = getPagination(req);
  const filter = {};
  if (req.query.search) {
    const term = String(req.query.search).slice(0, 60);
    filter.$or = [
      { fullName: { $regex: term, $options: 'i' } },
      { email: { $regex: term, $options: 'i' } },
      { phone: { $regex: term, $options: 'i' } },
    ];
  }
  const [students, total] = await Promise.all([
    Student.find(filter)
      .select('-password -resetToken -resetTokenExpiry -resetCodeHash -resetCodeExpiry -resetCodeAttempts -resetCodeSentAt')
      .sort({ createdAt: -1 }).skip(skip).limit(limit).lean(),
    Student.countDocuments(filter),
  ]);
  paginatedResponse(res, { data: students, total, page, limit, extraKey: 'students' });
});
app.put('/api/admin/students/:id', adminOnly, async (req, res) => {
  const student = await Student.findByIdAndUpdate(req.params.id, req.body, { new: true }).select('-password');
  res.json({ success: true, student });
});
app.delete('/api/admin/students/:id', adminOnly, async (req, res) => {
  await Student.findByIdAndDelete(req.params.id);
  res.json({ success: true, message: 'Student removed' });
});

/* ---- Manage Subscription Plans + purchased subscriptions ---- */
app.get('/api/admin/subscription-plans', adminOnly, async (req, res) => {
  const plans = await SubscriptionPlan.find();
  res.json({ success: true, plans });
});
app.post('/api/admin/subscription-plans', adminOnly, async (req, res) => {
  const plan = await SubscriptionPlan.create(req.body);
  cacheInvalidate('subscription-plans');
  res.status(201).json({ success: true, plan });
});
app.put('/api/admin/subscription-plans/:id', adminOnly, async (req, res) => {
  const plan = await SubscriptionPlan.findByIdAndUpdate(req.params.id, req.body, { new: true });
  cacheInvalidate('subscription-plans');
  res.json({ success: true, plan });
});
app.delete('/api/admin/subscription-plans/:id', adminOnly, async (req, res) => {
  await SubscriptionPlan.findByIdAndDelete(req.params.id);
  cacheInvalidate('subscription-plans');
  res.json({ success: true, message: 'Plan deleted' });
});
app.get('/api/admin/subscriptions', adminOnly, async (req, res) => {
  const { page, limit, skip } = getPagination(req);
  const filter = {};
  if (req.query.status) filter.status = req.query.status;
  const [subs, total] = await Promise.all([
    Subscription.find(filter)
      .populate('student', 'fullName email').populate('plan', 'name price durationInDays')
      .sort({ createdAt: -1 }).skip(skip).limit(limit).lean(),
    Subscription.countDocuments(filter),
  ]);
  paginatedResponse(res, { data: subs, total, page, limit, extraKey: 'subscriptions' });
});

/* ---- Manage Career Assessments (question bank + results) ---- */
app.get('/api/admin/assessment-questions', adminOnly, async (req, res) => {
  const questions = await AssessmentQuestion.find();
  res.json({ success: true, questions });
});
app.post('/api/admin/assessment-questions', adminOnly, async (req, res) => {
  const question = await AssessmentQuestion.create(req.body);
  res.status(201).json({ success: true, question });
});
app.put('/api/admin/assessment-questions/:id', adminOnly, async (req, res) => {
  const question = await AssessmentQuestion.findByIdAndUpdate(req.params.id, req.body, { new: true });
  res.json({ success: true, question });
});
app.delete('/api/admin/assessment-questions/:id', adminOnly, async (req, res) => {
  await AssessmentQuestion.findByIdAndDelete(req.params.id);
  res.json({ success: true, message: 'Question deleted' });
});

// Bulk question upload via Excel/CSV, for admins who'd rather prep a
// spreadsheet than add questions one at a time. Expected columns (header
// row, case-insensitive, order doesn't matter):
//   Category, Question, AdaptiveForField,
//   Option1, Option1Weights, Option2, Option2Weights, Option3, Option3Weights, Option4, Option4Weights
// A "Weights" cell looks like:  Engineering & Technology:3, Science & Research:1
function parseWeightsCell(cell) {
  const weights = {};
  String(cell || '').split(',').forEach((pair) => {
    const [field, val] = pair.split(':');
    if (field && field.trim() && val !== undefined) weights[field.trim()] = Number(val.trim()) || 0;
  });
  return weights;
}
app.post('/api/admin/assessment-questions/upload-excel', adminOnly, upload.single('file'), async (req, res) => {
  try {
    if (!req.file) return res.status(400).json({ success: false, message: 'Excel file is required (field name: file)' });
    const rows = parseExcelRows(req.file.path);
    const validCategories = ['interest', 'aptitude', 'personality', 'adaptive'];
    const docs = [];
    const errors = [];
    rows.forEach((row, i) => {
      const category = String(row.category || '').trim().toLowerCase();
      const question = String(row.question || '').trim();
      if (!validCategories.includes(category) || !question) {
        errors.push(`Row ${i + 2}: missing/invalid category or question`);
        return;
      }
      const options = [];
      for (let n = 1; n <= 6; n += 1) {
        const label = row[`option${n}`];
        if (label && String(label).trim()) {
          options.push({ label: String(label).trim(), weights: parseWeightsCell(row[`option${n}weights`]) });
        }
      }
      if (options.length < 2) { errors.push(`Row ${i + 2}: needs at least 2 options`); return; }
      docs.push({ category, question, options, adaptiveForField: String(row.adaptiveforfield || '').trim() });
    });
    if (docs.length) await AssessmentQuestion.insertMany(docs);
    res.status(201).json({ success: true, imported: docs.length, skipped: errors.length, errors: errors.slice(0, 20) });
  } catch (err) {
    res.status(400).json({ success: false, message: 'Could not process file: ' + err.message });
  }
});
app.get('/api/admin/assessment-results', adminOnly, async (req, res) => {
  const { page, limit, skip } = getPagination(req);
  const [results, total] = await Promise.all([
    AssessmentResult.find()
      .select('-answers') // answers array can be large; omit from list view, fetch per-record if needed
      .populate('student', 'fullName email')
      .sort({ createdAt: -1 }).skip(skip).limit(limit).lean(),
    AssessmentResult.countDocuments(),
  ]);
  paginatedResponse(res, { data: results, total, page, limit, extraKey: 'results' });
});

/* ---- Manage Career Database (career fields + career values) ----
 * This is the "career map" behind every assessment report: each CareerField
 * carries the careers, courses and roadmap stages shown once a student's
 * answers point to it. Admins edit these directly - no code changes needed
 * to update the roadmap a student sees. */
app.get('/api/admin/career-fields', adminOnly, async (req, res) => {
  const fields = await CareerField.find().sort({ name: 1 }).lean();
  res.json({ success: true, fields });
});
app.post('/api/admin/career-fields', adminOnly, async (req, res) => {
  const field = await CareerField.create(req.body);
  cacheInvalidate('career-fields');
  res.status(201).json({ success: true, field });
});
app.put('/api/admin/career-fields/:id', adminOnly, async (req, res) => {
  const field = await CareerField.findByIdAndUpdate(req.params.id, req.body, { new: true, runValidators: true });
  cacheInvalidate('career-fields');
  res.json({ success: true, field });
});
app.delete('/api/admin/career-fields/:id', adminOnly, async (req, res) => {
  await CareerField.findByIdAndDelete(req.params.id);
  cacheInvalidate('career-fields');
  res.json({ success: true, message: 'Career field deleted' });
});

app.get('/api/admin/career-values', adminOnly, async (req, res) => {
  const values = await CareerValue.find().sort({ label: 1 }).lean();
  res.json({ success: true, values });
});
app.post('/api/admin/career-values', adminOnly, async (req, res) => {
  const value = await CareerValue.create(req.body);
  cacheInvalidate('career-values');
  res.status(201).json({ success: true, value });
});
app.put('/api/admin/career-values/:id', adminOnly, async (req, res) => {
  const value = await CareerValue.findByIdAndUpdate(req.params.id, req.body, { new: true, runValidators: true });
  cacheInvalidate('career-values');
  res.json({ success: true, value });
});
app.delete('/api/admin/career-values/:id', adminOnly, async (req, res) => {
  await CareerValue.findByIdAndDelete(req.params.id);
  cacheInvalidate('career-values');
  res.json({ success: true, message: 'Career value deleted' });
});

/* ---- Manage Payments & Transactions ---- */
app.get('/api/admin/payments', adminOnly, async (req, res) => {
  const { page, limit, skip } = getPagination(req);
  const filter = {};
  if (req.query.status) filter.status = req.query.status;
  if (req.query.purpose) filter.purpose = req.query.purpose;
  const [payments, total] = await Promise.all([
    Payment.find(filter).populate('student', 'fullName email')
      .sort({ createdAt: -1 }).skip(skip).limit(limit).lean(),
    Payment.countDocuments(filter),
  ]);
  paginatedResponse(res, { data: payments, total, page, limit, extraKey: 'payments' });
});

// Bulk cleanup - remove all abandoned/failed payment attempts
// NOTE: declared BEFORE '/:id' so a literal path is always matched first.
app.delete('/api/admin/payments/cleanup/stale', adminOnly, async (req, res) => {
  try {
    const result = await Payment.deleteMany({ status: { $in: ['created', 'failed'] } });
    res.json({ success: true, deletedCount: result.deletedCount });
  } catch (err) {
    console.error('[DELETE /admin/payments/cleanup/stale]', err);
    res.status(500).json({ success: false, message: err.message || 'Failed to clear stale records' });
  }
});
 
app.delete('/api/admin/payments/:id', adminOnly, async (req, res) => {
  try {
    const payment = await Payment.findById(req.params.id);
    if (!payment) return res.status(404).json({ success: false, message: 'Payment not found' });
    if (payment.status === 'success') {
      return res.status(400).json({ success: false, message: 'Cannot delete a successful payment record' });
    }
    await Payment.findByIdAndDelete(req.params.id);
    res.json({ success: true, message: 'Payment record removed' });
  } catch (err) {
    console.error('[DELETE /admin/payments/:id]', err);
    res.status(500).json({ success: false, message: err.message || 'Failed to delete payment' });
  }
});



/* ---- Manage Assessment/Subscription Referrals ---- */
app.get('/api/admin/referrals', adminOnly, async (req, res) => {
  const { page, limit, skip } = getPagination(req);
  const filter = {};
  if (req.query.type) filter.type = req.query.type;
  if (req.query.status) filter.status = req.query.status;
  const [referrals, total] = await Promise.all([
    Referral.find(filter).populate('referringStudent', 'fullName email referralCode')
      .sort({ createdAt: -1 }).skip(skip).limit(limit).lean(),
    Referral.countDocuments(filter),
  ]);
  paginatedResponse(res, { data: referrals, total, page, limit, extraKey: 'referrals' });
});

/* ---- College Interest Leads (from compare/view lead-capture form) ---- */
app.get('/api/admin/college-interest', adminOnly, async (req, res) => {
  const { page, limit, skip } = getPagination(req);
  const filter = {};
  if (req.query.status) filter.status = req.query.status;
  const [leads, total] = await Promise.all([
    CollegeInterest.find(filter)
      .populate('colleges', 'name location')
      .populate('student', 'fullName email')
      .sort({ createdAt: -1 }).skip(skip).limit(limit).lean(),
    CollegeInterest.countDocuments(filter),
  ]);
  paginatedResponse(res, { data: leads, total, page, limit, extraKey: 'leads' });
});
app.put('/api/admin/college-interest/:id', adminOnly, async (req, res) => {
  const lead = await CollegeInterest.findByIdAndUpdate(req.params.id, { status: req.body.status }, { new: true });
  res.json({ success: true, lead });
});

/* ============================================================================
 *  ADMIN: KYC VERIFICATION
 * ==========================================================================*/
function maskAccount(n) {
  const s = String(n || '');
  return s.length > 4 ? '•'.repeat(s.length - 4) + s.slice(-4) : s;
}
function docFlags(d = {}) {
  return { passbook: !!d.passbook, panCard: !!d.panCard, aadhaarCard: !!d.aadhaarCard };
}

// List: everyone who has submitted KYC. ?status=pending|verified|rejected|all, ?search=
app.get('/api/admin/kyc', adminOnly, async (req, res) => {
  const { page, limit, skip } = getPagination(req);
  const filter = {};
  if (['pending', 'verified', 'rejected'].includes(req.query.status)) filter['kyc.status'] = req.query.status;
  else filter['kyc.status'] = { $in: ['pending', 'verified', 'rejected'] };
  if (req.query.search) {
    const term = String(req.query.search).slice(0, 60);
    filter.$or = [
      { fullName: { $regex: term, $options: 'i' } },
      { email: { $regex: term, $options: 'i' } },
      { phone: { $regex: term, $options: 'i' } },
    ];
  }
  const [students, total, pending, verified, rejected] = await Promise.all([
    Student.find(filter)
      .select('fullName email phone kyc.status kyc.bankName kyc.accountNumber kyc.submittedAt kyc.documents')
      .sort({ 'kyc.submittedAt': -1 }).skip(skip).limit(limit).lean(),
    Student.countDocuments(filter),
    Student.countDocuments({ 'kyc.status': 'pending' }),
    Student.countDocuments({ 'kyc.status': 'verified' }),
    Student.countDocuments({ 'kyc.status': 'rejected' }),
  ]);
  res.json({
    success: true,
    students: students.map((s) => ({
      ...s,
      kyc: { ...s.kyc, accountNumber: maskAccount(s.kyc?.accountNumber), documents: docFlags(s.kyc?.documents) },
    })),
    counts: { pending, verified, rejected },
    pagination: { page, limit, total, totalPages: Math.max(1, Math.ceil(total / limit)) },
  });
});

// One submission, with full details (for the review window)
app.get('/api/admin/kyc/:id', adminOnly, async (req, res) => {
  if (!mongoose.isValidObjectId(req.params.id)) return res.status(400).json({ success: false, message: 'Invalid id' });
  const s = await Student.findById(req.params.id).select('fullName email phone kyc').lean();
  if (!s || !s.kyc || s.kyc.status === 'not_submitted') return res.status(404).json({ success: false, message: 'No KYC submission found' });
  res.json({ success: true, student: { ...s, kyc: { ...s.kyc, documents: docFlags(s.kyc.documents) } } });
});

// Stream one private document. Admin token required; never cached.
app.get('/api/admin/kyc/:id/document/:type', adminOnly, async (req, res) => {
  const { id, type } = req.params;
  if (!KYC_DOC_TYPES.includes(type) || !mongoose.isValidObjectId(id)) return res.status(400).json({ success: false, message: 'Invalid request' });
  const s = await Student.findById(id).select('kyc.documents').lean();
  const fileName = s?.kyc?.documents?.[type];
  if (!fileName) return res.status(404).json({ success: false, message: 'Document not uploaded' });
  const abs = path.join(kycDir, path.basename(fileName));
  if (!fs.existsSync(abs)) return res.status(404).json({ success: false, message: 'File missing on server' });
  res.set('Cache-Control', 'private, no-store');
  res.set('X-Content-Type-Options', 'nosniff');
  res.sendFile(abs);
});

// Verify or reject
app.put('/api/admin/kyc/:id', adminOnly, async (req, res) => {
  if (!mongoose.isValidObjectId(req.params.id)) return res.status(400).json({ success: false, message: 'Invalid id' });
  const { action, reason } = req.body;
  if (!['verify', 'reject'].includes(action)) return res.status(400).json({ success: false, message: 'action must be verify or reject' });
  if (action === 'reject' && !String(reason || '').trim()) {
    return res.status(400).json({ success: false, message: 'Please give a reason so the student knows what to fix' });
  }
  const s = await Student.findById(req.params.id).select('kyc').lean();
  if (!s || !s.kyc || s.kyc.status === 'not_submitted') return res.status(404).json({ success: false, message: 'No KYC submission found' });
  if (action === 'verify') {
    const d = s.kyc.documents || {};
    if (!KYC_DOC_TYPES.every((t) => d[t])) return res.status(400).json({ success: false, message: 'All three documents are needed before verifying' });
  }
  const student = await Student.findByIdAndUpdate(req.params.id, {
    $set: {
      'kyc.status': action === 'verify' ? 'verified' : 'rejected',
      'kyc.verifiedAt': action === 'verify' ? new Date() : null,
      'kyc.rejectionReason': action === 'verify' ? '' : String(reason).trim().slice(0, 300),
      'kyc.reviewedBy': req.user.id,
    },
  }, { new: true }).select('fullName kyc.status');
  res.json({ success: true, student });
});




/* ---- Manage College Admission Referrals ---- */
app.get('/api/admin/college-referrals', adminOnly, async (req, res) => {
  const { page, limit, skip } = getPagination(req);
  const filter = {};
  if (req.query.status) filter.status = req.query.status;
  const [refs, total] = await Promise.all([
    CollegeReferral.find(filter).populate('college', 'name location')
      .sort({ createdAt: -1 }).skip(skip).limit(limit).lean(),
    CollegeReferral.countDocuments(filter),
  ]);
  paginatedResponse(res, { data: refs, total, page, limit, extraKey: 'referrals' });
});
app.post('/api/admin/college-referrals', adminOnly, async (req, res) => {
  let code;
  do { code = 'CR' + Math.floor(100000 + Math.random() * 900000); } while (await CollegeReferral.findOne({ referralLinkCode: code }));
  const ref = await CollegeReferral.create({ ...req.body, referralLinkCode: code });
  res.status(201).json({ success: true, referral: ref });
});
app.put('/api/admin/college-referrals/:id', adminOnly, async (req, res) => {
  const ref = await CollegeReferral.findByIdAndUpdate(req.params.id, req.body, { new: true });
  res.json({ success: true, referral: ref });
});
app.delete('/api/admin/college-referrals/:id', adminOnly, async (req, res) => {
  await CollegeReferral.findByIdAndDelete(req.params.id);
  res.json({ success: true, message: 'College referral deleted' });
});

/* ============================================================================
 *  UPLOAD & MANAGE KCET / PGCET CUTOFF DATA
 *  Supports: paginated listing, manual add, and bulk Excel (.xlsx/.xls) upload.
 *  Excel columns expected (header row, case-insensitive):
 *    KCET:  Year | College | Course | Category | Round | CutoffRank | 371J (Y/N)
 *    PGCET: Year | College | Course | Category | CollegeType | CutoffRank
 *  College/Course are matched by name (case-insensitive) and auto-created if
 *  they don't exist yet, so admins don't have to pre-create every row's college.
 * ==========================================================================*/
app.get('/api/admin/kcet-cutoffs', adminOnly, async (req, res) => {
  const { page, limit, skip } = getPagination(req);
  const filter = {};
  if (req.query.year) filter.year = Number(req.query.year);
  if (req.query.category) filter.category = req.query.category;
  const [data, total] = await Promise.all([
    KcetCutoff.find(filter)
      .populate('college', 'name location').populate('course', 'name level')
      .sort({ createdAt: -1 }).skip(skip).limit(limit).lean(),
    KcetCutoff.countDocuments(filter),
  ]);
  paginatedResponse(res, { data, total, page, limit });
});
app.post('/api/admin/kcet-cutoffs', adminOnly, validate({
  year: { required: true, type: 'number' },
  category: { required: true },
  cutoffRank: { required: true, type: 'number', min: 1 },
}), async (req, res) => {
  // Accept college/course either as an ObjectId (from a dropdown) or a plain
  // name string (from the quick-add form) - resolve/auto-create by name either way.
  const body = { ...req.body };
  if ((body.college && !mongoose.isValidObjectId(body.college)) || (body.course && !mongoose.isValidObjectId(body.course))) {
    const { collegeMap, courseMap } = await resolveCollegeAndCourseIds([{ college: body.college, course: body.course }]);
    if (body.college && !mongoose.isValidObjectId(body.college)) body.college = collegeMap.get(String(body.college).toLowerCase());
    if (body.course && !mongoose.isValidObjectId(body.course)) body.course = courseMap.get(String(body.course).toLowerCase());
  }
  const record = await KcetCutoff.create(body);
  const populated = await KcetCutoff.findById(record._id).populate('college', 'name').populate('course', 'name').lean();
  res.status(201).json({ success: true, data: populated });
});
app.delete('/api/admin/kcet-cutoffs/:id', adminOnly, async (req, res) => {
  await KcetCutoff.findByIdAndDelete(req.params.id);
  res.json({ success: true, message: 'Record deleted' });
});
app.delete('/api/admin/kcet-cutoffs', adminOnly, async (req, res) => {
  // Bulk clear (e.g. before re-uploading a fresh year's Excel sheet)
  const filter = {};
  if (req.query.year) filter.year = Number(req.query.year);
  const result = await KcetCutoff.deleteMany(filter);
  res.json({ success: true, deletedCount: result.deletedCount });
});
app.post('/api/admin/kcet-cutoffs/upload-excel', adminOnly, upload.single('file'), async (req, res) => {
  try {
    if (!req.file) return res.status(400).json({ success: false, message: 'Excel file is required (field name: file)' });
    const rows = parseExcelRows(req.file.path);
    const result = await bulkUpsertCutoffRows(rows, 'kcet');
    res.status(201).json({ success: true, ...result });
  } catch (err) {
    res.status(400).json({ success: false, message: 'Could not process Excel file: ' + err.message });
  }
});

// Reads a real KEA cutoff PDF (like the official "1st Round KCET Allotment
// Cut-Off Ranks" publication) straight into the system - no manual
// spreadsheet re-typing needed. College/Course records are matched by name
// and auto-created, exactly like the Excel path above.
app.post('/api/admin/kcet-cutoffs/upload-pdf', adminOnly, upload.single('file'), async (req, res) => {
  try {
    if (!req.file) return res.status(400).json({ success: false, message: 'PDF file is required (field name: file)' });
    const text = extractPdfTextViaPoppler(req.file.path);
    const yearMatch = text.match(/UGCET-(\d{4})|CET-(\d{4})/i);
    const year = Number(req.body.year) || Number(yearMatch?.[1] || yearMatch?.[2]) || new Date().getFullYear();
    const round = req.body.round || 'Round 1';
    const parsedRows = parseKeaCutoffPdfText(text).map((r) => ({ ...r, year, round }));
    if (!parsedRows.length) {
      return res.status(400).json({ success: false, message: 'No cutoff rows could be read from this PDF. Make sure it is the KEA "College: ... / Course Name ..." table format.' });
    }
    const result = await bulkUpsertCutoffRows(parsedRows, 'kcet');
    res.status(201).json({ success: true, year, ...result });
  } catch (err) {
    res.status(400).json({ success: false, message: err.message });
  }
});

app.get('/api/admin/pgcet-cutoffs', adminOnly, async (req, res) => {
  const { page, limit, skip } = getPagination(req);
  const filter = {};
  if (req.query.year) filter.year = Number(req.query.year);
  if (req.query.category) filter.category = req.query.category;
  const [data, total] = await Promise.all([
    PgcetCutoff.find(filter)
      .populate('college', 'name location').populate('course', 'name level')
      .sort({ createdAt: -1 }).skip(skip).limit(limit).lean(),
    PgcetCutoff.countDocuments(filter),
  ]);
  paginatedResponse(res, { data, total, page, limit });
});
app.post('/api/admin/pgcet-cutoffs', adminOnly, validate({
  year: { required: true, type: 'number' },
  category: { required: true },
  cutoffRank: { required: true, type: 'number', min: 1 },
}), async (req, res) => {
  const body = { ...req.body };
  if ((body.college && !mongoose.isValidObjectId(body.college)) || (body.course && !mongoose.isValidObjectId(body.course))) {
    const { collegeMap, courseMap } = await resolveCollegeAndCourseIds([{ college: body.college, course: body.course }]);
    if (body.college && !mongoose.isValidObjectId(body.college)) body.college = collegeMap.get(String(body.college).toLowerCase());
    if (body.course && !mongoose.isValidObjectId(body.course)) body.course = courseMap.get(String(body.course).toLowerCase());
  }
  const record = await PgcetCutoff.create(body);
  const populated = await PgcetCutoff.findById(record._id).populate('college', 'name').populate('course', 'name').lean();
  res.status(201).json({ success: true, data: populated });
});
app.delete('/api/admin/pgcet-cutoffs/:id', adminOnly, async (req, res) => {
  await PgcetCutoff.findByIdAndDelete(req.params.id);
  res.json({ success: true, message: 'Record deleted' });
});
app.delete('/api/admin/pgcet-cutoffs', adminOnly, async (req, res) => {
  const filter = {};
  if (req.query.year) filter.year = Number(req.query.year);
  const result = await PgcetCutoff.deleteMany(filter);
  res.json({ success: true, deletedCount: result.deletedCount });
});
app.post('/api/admin/pgcet-cutoffs/upload-excel', adminOnly, upload.single('file'), async (req, res) => {
  try {
    if (!req.file) return res.status(400).json({ success: false, message: 'Excel file is required (field name: file)' });
    const rows = parseExcelRows(req.file.path);
    const result = await bulkUpsertCutoffRows(rows, 'pgcet');
    res.status(201).json({ success: true, ...result });
  } catch (err) {
    res.status(400).json({ success: false, message: 'Could not process Excel file: ' + err.message });
  }
});

// Same KEA-format PDF reader as the KCET route above, for PGCET cutoff publications.
app.post('/api/admin/pgcet-cutoffs/upload-pdf', adminOnly, upload.single('file'), async (req, res) => {
  try {
    if (!req.file) return res.status(400).json({ success: false, message: 'PDF file is required (field name: file)' });
    const text = extractPdfTextViaPoppler(req.file.path);
    const yearMatch = text.match(/PGCET-(\d{4})|CET-(\d{4})/i);
    const year = Number(req.body.year) || Number(yearMatch?.[1] || yearMatch?.[2]) || new Date().getFullYear();
    const parsedRows = parseKeaCutoffPdfText(text).map((r) => ({ ...r, year, collegetype: req.body.collegeType || 'Private' }));
    if (!parsedRows.length) {
      return res.status(400).json({ success: false, message: 'No cutoff rows could be read from this PDF. Make sure it is the KEA "College: ... / Course Name ..." table format.' });
    }
    const result = await bulkUpsertCutoffRows(parsedRows, 'pgcet');
    res.status(201).json({ success: true, year, ...result });
  } catch (err) {
    res.status(400).json({ success: false, message: err.message });
  }
});

app.get('/api/admin/predictor-leads', adminOnly, async (req, res) => {
  const { page, limit, skip } = getPagination(req);
  const filter = {};
  if (req.query.examType) filter.examType = req.query.examType; // 'kcet' | 'pgcet'
  if (req.query.accessType) filter.accessType = req.query.accessType;
  if (req.query.search) {
    const term = String(req.query.search).slice(0, 60);
    filter.$or = [
      { name: { $regex: term, $options: 'i' } },
      { phone: { $regex: term, $options: 'i' } },
      { email: { $regex: term, $options: 'i' } },
    ];
  }
  const [leads, total] = await Promise.all([
    PredictorLead.find(filter).populate('paymentId', 'amount status').sort({ createdAt: -1 }).skip(skip).limit(limit).lean(),
    PredictorLead.countDocuments(filter),
  ]);
  paginatedResponse(res, { data: leads, total, page, limit, extraKey: 'leads' });
});






/* ---- Manage Colleges ----
 * One admin form covers every field the hub/compare page and detail page
 * show: basic info, accreditation, specializations, fees, placements,
 * hostel (2/3/4 share), facilities, contact and media. The frontend sends
 * comma-separated lists for array fields and JSON strings for nested
 * objects (fees/placements/hostel/contact) inside a multipart form so the
 * logo/cover/gallery files can ride along in the same request. */
const collegeUpload = upload.fields([
  { name: 'image', maxCount: 1 },
  { name: 'logo', maxCount: 1 },
  { name: 'gallery', maxCount: 8 },
]);

function toList(value) {
  if (Array.isArray(value)) return value.map((v) => String(v).trim()).filter(Boolean);
  if (typeof value === 'string') return value.split(',').map((v) => v.trim()).filter(Boolean);
  return [];
}

function parseJSONField(value, fallback = {}) {
  if (!value) return fallback;
  if (typeof value === 'object') return value;
  try { return JSON.parse(value); } catch { return fallback; }
}

function buildCollegePayload(body, files) {
  const payload = {
    name: body.name,
    code: body.code || '',
    location: body.location || '',
    state: body.state || '',
    type: body.type || 'Private',
    establishedYear: body.establishedYear ? Number(body.establishedYear) : undefined,
    affiliatedUniversity: body.affiliatedUniversity || '',
    about: body.about || '',
    description: body.description || '',
    rating: body.rating ? Number(body.rating) : 0,
    ranking: body.ranking ? Number(body.ranking) : undefined,
    accreditations: toList(body.accreditations),
       specializations: toList(body.specializations),
    programs: body.programs !== undefined ? toList(body.programs) : undefined,
        area: body.area !== undefined ? body.area : undefined,
    courseTypes: body.courseTypes !== undefined ? toList(body.courseTypes) : undefined,
    facilities: toList(body.facilities),
    brochureUrl: body.brochureUrl || '',
    featured: body.featured === 'true' || body.featured === true,
    fees: parseJSONField(body.fees, {}),
    placements: parseJSONField(body.placements, {}),
    hostel: parseJSONField(body.hostel, {}),
    contact: parseJSONField(body.contact, {}),
  };
  if (body.coursesOffered) {
    payload.coursesOffered = typeof body.coursesOffered === 'string'
      ? body.coursesOffered.split(',').map((v) => v.trim()).filter(Boolean)
      : body.coursesOffered;
  }
  if (files?.image?.[0]) payload.image = '/uploads/' + files.image[0].filename;
  if (files?.logo?.[0]) payload.logo = '/uploads/' + files.logo[0].filename;
  if (files?.gallery?.length) payload.gallery = files.gallery.map((f) => '/uploads/' + f.filename);
  Object.keys(payload).forEach((k) => payload[k] === undefined && delete payload[k]);
  return payload;
}

app.post('/api/admin/colleges', adminOnly, collegeUpload, async (req, res) => {
  const payload = buildCollegePayload(req.body, req.files);
  const college = await College.create(payload);
  cacheInvalidate('colleges');
  cacheInvalidate('college-filters');
  res.status(201).json({ success: true, college });
});
app.put('/api/admin/colleges/:id', adminOnly, collegeUpload, async (req, res) => {
  const payload = buildCollegePayload(req.body, req.files);
  // Gallery uploads are additive (append new photos) unless the admin explicitly clears them.
  if (req.files?.gallery?.length && req.body.replaceGallery !== 'true') {
    const existing = await College.findById(req.params.id).select('gallery').lean();
    payload.gallery = [...(existing?.gallery || []), ...payload.gallery];
  }
  const college = await College.findByIdAndUpdate(req.params.id, payload, { new: true });
  cacheInvalidate('colleges');
  cacheInvalidate('college-filters');
  res.json({ success: true, college });
});
app.delete('/api/admin/colleges/:id', adminOnly, async (req, res) => {
  await College.findByIdAndDelete(req.params.id);
  cacheInvalidate('colleges');
  cacheInvalidate('college-filters');
  res.json({ success: true, message: 'College deleted' });
});

/* ============================================================================
 *  COLLEGES - BULK UPLOAD VIA EXCEL + DOWNLOADABLE TEMPLATE
 *  PASTE THIS BLOCK into server.js, directly AFTER the
 *  `app.delete('/api/admin/colleges/:id', ...)` route
 *  (i.e. just before the "/* ---- Manage Courses ---- *\/" section).
 *
 *  No new npm packages needed: `xlsx`, `multer`, `mongoose` and the helpers
 *  parseExcelRows / toList / cacheInvalidate already exist in server.js.
 * ==========================================================================*/

// Column order of the Excel template. `key` is the header text the admin sees.
// (parseExcelRows lower-cases headers and strips spaces, so "TuitionAnnual"
//  is read back as row.tuitionannual.)
const COLLEGE_TEMPLATE_COLUMNS = [
  { key: 'Name',                 required: true,  note: 'Full college name. Used to detect duplicates (case-insensitive).', sample: ['R V College of Engineering', 'Example Institute of Management'] },
  { key: 'Code',                 required: false, note: 'Short code, e.g. RVCE', sample: ['RVCE', 'EIM'] },
  { key: 'Location',             required: true,  note: 'City, e.g. Bengaluru', sample: ['Bengaluru', 'Bengaluru'] },
  { key: 'State',                required: false, note: 'State name', sample: ['Karnataka', 'Karnataka'] },
  { key: 'Type',                 required: false, note: 'One of: Government, Government-Aided, Private, Deemed, Autonomous (default Private)', sample: ['Autonomous', 'Private'] },
  { key: 'Area',                 required: false, note: 'Bangalore zone: North, South, East, West or Central (leave blank if outside Bangalore)', sample: ['South', 'North'] },
  { key: 'CourseTypes',          required: false, note: 'Comma separated: Full Time, Part Time, Online (default Full Time)', sample: ['Full Time', 'Full Time, Part Time'] },
  { key: 'EstablishedYear',      required: false, note: 'Number, e.g. 1963', sample: [1963, 2005] },
  { key: 'AffiliatedUniversity', required: false, note: 'University name', sample: ['VTU', 'Bangalore University'] },
  { key: 'Ranking',              required: false, note: 'Number (1 = best)', sample: [5, 40] },
  { key: 'Rating',               required: false, note: 'Number from 0 to 5', sample: [4.5, 4.1] },
  { key: 'Featured',             required: false, note: 'Yes / No - show as Top Pick', sample: ['Yes', 'No'] },
  { key: 'Description',          required: false, note: 'One-line summary shown on cards', sample: ['Top engineering college in Bengaluru', 'Well known management institute'] },
  { key: 'About',                required: false, note: 'Full description', sample: ['Long description of the college...', 'Long description of the college...'] },
  { key: 'Accreditations',       required: false, note: 'Comma separated', sample: ['NAAC A+, NBA, AICTE Approved', 'NAAC A, AICTE Approved'] },
  { key: 'Specializations',      required: false, note: 'Comma separated', sample: ['Computer Science, Electronics', 'Marketing, Finance, HR'] },
  { key: 'Programs',             required: false, note: 'Comma separated. Must match the program labels used in Manage Colleges (e.g. B.E., MBA, PGDM)', sample: ['B.E., M.Tech', 'MBA, PGDM'] },
  { key: 'Facilities',           required: false, note: 'Comma separated', sample: ['Library, Labs, Sports Complex, Wi-Fi Campus', 'Library, Wi-Fi Campus'] },
  { key: 'TuitionAnnual',        required: false, note: 'Rupees per year (number)', sample: [200000, 150000] },
  { key: 'TotalCourseFee',       required: false, note: 'Rupees for the full course (number)', sample: [800000, 300000] },
  { key: 'ApplicationFee',       required: false, note: 'Rupees (number)', sample: [1000, 500] },
  { key: 'HighestPackage',       required: false, note: 'LPA (number)', sample: [45, 18] },
  { key: 'AveragePackage',       required: false, note: 'LPA (number)', sample: [10, 7] },
  { key: 'PlacementPercentage',  required: false, note: '0 to 100', sample: [92, 80] },
  { key: 'TopRecruiters',        required: false, note: 'Comma separated', sample: ['TCS, Infosys, Amazon', 'Deloitte, KPMG'] },
  { key: 'HostelAvailable',      required: false, note: 'Yes / No', sample: ['Yes', 'No'] },
  { key: 'TwoShareAvailable',    required: false, note: 'Yes / No', sample: ['Yes', 'No'] },
  { key: 'TwoShareFees',         required: false, note: 'Rupees per year (number)', sample: [120000, ''] },
  { key: 'ThreeShareAvailable',  required: false, note: 'Yes / No', sample: ['Yes', 'No'] },
  { key: 'ThreeShareFees',       required: false, note: 'Rupees per year (number)', sample: [100000, ''] },
  { key: 'FourShareAvailable',   required: false, note: 'Yes / No', sample: ['No', 'No'] },
  { key: 'FourShareFees',        required: false, note: 'Rupees per year (number)', sample: ['', ''] },
  { key: 'Phone',                required: false, note: 'Contact phone', sample: ['080-12345678', '080-87654321'] },
  { key: 'Email',                required: false, note: 'Contact email', sample: ['info@example.edu', 'admissions@example.edu'] },
  { key: 'Website',              required: false, note: 'https://...', sample: ['https://www.example.edu', 'https://www.example.org'] },
  { key: 'BrochureUrl',          required: false, note: 'https://... or /uploads/...', sample: ['', ''] },
  { key: 'LogoFile',             required: false, note: 'Logo: an image file name you upload together with this Excel (e.g. rvce-logo.png) OR a full https:// link', sample: ['rvce-logo.png', ''] },
  { key: 'ImageFile',            required: false, note: 'Cover/banner photo: image file name (e.g. rvce-cover.jpg) OR a full https:// link', sample: ['rvce-cover.jpg', ''] },
  { key: 'GalleryFiles',         required: false, note: 'Gallery photos: comma separated image file names or https:// links. New photos are ADDED to the existing gallery', sample: ['rvce-1.jpg, rvce-2.jpg, rvce-3.jpg', ''] },
];

const COLLEGE_TYPES = ['Government', 'Government-Aided', 'Private', 'Deemed', 'Autonomous'];
const COLLEGE_AREAS = ['North', 'South', 'East', 'West', 'Central'];
const COLLEGE_COURSE_TYPES = ['Full Time', 'Part Time', 'Online'];

// ---- Download the template (.xlsx) ----
app.get('/api/admin/colleges/bulk/template', adminOnly, (req, res) => {
  try {
    const headers = COLLEGE_TEMPLATE_COLUMNS.map((c) => c.key);
    const aoa = [
      headers,
      COLLEGE_TEMPLATE_COLUMNS.map((c) => c.sample[0]),
      COLLEGE_TEMPLATE_COLUMNS.map((c) => c.sample[1]),
    ];
    // IMPORTANT: the data sheet must be FIRST - the importer reads the first sheet only.
    const dataSheet = XLSX.utils.aoa_to_sheet(aoa);
    dataSheet['!cols'] = headers.map((h) => ({ wch: Math.max(14, h.length + 4) }));

    const helpRows = [
      ['Column', 'Required?', 'What to enter'],
      ...COLLEGE_TEMPLATE_COLUMNS.map((c) => [c.key, c.required ? 'YES' : 'No', c.note]),
      [],
      ['HOW TO USE'],
      ['1. Fill the "Colleges" sheet - delete the two sample rows first (they are only examples).'],
      ['2. Keep the header row exactly as it is. Only Name and Location are mandatory.'],
      ['3. Lists (Accreditations, Programs, etc.) are comma separated inside one cell.'],
      ['4. Yes/No columns accept: Yes, No, Y, N, True, False, 1, 0.'],
      ['5. If a college with the same Name already exists it is UPDATED (only the cells you filled in change; blank cells never erase existing data) - or skipped, depending on the option you choose when uploading.'],
      ['6. IMAGES: in the upload window select all the image files at the same time as the Excel file, and type each file name in LogoFile / ImageFile / GalleryFiles (names must match exactly, e.g. rvce-logo.png). You may also paste a full https:// image link instead of a file name.'],
      ['7. Images: JPG, PNG, WEBP or GIF, max 5 MB each, up to 200 images per upload. Excel: max 20,000 rows and 5 MB.'],
    ];
    const helpSheet = XLSX.utils.aoa_to_sheet(helpRows);
    helpSheet['!cols'] = [{ wch: 24 }, { wch: 12 }, { wch: 110 }];

    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, dataSheet, 'Colleges');
    XLSX.utils.book_append_sheet(wb, helpSheet, 'Instructions');
    const buf = XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' });

    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    res.setHeader('Content-Disposition', 'attachment; filename="colleges-bulk-upload-template.xlsx"');
    res.send(buf);
  } catch (err) {
    console.error('[College template]', err);
    res.status(500).json({ success: false, message: 'Could not generate template: ' + err.message });
  }
});

// ---- helpers for the importer ----
const cellText = (v) => (v === undefined || v === null ? '' : String(v).trim());
const hasValue = (v) => cellText(v) !== '';

function cellBool(v) {
  const s = cellText(v).toLowerCase();
  if (['yes', 'y', 'true', '1'].includes(s)) return true;
  if (['no', 'n', 'false', '0'].includes(s)) return false;
  return null; // unrecognised
}
function pickEnum(v, allowed) {
  const s = cellText(v).toLowerCase();
  return allowed.find((a) => a.toLowerCase() === s) || null;
}

// Converts one normalized Excel row into a flat { 'dot.path': value } $set object.
// Only cells that actually contain something are included, so blank cells never wipe existing data.
// Returns { set, error }.
function buildCollegeSetFromRow(r, ctx = {}) {
  const set = {};
  const gallery = [];
  const warnings = [];
  const num = (v, label) => {
    const n = Number(cellText(v).replace(/,/g, ''));
    if (!Number.isFinite(n)) throw new Error(`${label} must be a number`);
    return n;
  };
  try {
    set.name = cellText(r.name);
    if (hasValue(r.code)) set.code = cellText(r.code);
    if (hasValue(r.location)) set.location = cellText(r.location);
    if (hasValue(r.state)) set.state = cellText(r.state);

    if (hasValue(r.type)) {
      const t = pickEnum(r.type, COLLEGE_TYPES);
      if (!t) throw new Error(`Type must be one of: ${COLLEGE_TYPES.join(', ')}`);
      set.type = t;
    }
    if (hasValue(r.area)) {
      const a = pickEnum(cellText(r.area).replace(/\s*bangalore\s*$/i, ''), COLLEGE_AREAS);
      if (!a) throw new Error(`Area must be one of: ${COLLEGE_AREAS.join(', ')}`);
      set.area = a;
    }
    if (hasValue(r.coursetypes)) {
      const list = toList(cellText(r.coursetypes)).map((x) => pickEnum(x, COLLEGE_COURSE_TYPES));
      if (!list.length || list.some((x) => !x)) throw new Error(`CourseTypes must be from: ${COLLEGE_COURSE_TYPES.join(', ')}`);
      set.courseTypes = [...new Set(list)];
    }
    if (hasValue(r.establishedyear)) set.establishedYear = num(r.establishedyear, 'EstablishedYear');
    if (hasValue(r.affiliateduniversity)) set.affiliatedUniversity = cellText(r.affiliateduniversity);
    if (hasValue(r.ranking)) set.ranking = num(r.ranking, 'Ranking');
    if (hasValue(r.rating)) {
      const n = num(r.rating, 'Rating');
      if (n < 0 || n > 5) throw new Error('Rating must be between 0 and 5');
      set.rating = n;
    }
    if (hasValue(r.featured)) {
      const b = cellBool(r.featured);
      if (b === null) throw new Error('Featured must be Yes or No');
      set.featured = b;
    }
    if (hasValue(r.description)) set.description = cellText(r.description);
    if (hasValue(r.about)) set.about = cellText(r.about);
    if (hasValue(r.accreditations)) set.accreditations = toList(cellText(r.accreditations));
    if (hasValue(r.specializations)) set.specializations = toList(cellText(r.specializations));
    if (hasValue(r.programs)) set.programs = toList(cellText(r.programs));
    if (hasValue(r.facilities)) set.facilities = toList(cellText(r.facilities));

    if (hasValue(r.tuitionannual)) set['fees.tuitionAnnual'] = num(r.tuitionannual, 'TuitionAnnual');
    if (hasValue(r.totalcoursefee)) set['fees.totalCourse'] = num(r.totalcoursefee, 'TotalCourseFee');
    if (hasValue(r.applicationfee)) set['fees.applicationFee'] = num(r.applicationfee, 'ApplicationFee');

    if (hasValue(r.highestpackage)) set['placements.highestPackage'] = num(r.highestpackage, 'HighestPackage');
    if (hasValue(r.averagepackage)) set['placements.averagePackage'] = num(r.averagepackage, 'AveragePackage');
    if (hasValue(r.placementpercentage)) {
      const n = num(r.placementpercentage, 'PlacementPercentage');
      if (n < 0 || n > 100) throw new Error('PlacementPercentage must be between 0 and 100');
      set['placements.placementPercentage'] = n;
    }
    if (hasValue(r.toprecruiters)) set['placements.topRecruiters'] = toList(cellText(r.toprecruiters));

    const hostelFlag = (cell, path, label) => {
      if (!hasValue(cell)) return;
      const b = cellBool(cell);
      if (b === null) throw new Error(`${label} must be Yes or No`);
      set[path] = b;
    };
    hostelFlag(r.hostelavailable, 'hostel.available', 'HostelAvailable');
    hostelFlag(r.twoshareavailable, 'hostel.twoShare.available', 'TwoShareAvailable');
    hostelFlag(r.threeshareavailable, 'hostel.threeShare.available', 'ThreeShareAvailable');
    hostelFlag(r.fourshareavailable, 'hostel.fourShare.available', 'FourShareAvailable');
    if (hasValue(r.twosharefees)) set['hostel.twoShare.feesPerYear'] = num(r.twosharefees, 'TwoShareFees');
    if (hasValue(r.threesharefees)) set['hostel.threeShare.feesPerYear'] = num(r.threesharefees, 'ThreeShareFees');
    if (hasValue(r.foursharefees)) set['hostel.fourShare.feesPerYear'] = num(r.foursharefees, 'FourShareFees');
    // If any share type is ticked but HostelAvailable was left blank, hostel is obviously available
    if (set['hostel.available'] === undefined &&
        (set['hostel.twoShare.available'] || set['hostel.threeShare.available'] || set['hostel.fourShare.available'])) {
      set['hostel.available'] = true;
    }

    if (hasValue(r.phone)) set['contact.phone'] = cellText(r.phone);
    if (hasValue(r.email)) {
      if (!/^\S+@\S+\.\S+$/.test(cellText(r.email))) throw new Error('Email is not valid');
      set['contact.email'] = cellText(r.email);
    }
    if (hasValue(r.website)) set['contact.website'] = cellText(r.website);
    if (hasValue(r.brochureurl)) set.brochureUrl = cellText(r.brochureurl);

    // ---- images: uploaded file names or direct links ----
    const resolve = ctx.resolveImage || (() => null);
    const one = (cell, label) => {
      const ref = cellText(cell);
      const url = resolve(ref);
      if (url) return url;
      warnings.push(`${label} "${ref}" was not found among the uploaded images`);
      return null;
    };
    if (hasValue(r.logofile)) { const u = one(r.logofile, 'LogoFile'); if (u) set.logo = u; }
    if (hasValue(r.imagefile)) { const u = one(r.imagefile, 'ImageFile'); if (u) set.image = u; }
    if (hasValue(r.galleryfiles)) {
      toList(cellText(r.galleryfiles)).forEach((ref) => { const u = one(ref, 'GalleryFiles'); if (u) gallery.push(u); });
    }
  } catch (e) {
    return { set: null, gallery: [], warnings: [], error: e.message };
  }
  return { set, gallery, warnings, error: null };
}

// ---- Upload the filled template (+ optional image files) ----
// multipart: "file" = the Excel, "images" = any number of image files (matched by file name
// against the LogoFile / ImageFile / GalleryFiles columns), "duplicates" = 'update' | 'skip'
const bulkCollegeUpload = upload.fields([
  { name: 'file', maxCount: 1 },
  { name: 'images', maxCount: 200 },
]);
const IMAGE_EXTS = ['.jpg', '.jpeg', '.png', '.webp', '.gif'];

app.post('/api/admin/colleges/bulk-upload', adminOnly, (req, res, next) => {
  bulkCollegeUpload(req, res, (err) => {
    if (!err) return next();
    const message = err.code === 'LIMIT_FILE_SIZE' ? 'Each file must be 5 MB or smaller'
      : err.code === 'LIMIT_UNEXPECTED_FILE' ? 'Too many files (max 200 images)' : err.message;
    res.status(400).json({ success: false, message });
  });
}, async (req, res) => {
  const excel = req.files?.file?.[0];
  const imageFiles = req.files?.images || [];
  const removeAllImages = () => imageFiles.forEach((f) => fs.unlink(f.path, () => {}));
  try {
    if (!excel) { removeAllImages(); return res.status(400).json({ success: false, message: 'Excel file is required (field name: file)' }); }
    const ext = path.extname(excel.originalname || '').toLowerCase();
    if (!['.xlsx', '.xls', '.csv'].includes(ext)) {
      fs.unlink(excel.path, () => {}); removeAllImages();
      return res.status(400).json({ success: false, message: 'Please upload an .xlsx, .xls or .csv file' });
    }
    const duplicates = req.body.duplicates === 'skip' ? 'skip' : 'update';

    // Keep only real images; index them by original file name (with and without extension)
    const imageByName = new Map();
    const usedStored = new Set();
    imageFiles.forEach((f) => {
      const e = path.extname(f.originalname || '').toLowerCase();
      if (!IMAGE_EXTS.includes(e)) { fs.unlink(f.path, () => {}); return; }
      const base = path.basename(f.originalname).toLowerCase();
      imageByName.set(base, f);
      const noExt = base.slice(0, base.length - e.length);
      if (!imageByName.has(noExt)) imageByName.set(noExt, f);
    });
    const resolveImage = (ref) => {
      const v = String(ref || '').trim();
      if (!v) return null;
      if (/^https?:\/\//i.test(v) || v.startsWith('/')) return v; // direct link / existing path
      const f = imageByName.get(path.basename(v).toLowerCase());
      if (!f) return null;
      usedStored.add(f.filename);
      return '/uploads/' + f.filename;
    };

    const rows = parseExcelRows(excel.path); // also deletes the temp Excel file
    if (!rows.length) { removeAllImages(); return res.status(400).json({ success: false, message: 'The sheet has no data rows' }); }

    const existing = await College.find().select('_id name').lean();
    const byName = new Map(existing.map((c) => [String(c.name).trim().toLowerCase(), c._id]));

    const ops = [];
    const errors = [];
    const warnings = [];
    const seenInFile = new Set();
    let created = 0;
    let updated = 0;
    let skipped = 0;

    rows.forEach((r, i) => {
      const line = i + 2;
      if (Object.values(r).every((v) => !hasValue(v))) return;

      const name = cellText(r.name);
      if (!name) { errors.push(`Row ${line}: Name is required`); return; }
      const key = name.toLowerCase();
      if (seenInFile.has(key)) { errors.push(`Row ${line}: "${name}" appears more than once in this file - skipped`); return; }
      seenInFile.add(key);

      const existingId = byName.get(key);
      if (existingId && duplicates === 'skip') { skipped += 1; return; }
      if (!existingId && !hasValue(r.location)) { errors.push(`Row ${line} (${name}): Location is required for a new college`); return; }

      // resolveImage marks files as used even if the row later fails - fine, they get cleaned if unused
      const { set, gallery, warnings: rowWarnings, error } = buildCollegeSetFromRow(r, { resolveImage });
      if (error) { errors.push(`Row ${line} (${name}): ${error}`); return; }
      rowWarnings.forEach((w) => warnings.push(`Row ${line} (${name}): ${w}`));

      const update = { $set: set };
      if (gallery.length) update.$push = { gallery: { $each: gallery } };

      if (existingId) {
        delete set.name;
        ops.push({ updateOne: { filter: { _id: existingId }, update } });
        updated += 1;
      } else {
        if (set.courseTypes === undefined) set.courseTypes = ['Full Time'];
        ops.push({ updateOne: { filter: { _id: new mongoose.Types.ObjectId() }, update, upsert: true } });
        created += 1;
      }
    });

    if (ops.length) {
      try {
        await College.bulkWrite(ops, { ordered: false });
      } catch (err) {
        console.error('[College bulk upload] bulkWrite error', err.message);
        removeAllImages();
        return res.status(500).json({ success: false, message: 'Database error while saving: ' + err.message });
      }
      cacheInvalidate('colleges');
      cacheInvalidate('college-filters');
    }

    // delete uploaded images that no row referenced, and report them
    const unusedImages = [];
    new Set([...imageByName.values()]).forEach((f) => {
      if (!usedStored.has(f.filename)) { unusedImages.push(f.originalname); fs.unlink(f.path, () => {}); }
    });

    res.status(201).json({
      success: true,
      total: rows.length, created, updated, skipped,
      failed: errors.length,
      errors: errors.slice(0, 50),
      warnings: warnings.slice(0, 50),
      imagesUploaded: usedStored.size,
      unusedImages: unusedImages.slice(0, 50),
      message: `${created} added, ${updated} updated, ${skipped} skipped, ${errors.length} with errors.`,
    });
  } catch (err) {
    console.error('[College bulk upload]', err);
    removeAllImages();
    res.status(400).json({ success: false, message: 'Could not process file: ' + err.message });
  }
});

/* ---- Manage Courses ---- */
app.post('/api/admin/courses', adminOnly, async (req, res) => {
  const course = await Course.create(req.body);
  cacheInvalidate('courses');
  res.status(201).json({ success: true, course });
});
app.put('/api/admin/courses/:id', adminOnly, async (req, res) => {
  const course = await Course.findByIdAndUpdate(req.params.id, req.body, { new: true });
  cacheInvalidate('courses');
  res.json({ success: true, course });
});
app.delete('/api/admin/courses/:id', adminOnly, async (req, res) => {
  await Course.findByIdAndDelete(req.params.id);
  cacheInvalidate('courses');
  res.json({ success: true, message: 'Course deleted' });
});
app.delete('/api/admin/courses/cleanup/dirty', adminOnly, async (req, res) => {
  const result = await Course.deleteMany({ name: /Generated on|College:|Page\s+of/i });
  cacheInvalidate('kcet-meta');
  cacheInvalidate('pgcet-meta');
  res.json({ success: true, deletedCount: result.deletedCount });
});

/* ---- Manage Slider / Banners ---- */
app.post('/api/admin/sliders', adminOnly, upload.single('image'), async (req, res) => {
  const payload = { ...req.body };
  if (req.file) payload.image = '/uploads/' + req.file.filename;
  const slider = await Slider.create(payload);
  cacheInvalidate('sliders');
  res.status(201).json({ success: true, slider });
});
app.put('/api/admin/sliders/:id', adminOnly, upload.single('image'), async (req, res) => {
  const payload = { ...req.body };
  if (req.file) payload.image = '/uploads/' + req.file.filename;
  const slider = await Slider.findByIdAndUpdate(req.params.id, payload, { new: true });
  cacheInvalidate('sliders');
  res.json({ success: true, slider });
});
app.delete('/api/admin/sliders/:id', adminOnly, async (req, res) => {
  await Slider.findByIdAndDelete(req.params.id);
  cacheInvalidate('sliders');
  res.json({ success: true, message: 'Slide deleted' });
});

/* ---- Manage Website Pages & Content ---- */
app.get('/api/admin/pages', adminOnly, async (req, res) => {
  const pages = await PageContent.find();
  res.json({ success: true, pages });
});
app.put('/api/admin/pages/:slug', adminOnly, async (req, res) => {
  const page = await PageContent.findOneAndUpdate(
    { slug: req.params.slug }, { $set: req.body }, { new: true, upsert: true }
  );
  cacheInvalidate('page:');
  res.json({ success: true, page });
});

/* ---- Reports & Analytics ---- */
app.get('/api/admin/reports/summary', adminOnly, async (req, res) => {
  const [studentsByMonth, revenueByMonth, assessmentsByMonth] = await Promise.all([
    Student.aggregate([{ $group: { _id: { $dateToString: { format: '%Y-%m', date: '$createdAt' } }, count: { $sum: 1 } } }, { $sort: { _id: 1 } }]),
    Payment.aggregate([{ $match: { status: 'success' } }, { $group: { _id: { $dateToString: { format: '%Y-%m', date: '$createdAt' } }, total: { $sum: '$amount' } } }, { $sort: { _id: 1 } }]),
    AssessmentResult.aggregate([{ $group: { _id: { $dateToString: { format: '%Y-%m', date: '$createdAt' } }, count: { $sum: 1 } } }, { $sort: { _id: 1 } }]),
  ]);
  res.json({ success: true, studentsByMonth, revenueByMonth, assessmentsByMonth });
});

/* ---- Export Data (simple JSON export; swap to CSV lib if needed) ---- */
app.get('/api/admin/export/:collection', adminOnly, async (req, res) => {
  const map = { students: Student, payments: Payment, subscriptions: Subscription, assessments: AssessmentResult, colleges: College, referrals: Referral };
  const Model = map[req.params.collection];
  if (!Model) return res.status(400).json({ success: false, message: 'Unknown collection' });
  // Capped export - for very large datasets, use the paginated admin list endpoints
  // and export in batches instead of one unbounded dump.
  const data = await Model.find().sort({ createdAt: -1 }).limit(MAX_EXPORT_ROWS).lean();
  res.setHeader('Content-Disposition', `attachment; filename=${req.params.collection}.json`);
  res.json({ exportedCount: data.length, cappedAt: MAX_EXPORT_ROWS, data });
});

/* ---- Admin Profile & Settings ---- */
app.get('/api/admin/me', adminOnly, async (req, res) => {
  const admin = await Admin.findById(req.user.id).select('-password');
  res.json({ success: true, admin });
});
app.put('/api/admin/me', adminOnly, async (req, res) => {
  const updates = { ...req.body };
  if (updates.password) updates.password = await bcrypt.hash(updates.password, 10);
  const admin = await Admin.findByIdAndUpdate(req.user.id, updates, { new: true }).select('-password');
  res.json({ success: true, admin });
});

/* ---- Contact messages (admin view) ---- */
app.get('/api/admin/contact-messages', adminOnly, async (req, res) => {
  const { page, limit, skip } = getPagination(req);
  const filter = {};
  if (req.query.status) filter.status = req.query.status;
  const [messages, total] = await Promise.all([
    ContactMessage.find(filter).sort({ createdAt: -1 }).skip(skip).limit(limit).lean(),
    ContactMessage.countDocuments(filter),
  ]);
  paginatedResponse(res, { data: messages, total, page, limit, extraKey: 'messages' });
});
app.put('/api/admin/contact-messages/:id', adminOnly, async (req, res) => {
  const msg = await ContactMessage.findByIdAndUpdate(req.params.id, req.body, { new: true });
  res.json({ success: true, message: msg });
});


app.get('/api/reviews', cached('reviews', async (req, res) => {
  const limit = Math.min(Number(req.query.limit) || 12, 50);
  const filter = { status: 'approved' };
  if (req.query.source) filter.source = req.query.source;
 
  const [reviews, count, avgAgg] = await Promise.all([
    Review.find(filter)
      .select('displayName course city source rating review featured createdAt')
      .sort({ featured: -1, order: 1, createdAt: -1 })
      .limit(limit)
      .lean(),
    Review.countDocuments({ status: 'approved' }),
    Review.aggregate([
      { $match: { status: 'approved' } },
      { $group: { _id: null, avg: { $avg: '$rating' } } },
    ]),
  ]);
 
  res.set('Cache-Control', 'public, max-age=120');
  res.json({
    success: true,
    reviews: reviews.map((r) => ({
      id: String(r._id),
      name: r.displayName,
      course: [r.course, r.city].filter(Boolean).join(' · '),
      source: r.source === 'Other' ? '' : r.source,
      rating: r.rating,
      review: r.review,
      featured: !!r.featured,
    })),
    totalCount: count,
    averageRating: avgAgg[0]?.avg ? Number(avgAgg[0].avg.toFixed(1)) : null,
  });
}));
 
/* ---- Public: submit a review (goes to the moderation queue) ---- */
app.post('/api/reviews', validate({
  fullName: { required: true, minLength: 2 },
  rating: { required: true, type: 'number', min: 1 },
  review: { required: true, minLength: 15 },
}), async (req, res) => {
  try {
    const { fullName, email, phone, course, city, source, rating, review, consentToPublish } = req.body;
 
    if (consentToPublish !== true && consentToPublish !== 'true') {
      return res.status(400).json({
        success: false,
        message: 'We need your permission before we can publish your review.',
      });
    }
    if (Number(rating) < 1 || Number(rating) > 5) {
      return res.status(400).json({ success: false, message: 'Rating must be between 1 and 5' });
    }
    if (String(review).trim().length > 1000) {
      return res.status(400).json({ success: false, message: 'Please keep your review under 1000 characters' });
    }
 
    // Attach the student record if they happen to be logged in
    let studentId;
    const header = req.headers.authorization || '';
    const token = header.startsWith('Bearer ') ? header.slice(7) : null;
    if (token) {
      try { studentId = jwt.verify(token, JWT_SECRET).id; } catch { /* guest review, fine */ }
    }
 
    // Light anti-spam: one review per email or phone per 24h
    if (email || phone) {
      const recent = await Review.findOne({
        $or: [email ? { email: String(email).toLowerCase() } : null, phone ? { phone } : null].filter(Boolean),
        createdAt: { $gte: new Date(Date.now() - 24 * 60 * 60 * 1000) },
      }).select('_id').lean();
      if (recent) {
        return res.status(429).json({ success: false, message: 'Looks like you already sent us a review today — thank you!' });
      }
    }
 
    const validSources = ['KCET', 'PGCET', 'Assessment', 'Counselling', 'Colleges', 'Other'];
 
    const created = await Review.create({
      fullName: String(fullName).trim(),
      displayName: toDisplayName(fullName),
      email: email || '',
      phone: phone || '',
      course: (course || '').trim(),
      city: (city || '').trim(),
      source: validSources.includes(source) ? source : 'Other',
      rating: Number(rating),
      review: String(review).trim(),
      student: studentId,
      consentToPublish: true,
      consentAt: new Date(),
      status: 'pending',
    });
 
    res.status(201).json({
      success: true,
      message: 'Thank you! Your review has been sent for a quick check before it goes live.',
      reviewId: created._id,
    });
  } catch (err) {
    res.status(500).json({ success: false, message: err.message });
  }
});
 
/* ---- Admin: moderation queue ---- */
app.get('/api/admin/reviews', adminOnly, async (req, res) => {
  const { page, limit, skip } = getPagination(req);
  const filter = {};
  if (req.query.status) filter.status = req.query.status;
  if (req.query.source) filter.source = req.query.source;
  if (req.query.search) {
    const term = String(req.query.search).slice(0, 60);
    filter.$or = [
      { fullName: { $regex: term, $options: 'i' } },
      { email: { $regex: term, $options: 'i' } },
      { review: { $regex: term, $options: 'i' } },
    ];
  }
 
  const [reviews, total, pendingCount] = await Promise.all([
    Review.find(filter).populate('student', 'fullName email')
      .sort({ createdAt: -1 }).skip(skip).limit(limit).lean(),
    Review.countDocuments(filter),
    Review.countDocuments({ status: 'pending' }),
  ]);
 
  res.json({
    success: true,
    reviews,
    pendingCount,
    pagination: { page, limit, total, totalPages: Math.max(1, Math.ceil(total / limit)) },
  });
});
 
// Approve / reject / feature / reorder / edit the display name
app.put('/api/admin/reviews/:id', adminOnly, async (req, res) => {
  const allowed = ['status', 'featured', 'order', 'displayName', 'course', 'city', 'source', 'adminNote', 'review'];
  const updates = {};
  allowed.forEach((k) => { if (req.body[k] !== undefined) updates[k] = req.body[k]; });
  if (updates.status === 'approved') updates.approvedAt = new Date();
 
  // Only one featured review at a time — it's the big pull-quote slot.
  if (updates.featured === true || updates.featured === 'true') {
    await Review.updateMany({ _id: { $ne: req.params.id } }, { featured: false });
  }
 
  const review = await Review.findByIdAndUpdate(req.params.id, updates, { new: true });
  cacheInvalidate('reviews');
  res.json({ success: true, review });
});
 
app.delete('/api/admin/reviews/:id', adminOnly, async (req, res) => {
  await Review.findByIdAndDelete(req.params.id);
  cacheInvalidate('reviews');
  res.json({ success: true, message: 'Review deleted' });
});
 



/* ============================================================================
 *  REFERRAL NETWORK - STUDENT SIDE  (levels, wallet, trips, bank, video)
 * ==========================================================================*/
/* ---------------- Affiliate Program Terms & Conditions agreement ---------------- */
// Client-supplied wording. If the text changes, bump the version: students must then accept again.
const REFERRAL_TERMS_VERSION = '2.0';
const REFERRAL_TERMS = {
  "title": "MAP MY CAREER 360",
  "subtitle": "Affiliate Program – Terms & Conditions",
  "intro": "By registering for the Map My Career 360 Affiliate Program, you acknowledge that you have read, understood and agreed to the following terms and conditions.",
  "sections": [
    {
      "title": "About the Affiliate Program",
      "blocks": [
        {
          "p": "The Map My Career 360 Affiliate Program allows individuals to refer prospective students who may be interested in educational guidance, career counselling and admission-related services offered by the company."
        },
        {
          "p": "Affiliates may earn referral incentives for eligible and successfully completed admissions, subject to the terms of the program."
        }
      ]
    },
    {
      "title": "Eligibility",
      "blocks": [
        {
          "ul": [
            "Affiliates must be at least 18 years of age.",
            "All information submitted during registration must be accurate and genuine.",
            "Affiliates must provide valid contact and payment details when requested.",
            "Map My Career 360 reserves the right to approve or reject any affiliate application.",
            "Registration does not guarantee acceptance into the program or any income."
          ]
        }
      ]
    },
    {
      "title": "Referral and Lead Registration",
      "blocks": [
        {
          "ul": [
            "Each affiliate must use the referral link or other approved method provided by Map My Career 360.",
            "Only leads properly registered and attributed to the affiliate will be considered for referral incentives.",
            "Existing company leads, duplicate registrations, previously contacted prospects and independently generated company leads may not qualify.",
            "The company will verify the source and authenticity of every referral.",
            "In case of duplicate referrals or disputes, the company’s verified CRM records and lead-registration timestamps will be considered."
          ]
        }
      ]
    },
    {
      "title": "Affiliate Incentives and Earnings",
      "blocks": [
        {
          "ul": [
            "Affiliates will receive incentives only for eligible admissions successfully completed through their verified referrals.",
            "Incentives will be calculated according to the company’s officially published affiliate commission structure.",
            "The applicable referral incentive will depend on the eligible admission, the company’s actual commission received and the relevant incentive slab.",
            "The total referral benefit, including cash incentives and applicable rewards, will remain within the company’s maximum approved referral budget of the relevant company commission.",
            "Incentive slabs, eligibility requirements and reward conditions may be revised by the company with prior communication.",
            "No fixed income, minimum earnings or guaranteed number of admissions is promised."
          ]
        }
      ]
    },
    {
      "title": "Admission Slabs and Rewards",
      "blocks": [
        {
          "p": "The affiliate program may include the following performance levels:"
        },
        {
          "ul": [
            "1–25 eligible admissions: Incentive as per the applicable published slab.",
            "25 or more eligible admissions: Eligibility for the announced international trip reward, subject to verification and the applicable reward conditions."
          ]
        },
        {
          "p": "The trip reward is subject to the company’s confirmation, eligibility verification, travel conditions and the official reward announcement."
        },
        {
          "p": "The company reserves the right to verify all admissions before confirming any reward."
        }
      ]
    },
    {
      "title": "Conditions for an Eligible Admission",
      "blocks": [
        {
          "p": "An admission will be considered eligible only when:"
        },
        {
          "ul": [
            "The student has been successfully referred and attributed to the affiliate.",
            "The student has completed the applicable admission process.",
            "The required student payment has been received and successfully cleared.",
            "The admission has been verified by Map My Career 360.",
            "The admission has not been cancelled, withdrawn, refunded or found to be fraudulent."
          ]
        },
        {
          "p": "Admissions involving incomplete payments, false information, duplicate referrals or cancellations may be excluded from incentive calculations."
        }
      ]
    },
    {
      "title": "Incentive Payment and Processing",
      "blocks": [
        {
          "ul": [
            "Incentive payments will be processed only after the relevant admission and payment have been verified.",
            "Any applicable payment waiting period, student payment-completion requirement and validation period communicated by the company will apply.",
            "The affiliate must provide accurate bank account details.",
            "Incorrect payment details may delay incentive processing.",
            "Applicable taxes, TDS and statutory deductions may be made as required by law.",
            "The company may withhold disputed incentives until verification is completed."
          ]
        }
      ]
    },
    {
      "title": "Affiliate Responsibilities",
      "blocks": [
        {
          "p": "Affiliates agree to:"
        },
        {
          "ul": [
            "Share genuine information about Map My Career 360 and its services.",
            "Communicate professionally with prospective students and parents.",
            "Follow the company’s approved marketing guidelines.",
            "Provide accurate information about courses, colleges, fees, scholarships and admission opportunities.",
            "Obtain appropriate consent before sharing a prospective student’s personal information.",
            "Respect student privacy and maintain confidentiality.",
            "Avoid misleading advertisements, false claims or unethical promotional practices."
          ]
        }
      ]
    },
    {
      "title": "Prohibited Activities",
      "blocks": [
        {
          "p": "Affiliates must not:"
        },
        {
          "ul": [
            "Make false promises regarding guaranteed admissions, scholarships, placements, jobs or discounts.",
            "Misrepresent themselves as employees, official representatives or authorised counsellors of Map My Career 360 unless separately authorised.",
            "Collect student fees, admission payments or other money on behalf of the company without written authorisation.",
            "Use fake leads, duplicate registrations or fabricated student details.",
            "Share misleading advertisements or unauthorised promotional material.",
            "Use spam calls, bulk unsolicited messages or deceptive marketing practices.",
            "Misuse the company’s name, logo, brand identity or intellectual property.",
            "Promise commission, benefits or rewards to other people on behalf of the company without written approval."
          ]
        }
      ]
    },
    {
      "title": "No Employment or Partnership Relationship",
      "blocks": [
        {
          "ul": [
            "Participation in the affiliate program does not create an employer–employee, legal partnership, franchise, agency or joint venture relationship.",
            "Affiliates participate independently and are responsible for their own activities.",
            "Affiliates are not authorised to sign agreements, make commitments or create financial obligations on behalf of Map My Career 360.",
            "Affiliates are not entitled to employee benefits, fixed salaries, reimbursements or other employment-related benefits."
          ]
        }
      ]
    },
    {
      "title": "Student Information and Data Privacy",
      "blocks": [
        {
          "ul": [
            "Affiliates must share student information only with appropriate consent.",
            "Student contact details and personal information must not be sold, misused, disclosed or shared with unauthorised third parties.",
            "Affiliates must use student information only for the intended referral and counselling process.",
            "The company may process submitted information in accordance with its Privacy Policy and applicable data protection laws."
          ]
        }
      ]
    },
    {
      "title": "Suspension and Termination",
      "blocks": [
        {
          "p": "Map My Career 360 reserves the right to:"
        },
        {
          "ul": [
            "Suspend or terminate an affiliate account for violations of these terms.",
            "Reject fraudulent, duplicate or unauthorised referrals.",
            "Withhold incentives associated with disputed, fraudulent or ineligible admissions.",
            "Disqualify affiliates involved in misleading promotions or misuse of company information.",
            "Modify or discontinue the affiliate program in accordance with applicable law and appropriate communication."
          ]
        },
        {
          "p": "Any valid, verified and payable incentive accrued before termination will be reviewed and settled in accordance with these terms, subject to applicable deductions and unresolved disputes."
        }
      ]
    },
    {
      "title": "Changes to the Affiliate Program",
      "blocks": [
        {
          "p": "Map My Career 360 reserves the right to update the affiliate program, incentive slabs, eligibility conditions, promotional guidelines and rewards."
        },
        {
          "p": "Any material changes will be communicated through the website, registered email address, WhatsApp or other official communication channels."
        }
      ]
    },
    {
      "title": "Limitation of Responsibility",
      "blocks": [
        {
          "p": "Map My Career 360 shall not be responsible for:"
        },
        {
          "ul": [
            "An affiliate’s personal expenses or promotional costs.",
            "Any income expectation or financial commitment made by an affiliate.",
            "Incorrect information independently communicated by an affiliate.",
            "Delays arising from incomplete student payments, payment verification, banking issues or incorrect affiliate details.",
            "Any unauthorised promise or commitment made by an affiliate."
          ]
        }
      ]
    },
    {
      "title": "Governing Law and Disputes",
      "blocks": [
        {
          "p": "These terms shall be governed by the applicable laws of India. Any disputes arising from participation in the affiliate program shall be addressed through good-faith discussions. Subject to applicable law, the competent courts in Bengaluru, Karnataka shall have jurisdiction."
        }
      ]
    },
    {
      "title": "Acceptance and Declaration",
      "blocks": [
        {
          "p": "By selecting the acceptance checkbox and registering for the Map My Career 360 Affiliate Program, I confirm that:"
        },
        {
          "ul": [
            "I have read and understood the Terms & Conditions.",
            "I agree to follow the company’s affiliate policies and promotional guidelines.",
            "I understand that affiliate income is performance-based and not guaranteed.",
            "I understand that incentives are subject to successful admissions, payment verification and the company’s approved commission structure.",
            "I will not make false promises or misrepresent the company.",
            "I understand that violation of these terms may result in suspension or termination of my affiliate account."
          ]
        },
        {
          "p": "I voluntarily agree to participate in the Map My Career 360 Affiliate Program under the above Terms & Conditions."
        }
      ]
    }
  ],
  "declaration": {
    "heading": "Affiliate registration declaration",
    "terms": "I have read and agree to the Affiliate Program Terms & Conditions and Disclaimer.",
    "privacy": "I have read the Privacy Policy and consent to the processing of my registration information for this program."
  }
};

const escHtml = (t) => String(t).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');

function referralTermsEmailHtml(name, acceptedAt) {
  const first = escHtml(String(name || 'there').split(' ')[0]);
  const body = REFERRAL_TERMS.sections.map((sec, i) => {
    const blocks = sec.blocks.map((bl) => bl.p
      ? `<p style="margin:0 0 8px;">${escHtml(bl.p)}</p>`
      : `<ul style="margin:0 0 8px;padding-left:20px;">${bl.ul.map((x) => `<li style="margin:0 0 4px;">${escHtml(x)}</li>`).join('')}</ul>`).join('');
    return `<h4 style="margin:16px 0 6px;color:#1f2a3c;font-size:15px;">${i + 1}. ${escHtml(sec.title)}</h4>${blocks}`;
  }).join('');
  const d = REFERRAL_TERMS.declaration;
  return `
  <div style="background:#e7ecf3;padding:32px 16px;font-family:Arial,Helvetica,sans-serif;">
    <div style="max-width:600px;margin:0 auto;background:#ffffff;border-radius:20px;padding:30px 28px;">
      <h2 style="margin:0 0 4px;color:#1f2a3c;font-size:22px;">${escHtml(REFERRAL_TERMS.title)}</h2>
      <p style="margin:0 0 18px;color:#6b7a90;font-size:14px;">${escHtml(REFERRAL_TERMS.subtitle)} (v${REFERRAL_TERMS_VERSION})</p>
      <p style="color:#1f2a3c;font-size:15px;">Hi ${first}, thank you for registering for our Affiliate Program. This is your copy of the terms you accepted on <strong>${new Date(acceptedAt).toLocaleString('en-IN')}</strong>.</p>
      <div style="color:#1f2a3c;font-size:14px;line-height:1.55;">
        <p>${escHtml(REFERRAL_TERMS.intro)}</p>${body}
        <h4 style="margin:18px 0 6px;font-size:15px;">${escHtml(d.heading)}</h4>
        <p style="margin:0 0 4px;">&#9745; ${escHtml(d.terms)}</p>
        <p style="margin:0;">&#9745; ${escHtml(d.privacy)}</p>
      </div>
      <p style="color:#6b7a90;font-size:12px;margin-top:18px;">You can now share your referral link from the Refer &amp; Earn menu in your dashboard. Keep this email for your records.</p>
    </div>
  </div>`;
}

function referralTermsText(name, acceptedAt) {
  const lines = [`Hi ${name || ''},`, '', `You accepted the ${REFERRAL_TERMS.subtitle} (v${REFERRAL_TERMS_VERSION}) on ${new Date(acceptedAt).toLocaleString('en-IN')}.`, '', REFERRAL_TERMS.intro, ''];
  REFERRAL_TERMS.sections.forEach((sec, i) => {
    lines.push(`${i + 1}. ${sec.title}`);
    sec.blocks.forEach((bl) => { if (bl.p) lines.push(bl.p); else bl.ul.forEach((x) => lines.push(`  - ${x}`)); });
    lines.push('');
  });
  lines.push(REFERRAL_TERMS.declaration.heading, `[x] ${REFERRAL_TERMS.declaration.terms}`, `[x] ${REFERRAL_TERMS.declaration.privacy}`);
  return lines.join('\n');
}

async function sendReferralTermsCopy(student, acceptedAt) {
  if (!mailer) { console.log(`[Affiliate terms - SMTP not configured] ${student.email}`); return false; }
  const info = await mailer.sendMail({
    from: process.env.MAIL_FROM || process.env.SMTP_USER, to: student.email,
    subject: 'Your Map My Career 360 Affiliate Program Terms & Conditions',
    text: referralTermsText(student.fullName, acceptedAt), html: referralTermsEmailHtml(student.fullName, acceptedAt),
  });
  return !(info.rejected && info.rejected.length);
}

// accepted only counts if it is for the CURRENT version of the terms
const hasAcceptedCurrentTerms = (s) => !!(s?.referralAgreement?.accepted && s.referralAgreement.version === REFERRAL_TERMS_VERSION);

app.get('/api/referrals/agreement', authRequired, async (req, res) => {
  if (req.user.role !== 'student') return res.status(403).json({ success: false, message: 'Students only' });
  const s = await Student.findById(req.user.id).select('referralAgreement').lean();
  res.json({
    success: true, version: REFERRAL_TERMS_VERSION, terms: REFERRAL_TERMS,
    accepted: hasAcceptedCurrentTerms(s), acceptedAt: s?.referralAgreement?.acceptedAt || null,
  });
});

app.post('/api/referrals/agreement', authRequired, async (req, res) => {
  try {
    if (req.user.role !== 'student') return res.status(403).json({ success: false, message: 'Students only' });
    if (req.body.agree !== true) return res.status(400).json({ success: false, message: 'Please tick the box to agree to the Terms & Conditions and Disclaimer.' });
    if (req.body.privacyConsent !== true) return res.status(400).json({ success: false, message: 'Please tick the box to confirm you have read the Privacy Policy.' });
    const student = await Student.findById(req.user.id);
    if (!student) return res.status(404).json({ success: false, message: 'Not found' });
    if (hasAcceptedCurrentTerms(student)) return res.json({ success: true, accepted: true, alreadyAccepted: true });

    const acceptedAt = new Date();
    student.referralAgreement = {
      accepted: true, privacyConsent: true, version: REFERRAL_TERMS_VERSION, acceptedAt,
      ip: String(req.headers['x-forwarded-for'] || req.socket.remoteAddress || '').split(',')[0].trim(),
    };
    await student.save();

    let emailed = false;
    try {
      emailed = await sendReferralTermsCopy(student, acceptedAt);
      if (emailed) await Student.updateOne({ _id: student._id }, { 'referralAgreement.emailedAt': new Date() });
    } catch (e) { console.error('[Affiliate terms email failed]', e.message); }

    res.json({ success: true, accepted: true, emailed, email: student.email });
  } catch (err) {
    res.status(500).json({ success: false, message: err.message });
  }
});

app.get('/api/referrals/network', authRequired, async (req, res) => {
  try {
    if (req.user.role !== 'student') return res.status(403).json({ success: false, message: 'Students only' });
    const me = await Student.findById(req.user.id).lean();
    if (!me) return res.status(404).json({ success: false, message: 'Not found' });

    const settings = await getReferralSettings();
    const chain = await getReferralChain(me);
    const myLevel = chain.length;

    const lvl1 = await Student.find({ referredBy: me.referralCode })
      .select('fullName referralCode createdAt admission.status').sort({ createdAt: -1 }).limit(200).lean();
    const lvl2 = lvl1.length
      ? await Student.find({ referredBy: { $in: lvl1.map((s) => s.referralCode) } })
          .select('fullName referredBy createdAt admission.status').sort({ createdAt: -1 }).limit(500).lean()
      : [];

    const ids = [...lvl1, ...lvl2].map((s) => s._id);
    const [subbedIds, earnings, payouts] = await Promise.all([
      ids.length ? Subscription.distinct('student', { student: { $in: ids } }) : [],
      ReferralEarning.find({ beneficiary: me._id }).sort({ createdAt: -1 }).limit(300).lean(),
      ReferralPayout.find({ student: me._id }).sort({ createdAt: -1 }).limit(20).lean(),
    ]);
    const subbed = new Set(subbedIds.map(String));

    const earnedFrom = {};
    earnings.filter((e) => e.status !== 'cancelled').forEach((e) => {
      const k = String(e.sourceStudent);
      earnedFrom[k] = (earnedFrom[k] || 0) + e.amount;
    });
    const nameById = {};
    [...lvl1, ...lvl2].forEach((s) => { nameById[String(s._id)] = shortName(s.fullName); });

    const toNode = (s, level) => ({
      id: String(s._id), name: shortName(s.fullName), level,
      joinedAt: s.createdAt, subscribed: subbed.has(String(s._id)),
      admitted: s.admission?.status === 'admitted',
      earned: earnedFrom[String(s._id)] || 0,
    });
    const children1 = lvl1.map((s) => ({
      ...toNode(s, myLevel + 1),
      children: lvl2.filter((x) => x.referredBy === s.referralCode).map((x) => toNode(x, myLevel + 2)),
    }));

    const live = earnings.filter((e) => e.status !== 'cancelled');
    const sum = (st) => live.filter((e) => st.includes(e.status)).reduce((a, e) => a + e.amount, 0);
    const wallet = {
      totalEarned: sum(['approved', 'processing', 'paid']),
      available: sum(['approved']),
      processing: sum(['processing']),
      paid: sum(['paid']),
    };

    const directSubscribed = children1.filter((c) => c.subscribed).length;
    const k = me.kyc || {};

    res.json({
      success: true,
      me: { name: me.fullName, referralCode: me.referralCode, level: myLevel, referredBy: chain[0] ? shortName(chain[0].fullName) : '' },
      settings: {
        directAmount: settings.directAmount, overridePercent: settings.overridePercent, overrideLevel: settings.overrideLevel,
        resortTarget: settings.resortTarget, internationalTarget: settings.internationalTarget,
        videoUrl: settings.videoUrl, videoTitle: settings.videoTitle, videoDescription: settings.videoDescription,
      },
      tree: children1,
      levels: {
        self: { level: myLevel },
        l1: {
          level: myLevel + 1, joined: children1.length, subscribed: directSubscribed,
          admitted: children1.filter((c) => c.admitted).length,
          earned: live.filter((e) => e.level === myLevel + 1 && e.kind !== 'subscription_override').reduce((a, e) => a + e.amount, 0),
        },
        l2: {
          level: myLevel + 2, joined: lvl2.length, subscribed: lvl2.filter((s) => subbed.has(String(s._id))).length,
          admitted: lvl2.filter((s) => s.admission?.status === 'admitted').length,
          earned: live.filter((e) => e.kind === 'subscription_override').reduce((a, e) => a + e.amount, 0),
        },
      },
      wallet,
      earnings: earnings.slice(0, 50).map((e) => ({
        id: String(e._id), from: nameById[String(e.sourceStudent)] || 'Candidate', kind: e.kind, level: e.level,
        amount: e.amount, status: e.status, createdAt: e.createdAt,
      })),
      payouts: payouts.map((p) => ({ id: String(p._id), amount: p.amount, mode: p.mode, status: p.status, utr: p.utr, createdAt: p.createdAt })),
      trips: { directSubscribed, resortTarget: settings.resortTarget, internationalTarget: settings.internationalTarget },
      bank: {
        status: k.status || 'not_submitted', accountHolderName: k.accountHolderName || '', bankName: k.bankName || '',
        accountMasked: maskAccount(k.accountNumber), ifsc: k.ifsc || '', upiId: k.upiId || '',
      },
    });
  } catch (err) {
    console.error('[referral network]', err);
    res.status(500).json({ success: false, message: err.message });
  }
});

/* ============================================================================
 *  REFERRAL NETWORK - ADMIN  (admission, payouts via RazorpayX, settings)
 * ==========================================================================*/
app.get('/api/admin/referral-network/settings', adminOnly, async (req, res) => {
  res.json({ success: true, settings: await getReferralSettings() });
});

app.put('/api/admin/referral-network/settings', adminOnly, async (req, res) => {
  try {
    const num = ['directAmount', 'overridePercent', 'overrideLevel', 'admissionCommission', 'resortTarget', 'internationalTarget', 'minPayout'];
    const str = ['videoUrl', 'videoTitle', 'videoDescription'];
    const updates = {};
    for (const f of num) {
      if (req.body[f] === undefined) continue;
      const v = Number(req.body[f]);
      if (!Number.isFinite(v) || v < 0) return res.status(400).json({ success: false, message: `${f} must be a positive number` });
      updates[f] = v;
    }
    if (updates.overridePercent > 100) return res.status(400).json({ success: false, message: 'overridePercent cannot exceed 100' });
    str.forEach((f) => { if (req.body[f] !== undefined) updates[f] = String(req.body[f]).trim(); });
    if (updates.videoUrl && !/^https?:\/\//i.test(updates.videoUrl)) {
      return res.status(400).json({ success: false, message: 'Video link must start with http:// or https://' });
    }
    await getReferralSettings();
    const settings = await ReferralSettings.findOneAndUpdate({ key: 'default' }, updates, { new: true }).lean();
    res.json({ success: true, settings });
  } catch (err) {
    res.status(500).json({ success: false, message: err.message });
  }
});

app.get('/api/admin/referral-network/overview', adminOnly, async (req, res) => {
  try {
    const [totals, payableRaw, referredCount, admittedCount] = await Promise.all([
      ReferralEarning.aggregate([{ $match: { status: { $ne: 'cancelled' } } }, { $group: { _id: '$status', total: { $sum: '$amount' } } }]),
      ReferralEarning.aggregate([
        { $match: { status: 'approved' } },
        { $group: { _id: '$beneficiary', amount: { $sum: '$amount' }, count: { $sum: 1 } } },
        { $sort: { amount: -1 } }, { $limit: 200 },
      ]),
      Student.countDocuments({ referredBy: { $ne: '' } }),
      Student.countDocuments({ 'admission.status': 'admitted', referredBy: { $ne: '' } }),
    ]);
    const t = {}; totals.forEach((x) => { t[x._id] = x.total; });

    const students = await Student.find({ _id: { $in: payableRaw.map((p) => p._id) } })
      .select('fullName email phone kyc.status kyc.bankName kyc.accountNumber kyc.ifsc kyc.upiId kyc.accountHolderName').lean();
    const byId = {}; students.forEach((s) => { byId[String(s._id)] = s; });

    res.json({
      success: true,
      razorpayXConfigured: !!process.env.RAZORPAYX_ACCOUNT_NUMBER,
      totals: { pending: t.approved || 0, processing: t.processing || 0, paid: t.paid || 0 },
      referredCount, admittedCount,
      payable: payableRaw.map((p) => {
        const s = byId[String(p._id)] || {};
        return {
          studentId: String(p._id), name: s.fullName, email: s.email, phone: s.phone,
          amount: p.amount, count: p.count,
          kycStatus: s.kyc?.status || 'not_submitted', bankName: s.kyc?.bankName || '',
          accountMasked: maskAccount(s.kyc?.accountNumber), ifsc: s.kyc?.ifsc || '', hasUpi: !!s.kyc?.upiId,
        };
      }),
    });
  } catch (err) {
    res.status(500).json({ success: false, message: err.message });
  }
});

app.get('/api/admin/referral-network/earnings', adminOnly, async (req, res) => {
  const { page, limit, skip } = getPagination(req);
  const filter = {};
  if (req.query.status) filter.status = req.query.status;
  if (req.query.kind) filter.kind = req.query.kind;
  const [rows, total] = await Promise.all([
    ReferralEarning.find(filter).populate('beneficiary', 'fullName email').populate('sourceStudent', 'fullName email')
      .sort({ createdAt: -1 }).skip(skip).limit(limit).lean(),
    ReferralEarning.countDocuments(filter),
  ]);
  paginatedResponse(res, { data: rows, total, page, limit, extraKey: 'earnings' });
});

// Referred candidates + admission status (this is where admin marks admission)
app.get('/api/admin/referral-network/candidates', adminOnly, async (req, res) => {
  try {
    const { page, limit, skip } = getPagination(req);
    const filter = { referredBy: { $ne: '' } };
    if (req.query.admission === 'admitted') filter['admission.status'] = 'admitted';
    if (req.query.admission === 'not_admitted') filter['admission.status'] = { $ne: 'admitted' };
    if (req.query.search) {
      const rx = new RegExp(escapeRegex(String(req.query.search).slice(0, 60)), 'i');
      filter.$or = [{ fullName: rx }, { email: rx }, { phone: rx }];
    }
    const [students, total] = await Promise.all([
      Student.find(filter).select('fullName email phone referredBy createdAt admission').sort({ createdAt: -1 }).skip(skip).limit(limit).lean(),
      Student.countDocuments(filter),
    ]);
    const referrers = await Student.find({ referralCode: { $in: [...new Set(students.map((s) => s.referredBy))] } }).select('fullName referralCode').lean();
    const refByCode = {}; referrers.forEach((r) => { refByCode[r.referralCode] = r.fullName; });
    const subbed = new Set((await Subscription.distinct('student', { student: { $in: students.map((s) => s._id) } })).map(String));
    const data = students.map((s) => ({
      ...s, referrerName: refByCode[s.referredBy] || s.referredBy, subscribed: subbed.has(String(s._id)),
    }));
    paginatedResponse(res, { data, total, page, limit, extraKey: 'candidates' });
  } catch (err) {
    res.status(500).json({ success: false, message: err.message });
  }
});

app.put('/api/admin/referral-network/admission/:studentId', adminOnly, async (req, res) => {
  try {
    const student = await Student.findById(req.params.studentId);
    if (!student) return res.status(404).json({ success: false, message: 'Student not found' });
    const admitted = req.body.admitted !== false;

    if (admitted) {
      const commission = Number(req.body.commissionAmount);
      if (!Number.isFinite(commission) || commission < 0) return res.status(400).json({ success: false, message: 'Enter a valid commission amount' });
      student.admission = {
        status: 'admitted', college: String(req.body.college || '').trim(), course: String(req.body.course || '').trim(),
        admittedAt: req.body.admittedAt ? new Date(req.body.admittedAt) : new Date(),
        commissionAmount: commission, note: String(req.body.note || '').trim(), markedBy: req.user.id,
      };
      await student.save();
      const credited = await creditAdmissionCommission(student, commission, req.user.id);
      return res.json({ success: true, credited: !!credited, message: credited ? 'Admission saved and commission credited to the referrer.' : 'Admission saved. No commission credited (no referrer, zero amount, or already credited).' });
    }

    // un-mark: cancel the commission only if it has not been paid out yet
    const earning = await ReferralEarning.findOne({ sourceStudent: student._id, kind: 'admission' });
    if (earning && ['processing', 'paid'].includes(earning.status)) {
      return res.status(409).json({ success: false, message: 'Commission is already being paid / paid, so admission cannot be reverted.' });
    }
    if (earning) { earning.status = 'cancelled'; await earning.save(); }
    student.admission = { status: 'none', college: '', course: '', commissionAmount: 0, note: '' };
    await student.save();
    res.json({ success: true, message: 'Admission reverted and commission cancelled.' });
  } catch (err) {
    res.status(500).json({ success: false, message: err.message });
  }
});

app.get('/api/admin/referral-network/payouts', adminOnly, async (req, res) => {
  const { page, limit, skip } = getPagination(req);
  const [rows, total] = await Promise.all([
    ReferralPayout.find().populate('student', 'fullName email').sort({ createdAt: -1 }).skip(skip).limit(limit).lean(),
    ReferralPayout.countDocuments(),
  ]);
  paginatedResponse(res, { data: rows, total, page, limit, extraKey: 'payouts' });
});

/* ---- DISABLED FOR NOW (Razorpay payout, status sync and webhook) - client will enable Razorpay payouts in future.
   Code kept intentionally; remove this comment wrapper to re-enable. ----
// Pay a student's whole available balance through RazorpayX (NEFT / IMPS / UPI)
app.post('/api/admin/referral-network/payouts', adminOnly, async (req, res) => {
  let payout = null;
  let claimedIds = [];
  try {
    if (!process.env.RAZORPAYX_ACCOUNT_NUMBER) {
      return res.status(400).json({ success: false, message: 'RAZORPAYX_ACCOUNT_NUMBER is not set in the server .env - add your RazorpayX account number first.' });
    }
    const mode = String(req.body.mode || '').toUpperCase();
    if (!['NEFT', 'IMPS', 'UPI'].includes(mode)) return res.status(400).json({ success: false, message: 'Mode must be NEFT, IMPS or UPI' });

    const student = await Student.findById(req.body.studentId);
    if (!student) return res.status(404).json({ success: false, message: 'Student not found' });
    if (student.kyc?.status !== 'verified') return res.status(400).json({ success: false, message: 'KYC must be verified before paying out.' });
    if (mode === 'UPI' && !student.kyc?.upiId) return res.status(400).json({ success: false, message: 'This student has no UPI ID on file.' });

    const settings = await getReferralSettings();
    const earnings = await ReferralEarning.find({ beneficiary: student._id, status: 'approved' }).select('_id amount').lean();
    const total = earnings.reduce((a, e) => a + e.amount, 0);
    if (!earnings.length || total < Math.max(1, settings.minPayout)) {
      return res.status(400).json({ success: false, message: 'No payable balance (or below the minimum payout).' });
    }

    payout = await ReferralPayout.create({ student: student._id, amount: total, mode, initiatedBy: req.user.id, earningsCount: earnings.length });

    // Atomically claim these earnings so two admins can't pay the same money twice
    const claim = await ReferralEarning.updateMany(
      { _id: { $in: earnings.map((e) => e._id) }, status: 'approved' },
      { status: 'processing', payout: payout._id }
    );
    claimedIds = earnings.map((e) => e._id);
    if (claim.modifiedCount !== earnings.length) throw new Error('Balance changed while paying - please refresh and try again.');

    const fundAccountId = await ensureFundAccount(student.toObject(), mode);
    payout.razorpayFundAccountId = fundAccountId;

    const rzp = await rzpRequest('POST', '/payouts', {
      account_number: process.env.RAZORPAYX_ACCOUNT_NUMBER,
      fund_account_id: fundAccountId,
      amount: Math.round(total * 100),
      currency: 'INR', mode, purpose: 'payout',
      queue_if_low_balance: true,
      reference_id: String(payout._id),
      narration: 'MapMyCareer360 referral',
    }, { 'X-Payout-Idempotency': String(payout._id) });

    payout.razorpayPayoutId = rzp.id;
    await applyPayoutStatus(payout, rzp);
    res.json({ success: true, payout });
  } catch (err) {
    console.error('[RazorpayX payout failed]', err.data || err);
    if (payout) {
      // Only roll back if Razorpay never accepted the payout
      if (!payout.razorpayPayoutId) {
        await ReferralEarning.updateMany({ payout: payout._id, status: 'processing' }, { $set: { status: 'approved' }, $unset: { payout: 1 } });
        payout.status = 'failed'; payout.failureReason = err.message; await payout.save().catch(() => {});
      }
    }
    res.status(err.status && err.status < 500 ? 400 : 500).json({ success: false, message: err.message });
  }
});

app.post('/api/admin/referral-network/payouts/:id/sync', adminOnly, async (req, res) => {
  try {
    const payout = await ReferralPayout.findById(req.params.id);
    if (!payout || !payout.razorpayPayoutId) return res.status(404).json({ success: false, message: 'Payout not found' });
    const rzp = await rzpRequest('GET', `/payouts/${payout.razorpayPayoutId}`);
    await applyPayoutStatus(payout, rzp);
    res.json({ success: true, payout });
  } catch (err) {
    res.status(500).json({ success: false, message: err.message });
  }
});

// RazorpayX webhook: set the URL in Razorpay Dashboard -> Webhooks, events payout.processed / payout.failed / payout.reversed / payout.rejected
app.post('/api/webhooks/razorpayx', async (req, res) => {
  try {
    const secret = process.env.RAZORPAY_WEBHOOK_SECRET;
    if (!secret || !req.rawBody) return res.status(400).json({ success: false });
    const expected = crypto.createHmac('sha256', secret).update(req.rawBody).digest('hex');
    const given = String(req.headers['x-razorpay-signature'] || '');
    if (given.length !== expected.length || !crypto.timingSafeEqual(Buffer.from(given), Buffer.from(expected))) {
      return res.status(400).json({ success: false });
    }
    const entity = req.body?.payload?.payout?.entity;
    if (entity?.id) {
      const payout = await ReferralPayout.findOne({ razorpayPayoutId: entity.id });
      if (payout) await applyPayoutStatus(payout, entity);
    }
    res.json({ success: true });
  } catch (err) {
    console.error('[RazorpayX webhook]', err);
    res.status(500).json({ success: false });
  }
});
---- END DISABLED ---- */

/* ============================================================================
 *  GOOGLE REVIEWS - live from Google Places API (New)
 *  Needs GOOGLE_PLACES_API_KEY in .env. The business is found either by
 *  GOOGLE_PLACE_ID (if you have it) or automatically by name using
 *  GOOGLE_PLACE_QUERY (default "Mapmycareer360").
 *  If anything is missing / fails, the website falls back to sample reviews.
 *  Cached for 12 hours to keep Google billing near zero.
 * ==========================================================================*/
const GOOGLE_REVIEWS_TTL_MS = 12 * 60 * 60 * 1000;
let googleReviewsCache = { at: 0, data: null };
let resolvedPlaceId = '';

async function resolveGooglePlaceId(key) {
  if (process.env.GOOGLE_PLACE_ID) return process.env.GOOGLE_PLACE_ID;
  if (resolvedPlaceId) return resolvedPlaceId;
  const r = await fetch('https://places.googleapis.com/v1/places:searchText', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json', 'X-Goog-Api-Key': key, 'X-Goog-FieldMask': 'places.id,places.displayName' },
    body: JSON.stringify({ textQuery: process.env.GOOGLE_PLACE_QUERY || 'Mapmycareer360' }),
  });
  const g = await r.json();
  if (!r.ok) throw new Error(g?.error?.message || `Google search API ${r.status}`);
  if (!g.places || !g.places.length) throw new Error('Business not found on Google Maps');
  resolvedPlaceId = g.places[0].id;
  return resolvedPlaceId;
}

app.get('/api/google-reviews', async (req, res) => {
  const key = process.env.GOOGLE_PLACES_API_KEY;
  if (!key) return res.json({ success: true, configured: false, reviews: [] });

  if (googleReviewsCache.data && Date.now() - googleReviewsCache.at < GOOGLE_REVIEWS_TTL_MS) {
    return res.json(googleReviewsCache.data);
  }
  try {
    const placeId = await resolveGooglePlaceId(key);
    const r = await fetch(`https://places.googleapis.com/v1/places/${encodeURIComponent(placeId)}?languageCode=en`, {
      headers: { 'X-Goog-Api-Key': key, 'X-Goog-FieldMask': 'displayName,rating,userRatingCount,googleMapsUri,reviews' },
    });
    const g = await r.json();
    if (!r.ok) throw new Error(g?.error?.message || `Google API ${r.status}`);

    const data = {
      success: true, configured: true,
      name: g.displayName?.text || '',
      rating: g.rating || null,
      totalCount: g.userRatingCount || 0,
      mapsUrl: g.googleMapsUri || '',
      writeReviewUrl: `https://search.google.com/local/writereview?placeid=${encodeURIComponent(placeId)}`,
      reviews: (g.reviews || []).map((v) => ({
        author: v.authorAttribution?.displayName || 'Google user',
        authorUrl: v.authorAttribution?.uri || '',
        photo: v.authorAttribution?.photoUri || '',
        rating: v.rating,
        when: v.relativePublishTimeDescription || '',
        text: v.text?.text || v.originalText?.text || '',
      })),
    };
    googleReviewsCache = { at: Date.now(), data };
    res.json(data);
  } catch (err) {
    console.error('[Google reviews]', err.message);
    if (googleReviewsCache.data) return res.json(googleReviewsCache.data); // serve last good copy
    res.json({ success: true, configured: true, error: true, reviews: [] });
  }
});

/* ============================================================================
 *  404 + ERROR HANDLER
 * ==========================================================================*/
app.use('/api', (req, res) => res.status(404).json({ success: false, message: 'API route not found' }));

app.use((err, req, res, next) => {
  console.error(err.stack);
  res.status(500).json({ success: false, message: 'Server error', error: NODE_ENV === 'development' ? err.message : undefined });
});

/* ============================================================================
 *  START SERVER
 * ==========================================================================*/
app.listen(PORT, () => {
  console.log(`==================================================`);
  console.log(` MapMyCareer360 API running in ${NODE_ENV} mode`);
  console.log(` http://localhost:${PORT}`);
  console.log(`==================================================`);
});