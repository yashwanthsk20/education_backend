/**
 * Run from the same folder as server.js (so it reads the same .env):
 *
 *     node test-mail.js you@gmail.com
 *
 * It prints the REAL reason if email can't be sent (wrong password, blocked
 * port, wrong host, etc.) instead of the server's generic success message.
 */
require('dotenv').config();
const nodemailer = require('nodemailer');

const to = process.argv[2] || process.env.SMTP_USER;

console.log('--- SMTP settings being used ---');
console.log('SMTP_HOST  :', process.env.SMTP_HOST || '(missing)');
console.log('SMTP_PORT  :', process.env.SMTP_PORT || '(missing, defaults to 465)');
console.log('SMTP_SECURE:', process.env.SMTP_SECURE || '(missing, defaults to true)');
console.log('SMTP_USER  :', process.env.SMTP_USER || '(missing)');
console.log('SMTP_PASS  :', process.env.SMTP_PASS ? `set (${String(process.env.SMTP_PASS).replace(/\s+/g, '').length} chars)` : '(missing)');
console.log('MAIL_FROM  :', process.env.MAIL_FROM || '(missing, will use SMTP_USER)');
console.log('Sending to :', to);
console.log('--------------------------------');

if (!process.env.SMTP_HOST || !process.env.SMTP_USER || !process.env.SMTP_PASS) {
  console.error('STOP: SMTP_HOST / SMTP_USER / SMTP_PASS are not all set in .env (or .env is not in this folder).');
  process.exit(1);
}

const transporter = nodemailer.createTransport({
  host: process.env.SMTP_HOST,
  port: Number(process.env.SMTP_PORT || 465),
  secure: String(process.env.SMTP_SECURE || 'true') === 'true',
  auth: { user: process.env.SMTP_USER, pass: String(process.env.SMTP_PASS).replace(/\s+/g, '') },
  connectionTimeout: 10000,
  greetingTimeout: 10000,
  socketTimeout: 15000,
});

(async () => {
  try {
    await transporter.verify();
    console.log('1) SMTP login OK');
    const info = await transporter.sendMail({
      from: process.env.MAIL_FROM || process.env.SMTP_USER,
      to,
      subject: 'MapMyCareer360 test email',
      text: 'If you can read this, nodemailer is working.',
    });
    console.log('2) Sent. accepted:', info.accepted, '| rejected:', info.rejected, '| id:', info.messageId);
    console.log('Check the inbox AND the spam folder of', to);
  } catch (err) {
    console.error('FAILED:', err.code || '', err.message);
    if (err.response) console.error('Server said:', err.response);
    if (err.code === 'EAUTH') console.error('-> Wrong username or password. For Gmail use a 16-character App Password, not your normal password.');
    if (err.code === 'ETIMEDOUT' || err.code === 'ESOCKET' || err.code === 'ECONNECTION') console.error('-> Cannot reach the SMTP server. Your host may block this port. Try port 587 with SMTP_SECURE=false, or use an email API provider.');
    if (err.code === 'EDNS' || err.code === 'ENOTFOUND') console.error('-> SMTP_HOST is wrong or DNS lookup failed.');
    process.exit(1);
  }
})();