/**
 * NCCB Affiliate Referral Portal - backend
 * Version 1.0, 12:00:00 PM CST, December 12, 2026 LH
 *
 * A separate Apps Script web app that works on the same Google Sheet as the
 * NCCB Lead CRM (NCCB_Lead_CRM_July2026). It does not change the existing CRM
 * Code.gs or its web app URL.
 *
 * What it does
 *   - Affiliates get a private referral link and a login (email + PIN).
 *   - A referral creates the lead in the CRM "Leads" tab, tagged to the affiliate,
 *     emails NCCB, and emails the client a permission request.
 *   - The client opens a confirmation page and clicks Yes or No. Clicking is
 *     required on the page itself, so email link scanners cannot give consent.
 *   - Permission is stamped with date and time (Dallas Central time).
 *   - Reminder emails go out on day 3 and day 7, then the request expires on day 14.
 *   - Staff update the stage from the CRM; affiliates see name, date and stage only.
 *
 * Setup (run once, from the Apps Script editor)
 *   1. Run setup(). Approve the permissions prompt.
 *   2. Deploy > New deployment > Web app. Execute as: Me. Who has access: Anyone.
 *   3. Paste the /exec URL into affiliate-config.js on the site.
 */

// ---------------------------------------------------------------------------
// Settings. Each can be overridden in Project Settings > Script properties.
// ---------------------------------------------------------------------------
var DEFAULTS = {
  SHEET_ID: '1DQTr8UPzcELwKNyxhTmmp2OGi3jfd-WsBhIAFrJXXfM',
  SITE_URL: 'https://nccb-leads-crm-x1.netlify.app',
  NOTIFY_EMAILS: 'isak@nccbcredit.com,lhill@nccbcredit.com',
  REPLY_TO: 'isak@nccbcredit.com',
  SENDER_NAME: 'NCCB Credit',
  ORG_NAME: 'National Credit Counseling Bureau (NCCB)',
  ORG_PHONE: '(214) 710-1234',
  ORG_ADDRESS: '8111 LBJ Freeway, Suite 110, Dallas, TX 75251',
  ADMIN_NAMES: 'Lawrence Hill,Dickson Ewemade,Gloria Ewemade,Isak Vivier',
  LEADS_TAB: 'Leads',
  REPS_TAB: 'Sales Reps',
  REMINDER_DAYS: '3,7',
  EXPIRE_DAYS: '14',
  DAILY_REFERRAL_LIMIT: '40'
};

var TZ = 'America/Chicago';
var CONSENT_VERSION = 'NCCB-CONSENT-2026-12-v1';
var CONSENT_TEXT =
  'By clicking "Yes, NCCB may contact me", I give National Credit Counseling Bureau (NCCB) permission ' +
  'to contact me about its credit counseling, debt management and related services by phone call, ' +
  'text message and email, at the phone number and email address my referring partner provided. ' +
  'I understand that giving permission is not a condition of buying anything, and that I can withdraw ' +
  'it at any time by telling NCCB, replying STOP to a text, or using the unsubscribe option in an email.';

var STAGES = [
  'Referred',
  'Permission given',
  'Contact made',
  'Counseling session completed',
  'Enrolled in a program',
  'On track',
  'Support completed - file closed',
  'Client declined the service'
];

var TAB_AFFILIATES = 'Affiliates';
var TAB_REFERRALS = 'Affiliate Referrals';
var TAB_AUDIT = 'Affiliate Audit Log';

var AFF_HEADERS = ['Affiliate ID', 'Referral Code', 'Name', 'Company', 'Email', 'Phone', 'PIN Hash',
  'Active', 'Created At', 'Created By', 'Last Login', 'Internal Notes'];

var REF_HEADERS = ['Referral ID', 'Lead ID', 'Affiliate ID', 'Affiliate Name', 'Client First Name',
  'Client Last Name', 'Client Phone', 'Client Email', 'Affiliate Note', 'Referred At', 'Stage',
  'Stage Updated At', 'Stage Updated By', 'Est. Completion Date', 'Permission Status', 'Permission At',
  'Permission Method', 'Permission Token', 'Permission Email Sent At', 'Reminders Sent',
  'Last Reminder At', 'Consent Version', 'Consent Browser', 'Duplicate Of Lead', 'Team Notes'];

var AUDIT_HEADERS = ['Timestamp', 'Actor', 'Action', 'Referral / Affiliate', 'Details'];

// ---------------------------------------------------------------------------
// Setup and triggers
// ---------------------------------------------------------------------------
function setup() {
  var ss = ss_();
  ensureTab_(ss, TAB_AFFILIATES, AFF_HEADERS);
  ensureTab_(ss, TAB_REFERRALS, REF_HEADERS);
  ensureTab_(ss, TAB_AUDIT, AUDIT_HEADERS);
  if (!prop_('PIN_SALT')) {
    PropertiesService.getScriptProperties().setProperty('PIN_SALT', Utilities.getUuid());
  }
  installReminderTrigger();
  // Touch MailApp so the authorization prompt covers email too.
  MailApp.getRemainingDailyQuota();
  Logger.log('Setup complete. Leads tab found: ' + (leadsSheet_() ? 'yes' : 'NO, check LEADS_TAB'));
  Logger.log('Sales Reps tab found: ' + (ss.getSheetByName(prop_('REPS_TAB')) ? 'yes' : 'NO, check REPS_TAB'));
}

function installReminderTrigger() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'runDailyReminders') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('runDailyReminders').timeBased().everyDays(1).atHour(10)
    .inTimezone(TZ).create();
}

function ensureTab_(ss, name, headers) {
  var sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  var first = sh.getRange(1, 1, 1, headers.length).getValues()[0];
  var empty = first.every(function (v) { return v === ''; });
  if (empty) {
    sh.getRange(1, 1, 1, headers.length).setValues([headers])
      .setFontWeight('bold').setBackground('#1F4E79').setFontColor('#FFFFFF');
    sh.setFrozenRows(1);
  } else {
    // Add any missing header at the end, never reorder existing ones.
    var have = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
    headers.forEach(function (h) {
      if (have.indexOf(h) === -1) {
        sh.getRange(1, sh.getLastColumn() + 1).setValue(h).setFontWeight('bold');
        have.push(h);
      }
    });
  }
  return sh;
}

// ---------------------------------------------------------------------------
// Web app entry points
// ---------------------------------------------------------------------------
function doGet(e) {
  return json_({ ok: true, service: 'NCCB Affiliate Portal', time: fmt_(new Date()) });
}

function doPost(e) {
  var body = {};
  try { body = JSON.parse((e && e.postData && e.postData.contents) || '{}'); } catch (err) {
    return json_({ ok: false, error: 'Bad request.' });
  }
  var action = String(body.action || '');
  var handlers = {
    referralInfo: referralInfo_,
    submitReferral: submitReferral_,
    consentInfo: consentInfo_,
    consentRespond: consentRespond_,
    affLogin: affLogin_,
    affReferrals: affReferrals_,
    affChangePin: affChangePin_,
    staffLogin: staffLogin_,
    staffReferrals: staffReferrals_,
    staffUpdateStage: staffUpdateStage_,
    staffResendPermission: staffResendPermission_,
    staffRecordPermission: staffRecordPermission_,
    staffPendingLeadIds: staffPendingLeadIds_,
    staffAffiliates: staffAffiliates_,
    staffSaveAffiliate: staffSaveAffiliate_,
    staffResetAffiliatePin: staffResetAffiliatePin_
  };
  if (!handlers[action]) return json_({ ok: false, error: 'Unknown action.' });
  try {
    return json_(handlers[action](body));
  } catch (err) {
    console.error(action + ': ' + (err && err.stack || err));
    return json_({ ok: false, error: 'Something went wrong. Please try again in a moment.' });
  }
}

// ---------------------------------------------------------------------------
// Public: referral form
// ---------------------------------------------------------------------------
function referralInfo_(b) {
  var aff = findAffiliateByCode_(b.code);
  if (!aff || !aff.active) return { ok: false, error: 'This referral link is not active. Please contact NCCB.' };
  return { ok: true, affiliateName: aff.name, company: aff.company };
}

function submitReferral_(b) {
  if (b.hp) return { ok: true }; // honeypot filled in: quietly ignore bots
  var aff = findAffiliateByCode_(b.code);
  if (!aff || !aff.active) return { ok: false, error: 'This referral link is not active. Please contact NCCB.' };

  var first = clean_(b.firstName, 60), last = clean_(b.lastName, 60);
  var phone = String(b.phone || '').replace(/[^0-9]/g, '');
  if (phone.length === 11 && phone.charAt(0) === '1') phone = phone.slice(1);
  var email = clean_(b.email, 120).toLowerCase();
  var note = clean_(b.note, 500);

  if (!first || !last) return { ok: false, error: 'Please enter the client\'s first and last name.' };
  if (phone.length !== 10) return { ok: false, error: 'Please enter a 10 digit US phone number.' };
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) return { ok: false, error: 'Please enter a valid email address.' };
  if (!b.attest) return { ok: false, error: 'Please confirm the client agreed to be referred.' };
  if (looksSensitive_(note)) {
    return { ok: false, error: 'Please remove account numbers, Social Security numbers or credit scores from the note. Only a short description of what the client needs is required.' };
  }

  var cache = CacheService.getScriptCache();
  var dayKey = 'refcount_' + aff.id + '_' + Utilities.formatDate(new Date(), TZ, 'yyyyMMdd');
  var count = Number(cache.get(dayKey) || 0);
  if (count >= Number(prop_('DAILY_REFERRAL_LIMIT'))) {
    return { ok: false, error: 'Daily referral limit reached for this link. Please contact NCCB.' };
  }

  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  var refId, leadId, dup = '', token, now = new Date();
  try {
    var refSh = ss_().getSheetByName(TAB_REFERRALS);
    var refs = readTable_(refSh);
    var already = refs.rows.filter(function (r) {
      return r['Affiliate ID'] === aff.id &&
        (String(r['Client Email']).toLowerCase() === email || String(r['Client Phone']) === phone) &&
        (now - (parseFmt_(r['Referred At']) || 0)) < 30 * 86400000;
    });
    if (already.length) {
      return { ok: false, error: 'You already referred this client in the last 30 days. You can follow their progress in your portal.' };
    }

    var existing = findExistingLead_(email, phone);
    if (existing) {
      leadId = existing;
      dup = existing;
    } else {
      leadId = createLead_(first, last, phone, email, aff, now);
    }

    refId = 'REF-' + Utilities.formatDate(now, TZ, 'yyMMdd') + '-' + randomCode_(4);
    token = randomCode_(32);
    var row = {
      'Referral ID': refId, 'Lead ID': leadId, 'Affiliate ID': aff.id, 'Affiliate Name': aff.name,
      'Client First Name': first, 'Client Last Name': last, 'Client Phone': fmtPhone_(phone),
      'Client Email': email, 'Affiliate Note': note, 'Referred At': fmt_(now), 'Stage': 'Referred',
      'Stage Updated At': fmt_(now), 'Stage Updated By': 'System', 'Est. Completion Date': '',
      'Permission Status': 'Pending', 'Permission At': '', 'Permission Method': '',
      'Permission Token': token, 'Permission Email Sent At': '', 'Reminders Sent': 0,
      'Last Reminder At': '', 'Consent Version': '', 'Consent Browser': '',
      'Duplicate Of Lead': dup, 'Team Notes': ''
    };
    appendRow_(refSh, row);
  } finally {
    lock.releaseLock();
  }
  cache.put(dayKey, String(count + 1), 86400);

  var ref = findReferral_('Referral ID', refId);
  var mailOk = true;
  try { sendPermissionEmail_(ref, 'initial'); } catch (err) { mailOk = false; console.error(err); }
  try { sendNotifyEmail_(ref, aff, mailOk); } catch (err) { console.error(err); }
  audit_('Affiliate ' + aff.name, 'Referral submitted', refId, 'Lead ' + leadId + (dup ? ' (existing lead)' : ''));

  return { ok: true, referralId: refId };
}

// ---------------------------------------------------------------------------
// Public: client permission page
// ---------------------------------------------------------------------------
function consentInfo_(b) {
  var ref = findReferral_('Permission Token', String(b.token || ''));
  if (!ref || !b.token) return { ok: false, error: 'This link is not valid. Please contact NCCB at ' + prop_('ORG_PHONE') + '.' };
  return {
    ok: true, firstName: ref['Client First Name'], affiliateName: ref['Affiliate Name'],
    status: ref['Permission Status'], consentText: CONSENT_TEXT, orgPhone: prop_('ORG_PHONE')
  };
}

function consentRespond_(b) {
  var token = String(b.token || '');
  if (!token) return { ok: false, error: 'This link is not valid.' };
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  var ref, decision = b.decision === 'yes' ? 'yes' : 'no', now = new Date();
  try {
    ref = findReferral_('Permission Token', token);
    if (!ref) return { ok: false, error: 'This link is not valid.' };
    if (ref['Permission Status'] === 'Given' || ref['Permission Status'] === 'Given (staff recorded)') {
      return { ok: true, status: 'Given', already: true };
    }
    // A late yes (after expiry) or a change of mind after declining is still recorded.
    var upd = {
      'Permission Status': decision === 'yes' ? 'Given' : 'Declined',
      'Permission At': fmt_(now),
      'Permission Method': 'Client clicked on consent page',
      'Consent Version': CONSENT_VERSION,
      'Consent Browser': clean_(b.ua, 200)
    };
    if (decision === 'yes' && (ref['Stage'] === 'Referred' || ref['Stage'] === 'Client declined the service')) {
      upd['Stage'] = 'Permission given';
      upd['Stage Updated At'] = fmt_(now);
      upd['Stage Updated By'] = 'Client';
    }
    if (decision === 'no') {
      upd['Stage'] = 'Client declined the service';
      upd['Stage Updated At'] = fmt_(now);
      upd['Stage Updated By'] = 'Client';
    }
    updateReferral_(ref._row, upd);
  } finally {
    lock.releaseLock();
  }
  audit_('Client', decision === 'yes' ? 'Permission given' : 'Permission declined', ref['Referral ID'], 'Lead ' + ref['Lead ID']);
  try { sendPermissionResultEmail_(ref, decision); } catch (err) { console.error(err); }
  return { ok: true, status: decision === 'yes' ? 'Given' : 'Declined' };
}

// ---------------------------------------------------------------------------
// Affiliate login and status view
// ---------------------------------------------------------------------------
function affLogin_(b) {
  var email = clean_(b.email, 120).toLowerCase();
  var pin = String(b.pin || '').trim();
  if (!email || !pin) return { ok: false, error: 'Enter your email and PIN.' };
  if (tooManyAttempts_('aff_' + email)) return { ok: false, error: 'Too many attempts. Please wait 15 minutes and try again.' };
  var aff = findAffiliateBy_('Email', email);
  if (!aff || !aff.active || aff.pinHash !== hashPin_(pin)) {
    noteAttempt_('aff_' + email);
    return { ok: false, error: 'Email or PIN is not correct.' };
  }
  clearAttempts_('aff_' + email);
  setCell_(TAB_AFFILIATES, aff._row, 'Last Login', fmt_(new Date()));
  var token = issueToken_('aff', aff.id);
  return { ok: true, token: token, name: aff.name, company: aff.company, link: referralLink_(aff.code) };
}

function affReferrals_(b) {
  var affId = checkToken_('aff', b.token);
  if (!affId) return { ok: false, error: 'Your session has ended. Please log in again.', expired: true };
  var aff = findAffiliateBy_('Affiliate ID', affId);
  var rows = readTable_(ss_().getSheetByName(TAB_REFERRALS)).rows
    .filter(function (r) { return r['Affiliate ID'] === affId; })
    .map(function (r) {
      // Only name, date referred and stage (plus the estimated completion date for On track).
      return {
        name: r['Client First Name'] + ' ' + r['Client Last Name'],
        referredAt: dateOnly_(r['Referred At']),
        stage: r['Stage'],
        estCompletion: r['Stage'] === 'On track' ? dateOnly_(r['Est. Completion Date']) : ''
      };
    }).reverse();
  return { ok: true, name: aff.name, company: aff.company, link: referralLink_(aff.code), referrals: rows, stages: STAGES };
}

function affChangePin_(b) {
  var affId = checkToken_('aff', b.token);
  if (!affId) return { ok: false, error: 'Your session has ended. Please log in again.', expired: true };
  var aff = findAffiliateBy_('Affiliate ID', affId);
  if (aff.pinHash !== hashPin_(String(b.oldPin || ''))) return { ok: false, error: 'Current PIN is not correct.' };
  var np = String(b.newPin || '');
  if (!/^\d{6,8}$/.test(np)) return { ok: false, error: 'New PIN must be 6 to 8 digits.' };
  setCell_(TAB_AFFILIATES, aff._row, 'PIN Hash', hashPin_(np));
  audit_('Affiliate ' + aff.name, 'Changed own PIN', aff.id, '');
  return { ok: true };
}

// ---------------------------------------------------------------------------
// Staff (CRM users)
// ---------------------------------------------------------------------------
function staffLogin_(b) {
  var name = clean_(b.name, 80), pin = String(b.pin || '').trim();
  if (!name || !pin) return { ok: false, error: 'Missing name or PIN.' };
  if (tooManyAttempts_('staff_' + name.toLowerCase())) return { ok: false, error: 'Too many attempts. Wait 15 minutes.' };
  var rep = findRep_(name, pin);
  if (!rep) { noteAttempt_('staff_' + name.toLowerCase()); return { ok: false, error: 'CRM name or PIN not recognized.' }; }
  clearAttempts_('staff_' + name.toLowerCase());
  var admin = isAdminName_(rep.name);
  var token = issueToken_('staff', JSON.stringify({ name: rep.name, admin: admin }));
  return { ok: true, token: token, name: rep.name, isAdmin: admin, stages: STAGES };
}

function staff_(b, needAdmin) {
  var raw = checkToken_('staff', b.token);
  if (!raw) throw { userError: 'Your affiliate session has ended. Log out of the CRM and back in.' };
  var s = JSON.parse(raw);
  if (needAdmin && !s.admin) throw { userError: 'Only managers can do this.' };
  return s;
}

function wrapStaff_(fn, needAdmin) {
  return function (b) {
    try { return fn(b, staff_(b, needAdmin)); } catch (err) {
      if (err && err.userError) return { ok: false, error: err.userError, expired: true };
      throw err;
    }
  };
}

var staffReferrals_ = wrapStaff_(function (b, s) {
  var rows = readTable_(ss_().getSheetByName(TAB_REFERRALS)).rows.map(function (r) {
    return {
      referralId: r['Referral ID'], leadId: r['Lead ID'], affiliateId: r['Affiliate ID'],
      affiliateName: r['Affiliate Name'], firstName: r['Client First Name'], lastName: r['Client Last Name'],
      phone: r['Client Phone'], email: r['Client Email'], note: r['Affiliate Note'],
      referredAt: r['Referred At'], stage: r['Stage'], stageUpdatedAt: r['Stage Updated At'],
      stageUpdatedBy: r['Stage Updated By'], estCompletion: dateOnly_(r['Est. Completion Date']),
      permissionStatus: r['Permission Status'], permissionAt: r['Permission At'],
      permissionMethod: r['Permission Method'], emailSentAt: r['Permission Email Sent At'],
      remindersSent: r['Reminders Sent'], duplicateOf: r['Duplicate Of Lead'], teamNotes: r['Team Notes']
    };
  }).reverse();
  return { ok: true, referrals: rows, stages: STAGES, isAdmin: s.admin };
});

var staffUpdateStage_ = wrapStaff_(function (b, s) {
  var stage = String(b.stage || '');
  if (STAGES.indexOf(stage) === -1) return { ok: false, error: 'Unknown stage.' };
  var ref = findReferral_('Referral ID', String(b.referralId || ''));
  if (!ref) return { ok: false, error: 'Referral not found.' };
  var given = String(ref['Permission Status']).indexOf('Given') === 0;
  if (!given && stage !== 'Referred' && stage !== 'Client declined the service') {
    return { ok: false, error: 'The client has not given permission yet, so this referral can only be Referred or Client declined. Our team should not reach out until permission is recorded.' };
  }
  if (stage === 'On track' && !b.estCompletion) {
    return { ok: false, error: 'Please enter an estimated completion date for On track.' };
  }
  var now = new Date();
  var upd = { 'Stage': stage, 'Stage Updated At': fmt_(now), 'Stage Updated By': s.name };
  if (b.estCompletion !== undefined) upd['Est. Completion Date'] = clean_(b.estCompletion, 20);
  var note = clean_(b.note, 500);
  if (note) upd['Team Notes'] = (ref['Team Notes'] ? ref['Team Notes'] + '\n' : '') + fmt_(now) + ' ' + s.name + ': ' + note;
  updateReferral_(ref._row, upd);
  audit_(s.name, 'Stage set to ' + stage, ref['Referral ID'], note);
  return { ok: true };
});

var staffResendPermission_ = wrapStaff_(function (b, s) {
  var ref = findReferral_('Referral ID', String(b.referralId || ''));
  if (!ref) return { ok: false, error: 'Referral not found.' };
  if (ref['Permission Status'] === 'Declined') return { ok: false, error: 'The client declined. Do not resend.' };
  if (String(ref['Permission Status']).indexOf('Given') === 0) return { ok: false, error: 'Permission is already recorded.' };
  if (ref['Permission Status'] === 'Expired') updateReferral_(ref._row, { 'Permission Status': 'Pending' });
  sendPermissionEmail_(ref, 'resend');
  audit_(s.name, 'Resent permission email', ref['Referral ID'], '');
  return { ok: true };
});

// For a client who calls NCCB directly and gives permission by phone.
var staffRecordPermission_ = wrapStaff_(function (b, s) {
  var ref = findReferral_('Referral ID', String(b.referralId || ''));
  if (!ref) return { ok: false, error: 'Referral not found.' };
  var how = clean_(b.method, 300);
  if (how.length < 10) return { ok: false, error: 'Describe how the client gave permission (for example: client called in on 12/12 at 10:15 AM and asked us to help).' };
  var now = new Date();
  var upd = {
    'Permission Status': 'Given (staff recorded)', 'Permission At': fmt_(now),
    'Permission Method': 'Recorded by ' + s.name + ': ' + how
  };
  if (ref['Stage'] === 'Referred') {
    upd['Stage'] = 'Permission given'; upd['Stage Updated At'] = fmt_(now); upd['Stage Updated By'] = s.name;
  }
  updateReferral_(ref._row, upd);
  audit_(s.name, 'Recorded permission manually', ref['Referral ID'], how);
  return { ok: true };
}, true);

var staffPendingLeadIds_ = wrapStaff_(function (b) {
  var map = {};
  readTable_(ss_().getSheetByName(TAB_REFERRALS)).rows.forEach(function (r) {
    var st = String(r['Permission Status']);
    if (st.indexOf('Given') === 0) map[r['Lead ID']] = { status: 'given', affiliate: r['Affiliate Name'] };
    else if (!map[r['Lead ID']] || map[r['Lead ID']].status !== 'given') {
      map[r['Lead ID']] = { status: st === 'Declined' ? 'declined' : 'pending', affiliate: r['Affiliate Name'] };
    }
  });
  return { ok: true, leads: map };
});

var staffAffiliates_ = wrapStaff_(function (b) {
  var refs = readTable_(ss_().getSheetByName(TAB_REFERRALS)).rows;
  var list = readTable_(ss_().getSheetByName(TAB_AFFILIATES)).rows.map(function (r) {
    var mine = refs.filter(function (x) { return x['Affiliate ID'] === r['Affiliate ID']; });
    return {
      id: r['Affiliate ID'], code: r['Referral Code'], name: r['Name'], company: r['Company'],
      email: r['Email'], phone: r['Phone'], active: r['Active'] === true || r['Active'] === 'TRUE' || r['Active'] === 'Yes',
      createdAt: r['Created At'], lastLogin: r['Last Login'], notes: r['Internal Notes'],
      link: referralLink_(r['Referral Code']),
      total: mine.length,
      permitted: mine.filter(function (x) { return String(x['Permission Status']).indexOf('Given') === 0; }).length,
      enrolled: mine.filter(function (x) { return ['Enrolled in a program', 'On track', 'Support completed - file closed'].indexOf(x['Stage']) !== -1; }).length
    };
  });
  return { ok: true, affiliates: list, portalUrl: prop_('SITE_URL') + '/affiliate-portal.html' };
}, true);

var staffSaveAffiliate_ = wrapStaff_(function (b, s) {
  var a = b.affiliate || {};
  var name = clean_(a.name, 80), email = clean_(a.email, 120).toLowerCase();
  if (!name) return { ok: false, error: 'Affiliate name is required.' };
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) return { ok: false, error: 'A valid affiliate email is required (it is their login).' };
  var sh = ss_().getSheetByName(TAB_AFFILIATES);
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var other = findAffiliateBy_('Email', email);
    if (a.id) {
      var cur = findAffiliateBy_('Affiliate ID', a.id);
      if (!cur) return { ok: false, error: 'Affiliate not found.' };
      if (other && other.id !== a.id) return { ok: false, error: 'Another affiliate already uses that email.' };
      updateRow_(sh, cur._row, {
        'Name': name, 'Company': clean_(a.company, 100), 'Email': email,
        'Phone': clean_(a.phone, 30), 'Active': a.active ? 'Yes' : 'No', 'Internal Notes': clean_(a.notes, 500)
      });
      audit_(s.name, 'Updated affiliate', a.id, (a.active ? 'Active' : 'Inactive'));
      return { ok: true };
    }
    if (other) return { ok: false, error: 'An affiliate with that email already exists.' };
    var id = 'AFF-' + randomCode_(6);
    var code = randomCode_(10);
    var pin = randomPin_();
    appendRow_(sh, {
      'Affiliate ID': id, 'Referral Code': code, 'Name': name, 'Company': clean_(a.company, 100),
      'Email': email, 'Phone': clean_(a.phone, 30), 'PIN Hash': hashPin_(pin), 'Active': 'Yes',
      'Created At': fmt_(new Date()), 'Created By': s.name, 'Last Login': '', 'Internal Notes': clean_(a.notes, 500)
    });
    audit_(s.name, 'Created affiliate', id, name);
    var welcome = false;
    if (a.sendWelcome) { try { sendWelcomeEmail_(name, email, code, pin); welcome = true; } catch (err) { console.error(err); } }
    return { ok: true, id: id, pin: pin, link: referralLink_(code), welcomeSent: welcome };
  } finally {
    lock.releaseLock();
  }
}, true);

var staffResetAffiliatePin_ = wrapStaff_(function (b, s) {
  var aff = findAffiliateBy_('Affiliate ID', String(b.id || ''));
  if (!aff) return { ok: false, error: 'Affiliate not found.' };
  var pin = randomPin_();
  setCell_(TAB_AFFILIATES, aff._row, 'PIN Hash', hashPin_(pin));
  audit_(s.name, 'Reset affiliate PIN', aff.id, '');
  var sent = false;
  if (b.email) { try { sendWelcomeEmail_(aff.name, aff.email, aff.code, pin, true); sent = true; } catch (err) { console.error(err); } }
  return { ok: true, pin: pin, emailed: sent };
}, true);

// ---------------------------------------------------------------------------
// Reminders (daily trigger)
// ---------------------------------------------------------------------------
function runDailyReminders() {
  var days = prop_('REMINDER_DAYS').split(',').map(Number);
  var expire = Number(prop_('EXPIRE_DAYS'));
  var sh = ss_().getSheetByName(TAB_REFERRALS);
  var now = new Date();
  readTable_(sh).rows.forEach(function (r) {
    if (r['Permission Status'] !== 'Pending') return;
    var sent = parseFmt_(r['Permission Email Sent At']) || parseFmt_(r['Referred At']);
    if (!sent) return;
    var age = Math.floor((now - sent) / 86400000);
    var n = Number(r['Reminders Sent'] || 0);
    if (age >= expire) {
      updateReferral_(r._row, { 'Permission Status': 'Expired' });
      audit_('System', 'Permission request expired', r['Referral ID'], age + ' days with no response');
      try {
        MailApp.sendEmail({
          to: prop_('NOTIFY_EMAILS'), name: prop_('SENDER_NAME'),
          subject: 'Referral permission expired: ' + r['Client First Name'] + ' ' + r['Client Last Name'],
          htmlBody: p_('The client did not respond to the permission email or reminders within ' + expire +
            ' days. Do not reach out. You can resend the request from the CRM if the affiliate confirms the client is still interested.') +
            p_('Referral: ' + r['Referral ID'] + ', Lead ' + r['Lead ID'] + ', referred by ' + esc_(r['Affiliate Name']) + '.')
        });
      } catch (err) { console.error(err); }
      return;
    }
    if (n < days.length && age >= days[n]) {
      try {
        sendPermissionEmail_(r, n === days.length - 1 ? 'final' : 'reminder');
        updateReferral_(r._row, { 'Reminders Sent': n + 1, 'Last Reminder At': fmt_(now) });
        audit_('System', 'Reminder ' + (n + 1) + ' sent', r['Referral ID'], '');
      } catch (err) { console.error(err); }
    }
  });
}

// ---------------------------------------------------------------------------
// Emails
// ---------------------------------------------------------------------------
function sendPermissionEmail_(ref, kind) {
  var link = prop_('SITE_URL') + '/consent.html?t=' + encodeURIComponent(ref['Permission Token']);
  var first = esc_(ref['Client First Name']);
  var partner = esc_(ref['Affiliate Name']);
  var subject = {
    initial: partner ? ref['Affiliate Name'] + ' referred you to NCCB: may we contact you?' : 'May NCCB contact you?',
    resend: 'May NCCB contact you?',
    reminder: 'Reminder: may NCCB contact you?',
    final: 'Last reminder: may NCCB contact you?'
  }[kind] || 'May NCCB contact you?';

  var intro = kind === 'initial' || kind === 'resend'
    ? partner + ' thought NCCB may be able to help you and shared your name, phone number and email with us.'
    : 'A few days ago ' + partner + ' referred you to NCCB. We have not reached out because we have not heard back from you yet.';

  var html =
    '<div style="font-family:Verdana,Arial,sans-serif;font-size:14px;color:#222;max-width:560px;line-height:1.55">' +
    '<p style="font-size:18px;color:#1F4E79;font-weight:bold;margin:0 0 14px">NCCB Credit</p>' +
    p_('Hello ' + first + ',') +
    p_(intro) +
    p_('Before anyone from our team calls, texts or emails you, we need your permission. Please choose an option on the page below. It takes a few seconds.') +
    '<p style="margin:22px 0"><a href="' + link + '" style="background:#1F4E79;color:#fff;text-decoration:none;padding:12px 22px;border-radius:6px;display:inline-block;font-weight:bold">Review and give permission</a></p>' +
    p_('If you are not interested, open the same page and choose "No thanks". We will not contact you.') +
    p_('Questions? Call us at ' + esc_(prop_('ORG_PHONE')) + '.') +
    '<p style="font-size:12px;color:#666;margin-top:26px">' + esc_(prop_('ORG_NAME')) + ', ' + esc_(prop_('ORG_ADDRESS')) +
    '<br>You are receiving this one-time request because ' + partner + ' referred you. If you do not respond, we will not contact you by phone or text.</p>' +
    '</div>';
  var plain = 'Hello ' + ref['Client First Name'] + ',\n\n' + intro.replace(/<[^>]+>/g, '') +
    '\n\nBefore anyone from NCCB contacts you, we need your permission. Open this page to choose Yes or No:\n' + link +
    '\n\nQuestions? Call ' + prop_('ORG_PHONE') + '.\n\n' + prop_('ORG_NAME') + ', ' + prop_('ORG_ADDRESS');

  MailApp.sendEmail({
    to: ref['Client Email'], name: prop_('SENDER_NAME'), replyTo: prop_('REPLY_TO'),
    subject: subject, htmlBody: html, body: plain
  });
  if (kind === 'initial' || kind === 'resend') {
    var r = findReferral_('Referral ID', ref['Referral ID']);
    updateReferral_(r._row, { 'Permission Email Sent At': fmt_(new Date()), 'Reminders Sent': kind === 'resend' ? 0 : r['Reminders Sent'] });
  }
}

function sendNotifyEmail_(ref, aff, mailOk) {
  var rows = [
    ['Client', ref['Client First Name'] + ' ' + ref['Client Last Name']],
    ['Phone', ref['Client Phone']],
    ['Email', ref['Client Email']],
    ['Affiliate note', ref['Affiliate Note'] || '(none)'],
    ['Referred by', aff.name + (aff.company ? ', ' + aff.company : '')],
    ['Referred at', ref['Referred At']],
    ['CRM Lead ID', ref['Lead ID'] + (ref['Duplicate Of Lead'] ? ' (this person was ALREADY a lead in the CRM)' : ' (new lead)')],
    ['Referral ID', ref['Referral ID']],
    ['Permission email', mailOk ? 'Sent to the client' : 'FAILED to send. Please resend from the CRM.']
  ];
  var table = '<table style="border-collapse:collapse;font-family:Verdana,Arial,sans-serif;font-size:13px">' +
    rows.map(function (r) {
      return '<tr><td style="padding:5px 12px 5px 0;color:#555;vertical-align:top">' + esc_(r[0]) +
        '</td><td style="padding:5px 0">' + esc_(r[1]) + '</td></tr>';
    }).join('') + '</table>';
  MailApp.sendEmail({
    to: prop_('NOTIFY_EMAILS'), name: prop_('SENDER_NAME') + ' Referrals',
    subject: 'New affiliate referral: ' + ref['Client First Name'] + ' ' + ref['Client Last Name'] + ' (from ' + aff.name + ')',
    htmlBody: '<div style="font-family:Verdana,Arial,sans-serif;font-size:13px">' +
      p_('A new referral was submitted through the affiliate portal.') + table +
      p_('<b>Do not contact this client yet.</b> The CRM will show "Permission given" with a date and time once the client accepts.') +
      '</div>'
  });
}

function sendPermissionResultEmail_(ref, decision) {
  MailApp.sendEmail({
    to: prop_('NOTIFY_EMAILS'), name: prop_('SENDER_NAME') + ' Referrals',
    subject: (decision === 'yes' ? 'Permission GIVEN: ' : 'Permission declined: ') +
      ref['Client First Name'] + ' ' + ref['Client Last Name'],
    htmlBody: '<div style="font-family:Verdana,Arial,sans-serif;font-size:13px">' +
      (decision === 'yes'
        ? p_('The client gave NCCB permission to contact them at ' + fmt_(new Date()) + '. The referral is ready to work in the CRM.')
        : p_('The client chose not to be contacted. The referral is set to "Client declined the service". Do not reach out.')) +
      p_('Client: ' + esc_(ref['Client First Name'] + ' ' + ref['Client Last Name']) + ', ' + esc_(ref['Client Phone']) + ', ' + esc_(ref['Client Email'])) +
      p_('Lead ' + esc_(ref['Lead ID']) + ', referral ' + esc_(ref['Referral ID']) + ', from ' + esc_(ref['Affiliate Name']) + '.') +
      '</div>'
  });
}

function sendWelcomeEmail_(name, email, code, pin, isReset) {
  var portal = prop_('SITE_URL') + '/affiliate-portal.html';
  MailApp.sendEmail({
    to: email, name: prop_('SENDER_NAME'), replyTo: prop_('REPLY_TO'),
    subject: isReset ? 'Your NCCB affiliate PIN was reset' : 'Welcome to the NCCB affiliate referral portal',
    htmlBody: '<div style="font-family:Verdana,Arial,sans-serif;font-size:14px;color:#222;max-width:560px;line-height:1.55">' +
      p_('Hello ' + esc_(name) + ',') +
      p_(isReset ? 'Your affiliate portal PIN has been reset.' : 'Your NCCB affiliate referral account is ready.') +
      p_('<b>Your referral link</b> (share it, or open it yourself to submit a client):<br><a href="' + referralLink_(code) + '">' + referralLink_(code) + '</a>') +
      p_('<b>Your status portal:</b> <a href="' + portal + '">' + portal + '</a><br>Login: ' + esc_(email) + '<br>PIN: <b>' + esc_(pin) + '</b>') +
      p_('Please change your PIN after your first login. Only refer clients who have agreed that you may share their name, phone number and email with NCCB. Never send account numbers, Social Security numbers or credit scores.') +
      p_('Thank you,<br>NCCB Credit, ' + esc_(prop_('ORG_PHONE'))) +
      '</div>'
  });
}

// ---------------------------------------------------------------------------
// CRM Leads tab
// ---------------------------------------------------------------------------
function leadsSheet_() {
  var ss = ss_();
  var sh = ss.getSheetByName(prop_('LEADS_TAB'));
  if (sh) return sh;
  var all = ss.getSheets();
  for (var i = 0; i < all.length; i++) {
    var h = all[i].getRange(1, 1, 1, Math.max(1, all[i].getLastColumn())).getValues()[0].map(norm_);
    if (h.indexOf('leadid') !== -1 && h.indexOf('firstname') !== -1) return all[i];
  }
  return null;
}

// Header aliases, matched after removing spaces and punctuation.
var LEAD_COLS = {
  leadId: ['leadid', 'id'],
  first: ['firstname', 'first'],
  last: ['lastname', 'last'],
  phone: ['phone', 'phonenumber', 'phone1', 'mobile'],
  email: ['email', 'emailaddress'],
  source: ['leadsource', 'source'],
  status: ['status', 'leadstatus'],
  rep: ['assignedrep', 'assignedto', 'rep'],
  created: ['dateadded', 'createdat', 'datecreated', 'created'],
  consent: ['consentnextstepnotes', 'consentnotes', 'consent']
};

function leadColMap_(sh) {
  var headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(norm_);
  var map = {};
  Object.keys(LEAD_COLS).forEach(function (k) {
    for (var i = 0; i < LEAD_COLS[k].length; i++) {
      var idx = headers.indexOf(LEAD_COLS[k][i]);
      if (idx !== -1) { map[k] = idx; break; }
    }
  });
  return { map: map, width: headers.length };
}

function findExistingLead_(email, phone) {
  var sh = leadsSheet_();
  if (!sh || sh.getLastRow() < 2) return '';
  var cm = leadColMap_(sh).map;
  if (cm.leadId === undefined) return '';
  var data = sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).getValues();
  for (var i = 0; i < data.length; i++) {
    var e = cm.email !== undefined ? String(data[i][cm.email]).trim().toLowerCase() : '';
    var p = cm.phone !== undefined ? String(data[i][cm.phone]).replace(/[^0-9]/g, '').slice(-10) : '';
    if ((email && e === email) || (phone && p === phone)) return String(data[i][cm.leadId]);
  }
  return '';
}

function createLead_(first, last, phone, email, aff, now) {
  var sh = leadsSheet_();
  if (!sh) throw new Error('Leads tab not found');
  var info = leadColMap_(sh), cm = info.map;
  var max = 0;
  if (sh.getLastRow() > 1 && cm.leadId !== undefined) {
    sh.getRange(2, cm.leadId + 1, sh.getLastRow() - 1, 1).getValues().forEach(function (r) {
      var m = String(r[0]).match(/(\d+)/);
      if (m) max = Math.max(max, Number(m[1]));
    });
  }
  var leadId = 'L' + ('00000' + (max + 1)).slice(-5);
  var row = new Array(info.width).fill('');
  function put(k, v) { if (cm[k] !== undefined) row[cm[k]] = v; }
  put('leadId', leadId);
  put('first', first);
  put('last', last);
  put('phone', fmtPhone_(phone));
  put('email', email);
  put('source', 'Referral');
  put('status', 'New');
  put('rep', 'Unassigned');
  put('created', fmt_(now));
  put('consent', 'AFFILIATE REFERRAL from ' + aff.name + '. DO NOT CONTACT until permission is shown in the Affiliates tab.');
  sh.appendRow(row);
  return leadId;
}

// ---------------------------------------------------------------------------
// Staff identity from the CRM Sales Reps tab
// ---------------------------------------------------------------------------
function findRep_(name, pin) {
  var sh = ss_().getSheetByName(prop_('REPS_TAB'));
  if (!sh) return null;
  var data = sh.getDataRange().getValues();
  var h = data[0].map(norm_);
  var nameIdx = h.indexOf('name'); if (nameIdx === -1) nameIdx = h.indexOf('repname'); if (nameIdx === -1) nameIdx = 0;
  var pinIdx = h.indexOf('pin');
  var activeIdx = h.indexOf('active');
  if (pinIdx === -1) return null;
  var want = norm_(name);
  for (var i = 1; i < data.length; i++) {
    if (norm_(data[i][nameIdx]) !== want) continue;
    if (activeIdx !== -1 && /^(no|false|inactive)$/i.test(String(data[i][activeIdx]))) continue;
    if (String(data[i][pinIdx]).trim() === pin) return { name: String(data[i][nameIdx]).trim() };
  }
  return null;
}

function isAdminName_(name) {
  return prop_('ADMIN_NAMES').split(',').map(norm_).indexOf(norm_(name)) !== -1;
}

// ---------------------------------------------------------------------------
// Data helpers
// ---------------------------------------------------------------------------
function ss_() { return SpreadsheetApp.openById(prop_('SHEET_ID')); }

function prop_(k) {
  var v = PropertiesService.getScriptProperties().getProperty(k);
  return (v === null || v === '') ? (DEFAULTS[k] || '') : v;
}

function readTable_(sh) {
  var last = sh.getLastRow();
  if (last < 2) return { headers: sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0], rows: [] };
  var data = sh.getRange(1, 1, last, sh.getLastColumn()).getDisplayValues();
  var headers = data[0];
  var rows = [];
  for (var i = 1; i < data.length; i++) {
    if (data[i].join('') === '') continue;
    var o = { _row: i + 1 };
    headers.forEach(function (hh, j) { o[hh] = data[i][j]; });
    rows.push(o);
  }
  return { headers: headers, rows: rows };
}

function appendRow_(sh, obj) {
  var headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  var row = headers.map(function (hh) { return obj[hh] === undefined ? '' : obj[hh]; });
  sh.appendRow(row);
  // Keep text fields as text (phone numbers, IDs, codes).
  sh.getRange(sh.getLastRow(), 1, 1, headers.length).setNumberFormat('@').setValues([row.map(String)]);
}

function updateRow_(sh, rowNum, obj) {
  var headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  Object.keys(obj).forEach(function (k) {
    var c = headers.indexOf(k);
    if (c !== -1) sh.getRange(rowNum, c + 1).setNumberFormat('@').setValue(String(obj[k]));
  });
}

function updateReferral_(rowNum, obj) { updateRow_(ss_().getSheetByName(TAB_REFERRALS), rowNum, obj); }

function setCell_(tab, rowNum, header, value) {
  var o = {}; o[header] = value; updateRow_(ss_().getSheetByName(tab), rowNum, o);
}

function findReferral_(col, value) {
  if (!value) return null;
  var rows = readTable_(ss_().getSheetByName(TAB_REFERRALS)).rows;
  for (var i = 0; i < rows.length; i++) if (rows[i][col] === value) return rows[i];
  return null;
}

function affFromRow_(r) {
  return {
    _row: r._row, id: r['Affiliate ID'], code: r['Referral Code'], name: r['Name'], company: r['Company'],
    email: String(r['Email']).toLowerCase(), pinHash: r['PIN Hash'],
    active: r['Active'] === 'Yes' || r['Active'] === 'TRUE' || r['Active'] === true
  };
}

function findAffiliateBy_(col, value) {
  if (!value) return null;
  var rows = readTable_(ss_().getSheetByName(TAB_AFFILIATES)).rows;
  for (var i = 0; i < rows.length; i++) {
    var v = col === 'Email' ? String(rows[i][col]).toLowerCase() : rows[i][col];
    if (v === value) return affFromRow_(rows[i]);
  }
  return null;
}

function findAffiliateByCode_(code) {
  code = String(code || '').trim();
  if (!/^[A-Za-z0-9]{6,20}$/.test(code)) return null;
  return findAffiliateBy_('Referral Code', code);
}

function referralLink_(code) { return prop_('SITE_URL') + '/refer.html?a=' + encodeURIComponent(code); }

function audit_(actor, action, ref, details) {
  try {
    ss_().getSheetByName(TAB_AUDIT).appendRow([fmt_(new Date()), actor, action, ref, details || '']);
  } catch (err) { console.error(err); }
}

// ---------------------------------------------------------------------------
// Security helpers
// ---------------------------------------------------------------------------
function hashPin_(pin) {
  var bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, prop_('PIN_SALT') + '|' + pin);
  return bytes.map(function (b) { return ('0' + (b & 255).toString(16)).slice(-2); }).join('');
}

function randomCode_(n) {
  var chars = 'ABCDEFGHJKLMNPQRSTUVWXYZabcdefghijkmnpqrstuvwxyz23456789';
  var s = '';
  while (s.length < n) {
    var bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, Utilities.getUuid() + Math.random());
    for (var i = 0; i < bytes.length && s.length < n; i++) {
      var v = bytes[i] & 255;
      if (v < 224) s += chars.charAt(v % 56);
    }
  }
  return s;
}

function randomPin_() {
  var bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, Utilities.getUuid());
  var n = ((bytes[0] & 255) << 16 | (bytes[1] & 255) << 8 | (bytes[2] & 255)) % 900000 + 100000;
  return String(n);
}

function issueToken_(kind, value) {
  var t = randomCode_(40);
  CacheService.getScriptCache().put(kind + '_tok_' + t, value, 6 * 3600);
  return t;
}

function checkToken_(kind, token) {
  if (!token || !/^[A-Za-z0-9]{40}$/.test(String(token))) return null;
  return CacheService.getScriptCache().get(kind + '_tok_' + token);
}

function tooManyAttempts_(key) { return Number(CacheService.getScriptCache().get('att_' + key) || 0) >= 5; }
function noteAttempt_(key) {
  var c = CacheService.getScriptCache();
  c.put('att_' + key, String(Number(c.get('att_' + key) || 0) + 1), 900);
}
function clearAttempts_(key) { CacheService.getScriptCache().remove('att_' + key); }

// Rejects notes that look like SSNs, account/card numbers or credit scores.
function looksSensitive_(s) {
  if (!s) return false;
  if (/\b\d{3}-?\d{2}-?\d{4}\b/.test(s)) return true;          // SSN pattern
  if (/\d[\d\s-]{8,}\d/.test(s)) return true;                    // long digit runs (accounts, cards)
  if (/\b(ssn|social security|acct|account\s*(#|no|number))\b/i.test(s)) return true;
  if (/\b(credit\s*score|fico|score)\D{0,12}[3-8]\d{2}\b/i.test(s)) return true;
  return false;
}

// ---------------------------------------------------------------------------
// Formatting helpers
// ---------------------------------------------------------------------------
function fmt_(d) { return Utilities.formatDate(d, TZ, "hh:mm:ss a z, MMMM d, yyyy"); }

function parseFmt_(s) {
  // Parses "01:12:05 PM CST, October 17, 2026".
  var m = String(s || '').match(/^(\d{2}):(\d{2}):(\d{2}) (AM|PM) \w+, (\w+) (\d{1,2}), (\d{4})$/);
  if (!m) { var d = new Date(s); return isNaN(d) ? null : d; }
  var months = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
  var h = Number(m[1]) % 12 + (m[4] === 'PM' ? 12 : 0);
  return new Date(Number(m[7]), months.indexOf(m[5]), Number(m[6]), h, Number(m[2]), Number(m[3]));
}

function dateOnly_(s) {
  if (!s) return '';
  var m = String(s).match(/(\w+ \d{1,2}, \d{4})$/);
  if (m) return m[1];
  var d = new Date(s);
  return isNaN(d) ? String(s) : Utilities.formatDate(d, TZ, 'MMMM d, yyyy');
}

function fmtPhone_(p) {
  p = String(p).replace(/[^0-9]/g, '').slice(-10);
  return p.length === 10 ? '(' + p.slice(0, 3) + ') ' + p.slice(3, 6) + '-' + p.slice(6) : p;
}

function clean_(v, max) {
  return String(v === undefined || v === null ? '' : v).replace(/[\u0000-\u001f]/g, ' ').trim().slice(0, max || 200);
}

function norm_(v) { return String(v || '').toLowerCase().replace(/[^a-z0-9]/g, ''); }

function esc_(s) {
  return String(s === undefined || s === null ? '' : s)
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

function p_(html) { return '<p style="margin:0 0 12px">' + html + '</p>'; }

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
