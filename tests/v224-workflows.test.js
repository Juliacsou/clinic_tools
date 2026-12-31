'use strict';
const assert=require('node:assert/strict');
const fs=require('node:fs');
const path=require('node:path');
const flow=require('../src/v224-workflows');
const r={patientName:'Test Patient'};
assert.equal(flow.incompleteState({status:'Incomplete'}),'Follow-up');
assert.equal(flow.incompleteState({status:'Follow-up'}),'Follow-up');
assert.equal(flow.incompleteState({status:'No Answer'}),'No Answer');
assert.equal(flow.incompleteState({status:'Scheduled'}),'Completed');
assert.equal(flow.incompleteState({status:'Will Not Schedule'}),'Completed');
assert.equal(flow.cancellationState(r),'Follow-up');
assert.equal(flow.nextCancellationAttempt(r),1);
r.attempt1At='2026-10-23T10:00';
assert.equal(flow.nextCancellationAttempt(r),2);
r.attempt2At='2026-10-24T11:00';
assert.equal(flow.nextCancellationAttempt(r),3);
r.attempt3At='2026-10-25T12:00';
assert.equal(flow.nextCancellationAttempt(r),null);
assert.equal(flow.cancellationState(r),'No Answer After 3 Attempts');
assert.equal(flow.isCancellationClosed(r),true);
assert.equal(flow.cancellationState({followUpStatus:'Closed / Not Interested'}),'Will Not Reschedule');
assert.equal(flow.cancellationState({rescheduled:'YES',followUpStatus:'Needs Follow-Up'}),'Rescheduled');
assert.equal(flow.cancellationState({closureReason:'Will Not Reschedule'}),'Will Not Reschedule');
assert.equal(flow.cancellationState({attempt1At:'2026-10-23T10:00',followUpStatus:'Awaiting 2nd Contact'}),'Follow-up');
// Static integration checks: required UI actions and migrations must be present in the packaged source.
const readSrc=(rel)=>fs.readFileSync(path.join(__dirname,'../src',rel),'utf8');
const main=[
  readSrc('main.js'),
  readSrc('main/referrals-backend.js'),
  readSrc('main/cancellations-backend.js'),
  readSrc('main/setup-backend.js'),
  readSrc('main/incomplete-backend.js')
].join('\n');
const ui=[readSrc('renderer/forms-helpers.js'),readSrc('renderer/initial-contact.js')].join('\n');
const preload=readSrc('preload.js');
for(const key of ['migrateCancellationWorkbook','migrateSetupWorkbook','backupCancellationWorkbook(filePath)','backupSetupWorkbook()','attempt1At','attempt2At','attempt3At','scheduledOn','addCancellationAttempt'])assert.ok(main.includes(key),key);
for(const key of ['incompleteFollowupScript','editIncompletePatient','Follow-up Call Script','cancellationAttemptScript','Scheduled On'])assert.ok(ui.includes(key),key);
assert.ok(preload.includes('addCancellationContact'));
const ux1=readSrc('ux-pages.js');
const ux2=readSrc('ux-pages2.js');
assert.ok(ux1.includes("label: 'Scheduled On'"));
assert.ok(ux1.includes("label: 'No Answer'"));
assert.ok(ux1.includes('Return to Follow-up'));
assert.ok(ux1.includes("id=\"editIncomplete\""));
assert.ok(ux1.includes('window.incompleteFollowupScript(r)'));
assert.ok(ux1.includes("label: 'need follow-up'"));
assert.ok(ux2.includes('cancelContactForm'));
assert.ok(ux2.includes('cancelCloseForm'));
assert.ok(ux2.includes('api().addCancellationContact(rowNumber,payload)'));
assert.ok(ux2.includes("const CANCEL_DONE = ['Rescheduled', 'Will Not Reschedule', 'No Answer After 3 Attempts']"));
for(const key of ['markMatchingReferralScheduled','fsp.unlink(resolved)','referrals:attach-pdf'])assert.ok(main.includes(key),key);
assert.ok(preload.includes('attachReferralPdfs'));
assert.ok(ui.includes('name="_referralRow"'));
assert.ok(ux1.includes('_referralRow: rowNumber'));
assert.ok(ux1.includes('attachReferralPdfBtn'));
console.log('v2.24 workflow statuses, closure, and UI/migration integration: PASS');
