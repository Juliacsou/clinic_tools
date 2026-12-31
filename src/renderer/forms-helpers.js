'use strict';

if (!window.clinicAPI) {
  fatal(new Error('The local application bridge did not initialize. Please use the updated build.'));
}

// ---------------- Referral Follow-Up ----------------
const STATUSES = ['Awaiting 1st contact', 'Awaiting 2nd contact', 'Awaiting 3rd contact', 'Call referring doctor', 'Referring doctor contacted', 'Letter sent', 'Scheduled', 'Not booked'];

function referralLastContact(r) {
  for (const p of ['3rd', '2nd', '1st']) {
    if (r[`${p} Contact - Date/Time`]) return { date: r[`${p} Contact - Date/Time`], comment: r[`${p} Contact - Comment`] || '' };
  }
  return { date: '', comment: '' };
}

function referralPersonValues(r = {}) {
  const patient = String(r['Patient Name'] || '').trim() || '[patient name]';
  const doctorRaw = String(r['Referring Doctor'] || '').trim();
  const doctor = doctorRaw ? (doctorRaw.toLowerCase().startsWith('dr.') || doctorRaw.toLowerCase().startsWith('dr ') ? doctorRaw : `Dr. ${doctorRaw}`) : 'Dr. [Dr name]';
  const office = String(r['Office Name'] || '').trim() || '[office name]';
  return { patient, doctor, office };
}

function referralContactScript(attempt, r = {}) {
  const { patient, doctor, office } = referralPersonValues(r);
  if (Number(attempt) === 1) {
    const text = `Good afternoon! This is Julia with the Visual Health and Learning Center, I hope all is well. We received a referral from ${doctor} at ${office} to get ${patient} scheduled for additional testing for vision dysfunction that cannot be corrected with eyeglasses alone. I'm going to give you a call in a moment, but if this time doesn't work for you, please text me back and let me know what time & day works best.`;
    const call = `Good morning/afternoon, this is Julia with Visual Health & Learning Center calling regarding a referral that we received from ${doctor}/${office} regarding ${patient}. It looks like here we need to schedule an additional vision evaluation due to some concerns your doctor had. Do you have time to take care of that right now?`;
    const vm = `Good morning/afternoon, this is Julia with Visual Health & Learning Center calling regarding a referral that we received from ${doctor}/${office} regarding ${patient}. It looks like here we need to schedule an additional vision evaluation due to some concerns your doctor had regarding ${patient}'s vision. Please give us a call back at (407) 277-5729 at your earliest convenience to get that scheduled. Thank you and we look forward to hearing from you.`;
    return `<div class="contact-script"><h4>1st Contact Script</h4><details><summary>Text before calling</summary><div class="script-copy-row"><button type="button" class="copy-btn copy-script-btn" data-copy-text="${encodeURIComponent(text)}">Copy message</button></div><p>${esc(text)}</p></details><details open><summary>Phone call</summary><p>${esc(call)}</p></details><details><summary>Voicemail</summary><p>${esc(vm)}</p></details></div>`;
  }
  if (Number(attempt) === 2) {
    const call = `Good morning/afternoon, this is Julia with Visual Health and Learning Center following up regarding a referral we received from ${doctor}/${office} to get ${patient} scheduled with us. I just wanted to touch base and see if that was something you were still interested in?`;
    const vm = `Good morning/afternoon, this is Julia with Visual Health and Learning Center following up regarding a referral we received from ${doctor}/${office} to get ${patient} scheduled with us. If this is something that you're still interested in, please give us a call back at (407) 277-5729 at your earliest convenience to get that scheduled. Thank you and we look forward to hearing from you!`;
    return `<div class="contact-script"><h4>2nd Contact — Follow-Up Script</h4><details open><summary>Phone call</summary><p>${esc(call)}</p></details><details><summary>Voicemail</summary><p>${esc(vm)}</p></details></div>`;
  }
  const call = `Good morning/afternoon, this is Julia with Visual Health and Learning Center following up regarding a referral we received from ${doctor}/${office} to get ${patient} scheduled with us. I just wanted to touch base and see if that was something you were still interested in?`;
  const vm = `Good morning/afternoon, this is Julia with Visual Health and Learning Center, just reaching out for a final time regarding the referral we received from ${doctor}/${office} to get ${patient} scheduled with us. If an additional vision evaluation is something that you're still interested in, or if you do decide sometime in the future that you are in need of our services, please feel free to give us a call at (407) 277-5729 at your earliest convenience and I'd be happy to help getting you on the books. Thank you and we hope to hear from you!`;
  return `<div class="contact-script"><h4>3rd Contact — Final Follow-Up Script</h4><details open><summary>Phone call</summary><p>${esc(call)}</p></details><details><summary>Voicemail</summary><p>${esc(vm)}</p></details></div>`;
}

async function renderReferralForm(rowNumber = null) {
  setHeader('Referral Follow-Up');
  let r = {};
  if (rowNumber) {
    try { r = await window.clinicAPI.getReferral(rowNumber); } catch (e) { fatal(e, renderReferralHome); return; }
    if (!r) { showToast('Referral not found.', 'error'); return; }
  }
  const grades = ['Preschool', 'PreKindergarten', 'Kindergarten', '1st', '2nd', '3rd', '4th', '5th', '6th', '7th', '8th', '9th', '10th', '11th', '12th', 'College'];
  appEl.innerHTML = `<div class="form-shell"><div class="section-heading"><div><h1>${rowNumber ? 'Edit Referral' : 'New Referral'}</h1><p class="muted">Referral details, demographics, follow-up information and documents are stored together.</p></div>${!rowNumber ? `<button type="button" class="btn" id="importReferralJsonBtn">Import Referral JSON</button>` : ''}</div>${!rowNumber ? `<div class="json-import-card" id="referralJsonPanel" hidden><h3>Import Referral JSON</h3><p class="muted small">Paste the JSON generated from the referral image, review the preview, then fill the form.</p><textarea id="referralJsonInput" rows="9" placeholder='{"patient_name":"...","dob":"MM/DD/YYYY",...}'></textarea><div class="inline-actions"><button type="button" class="btn" id="previewReferralJson">Preview</button><button type="button" class="btn btn-primary" id="applyReferralJson" disabled>Use These Values</button></div><div id="referralJsonPreview" class="json-preview"></div></div>` : ''}<form id="refForm" class="form-card">
  <h2>Patient & Referral</h2><div class="grid three"><label>Date${dateTextInput('Date', r?.['Date'] || todayIso())}</label><label>Patient Name *<input type="text" required name="Patient Name" value="${formValue(r, 'Patient Name')}"></label><label>Age<input type="number" min="0" max="130" name="Age" value="${formValue(r, 'Age')}"></label><label>DOB${dateTextInput('DOB', r?.['DOB'])}</label><label>Parent Name<input name="Parent Name" value="${formValue(r, 'Parent Name')}"></label><label>Phone<input name="Phone" value="${formValue(r, 'Phone')}"></label><label class="span-2">Email<input type="email" name="Email" value="${formValue(r, 'Email')}"></label><label>Grade<select name="Grade"><option value=""></option>${grades.map(x => `<option ${r?.['Grade'] === x ? 'selected' : ''}>${x}</option>`).join('')}</select></label><label>Referring Doctor<input name="Referring Doctor" value="${formValue(r, 'Referring Doctor')}" placeholder="Doctor name"></label><label>Referring Doctor Phone<input name="Referring Doctor Phone" value="${formValue(r, 'Referring Doctor Phone')}" placeholder="Doctor office phone"></label><label>Office Name<input name="Office Name" value="${formValue(r, 'Office Name')}" placeholder="Referring office"></label><label class="span-2">Recommended Evaluation<input type="text" name="Recommended Evaluation" value="${formValue(r, 'Recommended Evaluation')}"></label><label class="span-3" style="display:flex;align-items:center;gap:8px;margin-top:4px;"><input type="checkbox" name="Amblyopia/Strabismus" ${String(r?.['Amblyopia/Strabismus'] || '').toLowerCase() === 'yes' ? 'checked' : ''} style="width:auto;margin:0;"><span><strong>Amblyopia / Strabismus (Amb/Strab)</strong></span></label><label class="span-3">Patient/Parent Concerns or Symptoms<textarea name="Patient/Parent Concerns or Symptoms" rows="4">${formValue(r, 'Patient/Parent Concerns or Symptoms')}</textarea></label><label class="span-3 file-field">Referral Files (up to 3 PDFs)<div class="file-picker"><input id="pdfName" readonly value="${esc(r?._pdf_files?.length ? r._pdf_files.map(x => x.name).join(', ') : '')}" placeholder="No PDFs selected"><button type="button" id="choosePdf" class="btn">Choose PDFs</button></div><span class="field-help">You can attach 1 to 3 PDF files to the same patient.</span></label></div>
  <h2>Contact Attempts</h2>${['1st', '2nd', '3rd'].map(p => `<div class="contact-edit-row"><label>${p} Contact - Date/Time<input type="text" autocomplete="off" placeholder="MM/DD/YYYY hh:mm AM/PM" name="${p} Contact - Date/Time" value="${esc(usDateTimeValue(r?.[`${p} Contact - Date/Time`]))}"></label><label>Comment<textarea name="${p} Contact - Comment" rows="3">${formValue(r, `${p} Contact - Comment`)}</textarea></label></div>`).join('')}
  <h2>Next Steps</h2><div class="grid three"><label>Call Referring Dr.${dateTextInput('Call Referring Dr.', r?.['Call Referring Dr.'])}</label><label>Letter to Patient${dateTextInput('Letter to Patient', r?.['Letter to Patient'])}</label><label>Thank You Letter${dateTextInput('Thank You Letter', r?.['Thank You Letter'])}</label><label class="span-3">Reason for Not Booking<textarea name="Reason for Not Booking" rows="4">${formValue(r, 'Reason for Not Booking')}</textarea></label></div><div class="form-actions"><button type="button" id="cancelBtn" class="btn btn-ghost">Cancel</button><button type="submit" class="btn btn-primary">${rowNumber ? 'Save Changes' : 'Save Referral'}</button></div></form></div>`;
  if (!rowNumber) {
    const importBtn = document.getElementById('importReferralJsonBtn'), panel = document.getElementById('referralJsonPanel'), preview = document.getElementById('referralJsonPreview'), apply = document.getElementById('applyReferralJson');
    let mappedJson = null;
    const mapJson = (obj) => {
      const pick = (...keys) => { for (const k of keys) if (obj[k] !== undefined && obj[k] !== null) return obj[k]; return ''; };
      return { 'Date': pick('referral_date', 'date', 'Date'), 'Patient Name': pick('patient_name', 'patientName', 'Patient Name'), 'Age': pick('age', 'Age'), 'DOB': pick('dob', 'DOB'), 'Parent Name': pick('parent_name', 'parentName', 'Parent Name'), 'Phone': pick('phone', 'Phone'), 'Email': pick('email', 'Email'), 'Grade': pick('grade', 'Grade'), 'Referring Doctor': pick('referring_doctor', 'doctor_name', 'referringDoctor', 'Referring Doctor'), 'Office Name': pick('office_name', 'officeName', 'Office Name'), 'Referring Doctor Phone': pick('referring_doctor_phone', 'doctor_phone', 'referringDoctorPhone', 'Referring Doctor Phone'), 'Recommended Evaluation': pick('recommended_evaluation', 'recommendedEvaluation', 'Recommended Evaluation'), 'Amblyopia/Strabismus': (pick('amblyopia_strabismus', 'amb_strab', 'amblyopia', 'strabismus') ? 'Yes' : ''), 'Patient/Parent Concerns or Symptoms': pick('concerns_symptoms', 'parent_concerns', 'symptoms', 'Patient/Parent Concerns or Symptoms') };
    };
    importBtn.onclick = () => { panel.hidden = !panel.hidden; };
    document.getElementById('previewReferralJson').onclick = () => {
      try {
        const obj = JSON.parse(document.getElementById('referralJsonInput').value);
        mappedJson = mapJson(obj);
        const rows = Object.entries(mappedJson).filter(([, v]) => String(v ?? '').trim()).map(([k, v]) => `<div><span>${esc(k)}</span><strong>${esc(v)}</strong></div>`).join('');
        preview.innerHTML = rows || '<p class="muted">No recognized fields were found.</p>';
        apply.disabled = !rows;
      } catch (e) {
        mappedJson = null;
        apply.disabled = true;
        preview.innerHTML = `<div class="flash error">Invalid JSON: ${esc(errorMessage(e))}</div>`;
      }
    };
    apply.onclick = () => {
      if (!mappedJson) return;
      const form = document.getElementById('refForm');
      for (const [k, v0] of Object.entries(mappedJson)) {
        if (v0 === undefined || v0 === null || String(v0).trim() === '') continue;
        let v = String(v0);
        if (k === 'Date' || k === 'DOB') { const iso = v.match(/^\d{4}-\d{2}-\d{2}$/) ? usDateValue(v) : v; v = iso; }
        const el = form.elements.namedItem(k);
        if (el) {
          if (el.type === 'checkbox') el.checked = String(v).toLowerCase() === 'yes' || v === true || v === '1';
          else el.value = v;
        }
      }
      panel.hidden = true;
      showToast('Referral fields filled from JSON. Please review before saving.');
    };
  }
  let pdfPaths = [];
  const existingPdfCount = r?._pdf_files?.length || 0;
  document.getElementById('choosePdf').onclick = async () => {
    try {
      const picked = await window.clinicAPI.chooseReferralPdfs();
      if (!picked?.length) return;
      if (existingPdfCount + picked.length > 3) { showToast(`This patient can have at most 3 referral PDFs. ${3 - existingPdfCount} slot(s) remain.`, 'error'); return; }
      pdfPaths = picked;
      const existingNames = r?._pdf_files?.map(x => x.name) || [];
      document.getElementById('pdfName').value = [...existingNames, ...picked.map(p => p.split(/[\\/]/).pop())].join(', ');
    } catch (e) { showToast(errorMessage(e), 'error'); }
  };
  document.getElementById('cancelBtn').onclick = () => rowNumber ? renderReferralDetail(rowNumber) : renderReferralHome();
  document.getElementById('refForm').onsubmit = async e => {
    e.preventDefault();
    const data = Object.fromEntries(new FormData(e.currentTarget).entries());
    data['Amblyopia/Strabismus'] = e.currentTarget.elements['Amblyopia/Strabismus']?.checked ? 'Yes' : 'No';
    try {
      normalizeDates(data, [['Date', 'Date'], ['DOB', 'DOB'], ['Call Referring Dr.', 'Call Referring Dr.'], ['Letter to Patient', 'Letter to Patient'], ['Thank You Letter', 'Thank You Letter']]);
      for (const p of ['1st', '2nd', '3rd']) data[`${p} Contact - Date/Time`] = parseUsDateTime(data[`${p} Contact - Date/Time`], `${p} Contact - Date/Time`);
    } catch (err) { showToast(errorMessage(err), 'error'); return; }
    data._pdfSourcePaths = pdfPaths;
    try {
      const guard = rowNumber && window.UX ? window.UX.rowGuard(r) : null;
      const res = rowNumber ? await window.clinicAPI.updateReferral(rowNumber, data, guard) : await window.clinicAPI.createReferral(data);
      if (res?.moveWarnings?.length) showToast(`${rowNumber ? 'Referral updated' : 'Referral saved'}, but ${res.moveWarnings.join(' ')}`, 'error');
      else showToast(rowNumber ? 'Referral updated. PDFs moved to clinic data.' : 'Referral saved. PDFs moved to clinic data.');
      renderReferralDetail(rowNumber || res.rowNumber);
    } catch (err) { showToast(errorMessage(err), 'error'); }
  };
}

// ---------------- Exam Cancelations ----------------
function cancellationScriptPanel() {
  return `<section class="script-workflow-card">
  <div class="script-workflow-head"><div><h2>Cancellation / No-Show Script</h2><p class="muted small">Use this policy when the same exam has been cancelled or no-showed for the second time in a row.</p></div></div>
  <div class="policy-note"><strong>Policy:</strong> When a patient cancels or no-shows for an exam for the second time in a row, we generally require full payment for the appointment in order to reschedule. In the case of a Parent Conference (PC), we may require an additional fee before rescheduling.</div>
  <div class="spoken-script"><span class="script-label">What to say when they call to cancel the second appointment</span><p>“Of course, I can cancel that appointment for you. I did want to let you know that this is the second time this particular appointment has been cancelled. Because we reserve a significant amount of time specifically for your appointment, if you would like to reschedule, we will need to collect the full non-refundable appointment fee in order to reschedule.”</p></div>
  <p class="muted small"><strong>If the patient already no-showed:</strong> explain the policy when they call back to reschedule. The goal is to politely explain the policy, set expectations before another appointment is reserved, and make sure they are committed to coming next time.</p>
  <p class="muted small"><strong>If you are unsure whether the policy applies:</strong> ask before rescheduling the patient or collecting payment.</p>
</section>`;
}

function cancellationFormFields(r = {}) {
  return `<h2>Patient & Original Appointment</h2><div class="grid three"><label>Patient Name *<input name="patientName" required value="${esc(r.patientName || '')}"></label><label>Age<input type="number" min="0" max="130" name="age" value="${esc(r.age || '')}"></label><label>Exam Type<select name="examType"><option value=""></option>${['VDE', 'VIP', '99203', 'Parent Conference (PC)', 'Other'].map(x => `<option ${r.examType === x ? 'selected' : ''}>${x}</option>`).join('')}</select></label><label>Original Appointment Date${dateTextInput('originalAppointmentDate', r.originalAppointmentDate || '')}</label><label class="span-2">Referral Source<input name="referralSource" value="${esc(r.referralSource || '')}" placeholder="Doctor / office, personal referral, etc."></label></div>
  <h2>Cancellation / No-Show</h2><div class="grid two"><label>Date${dateTextInput('cancellationDate', r.cancellationDate || '', true)}</label><label>Event Type *<select name="eventType" required><option value=""></option><option ${r.eventType === 'Cancelled' ? 'selected' : ''}>Cancelled</option><option ${r.eventType === 'No-show' ? 'selected' : ''}>No-show</option></select></label><label class="checkbox-card"><input type="checkbox" name="secondOccurrence" value="YES" ${String(r.secondOccurrence || '').toUpperCase() === 'YES' ? 'checked' : ''}><span><strong>Second cancellation / no-show</strong><small>Check only if this is the second time in a row for this appointment.</small></span></label><label class="span-2">Cancellation Reason *<textarea name="cancellationReason" required placeholder="Why did the patient cancel / miss the appointment?">${esc(r.cancellationReason || '')}</textarea></label></div>`;
}

function cancellationAttemptScript(attempt, r) {
  const patient = String(r.patientName || '').trim() || '[Child’s Name]';
  const text = "Hi, this is Julia from the Visual Health & Learning Center. I'm going to be calling you shortly to assist with rescheduling your appointment with us. If now is not a good time, please let me know when you would be available to talk. Thank you so much.";
  const call = `Hi, this is Julia calling from Visual Health & Learning Center. I’m reaching out about rescheduling ${patient}’s vision evaluation. When you originally contacted us, you mentioned that ${patient} was having difficulty with __________. I wanted to check in and see if that is still something you’re noticing or concerned about.`;
  const referred = `I also see that Dr. ________ at ________ referred ${patient} to our office for an evaluation.`;
  const closing = `Our doctors asked me to reach out to some of the families who weren’t able to complete their evaluations to see how the children are doing and whether we can help get them evaluated.`;
  const vm = `Hi, this is Julia calling from Visual Health & Learning Center regarding ${patient}. Our doctors asked me to follow up with you about the vision evaluation you had previously scheduled with our office. We wanted to check in and see how ${patient} is doing and whether we can help get the evaluation rescheduled. Please give me a call back at 407-277-5729. Again, this is Julia from Visual Health & Learning Center. We look forward to speaking with you.`;
  return `<div class="contact-script"><h4>${attempt === 1 ? '1st' : attempt === 2 ? '2nd' : '3rd'} Contact Scripts</h4><p class="muted small">Before calling, review the Initial Contact Form in Crystal to personalize the family’s original concerns.</p>${attempt === 1 ? `<details><summary>Message before first call</summary><div class="script-copy-row"><button type="button" class="copy-btn copy-script-btn" data-copy-text="${encodeURIComponent(text)}">Copy message</button></div><p>${esc(text)}</p></details>` : ''}<details open><summary>Phone call</summary><p>${esc(call)}</p><p><strong>If referred, add:</strong> ${esc(referred)}</p><p>${esc(closing)}</p></details><details><summary>Voicemail</summary><p>${esc(vm)}</p></details></div>`;
}

// ---------------- New Patient Setup ----------------
function emailDateText(v) {
  if (!v) return '';
  const raw = String(v).trim();
  let y, m, d;
  let a = raw.match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (a) { y = +a[1]; m = +a[2]; d = +a[3]; }
  else { a = raw.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/); if (!a) return raw; m = +a[1]; d = +a[2]; y = +a[3]; }
  const dt = new Date(y, m - 1, d);
  if (Number.isNaN(dt.getTime())) return raw;
  const suffix = (d % 10 === 1 && d % 100 !== 11) ? 'st' : (d % 10 === 2 && d % 100 !== 12) ? 'nd' : (d % 10 === 3 && d % 100 !== 13) ? 'rd' : 'th';
  return `${dt.toLocaleDateString('en-US', { weekday: 'long' })}, ${dt.toLocaleDateString('en-US', { month: 'long' })} ${d}${suffix}`;
}
function emailTimeText(v) { const x = time12Value(v); if (!x) return ''; return x.replace(/^0/, '').toLowerCase(); }
function setupAppointmentPhrase(dateValue, timeValue) {
  const d = emailDateText(dateValue), t = emailTimeText(timeValue).replace(/\s+(am|pm)$/i, '$1');
  if (!d || !t) return '';
  return `${d} at ${t}`;
}

function renderSetupForm(rowNumber = null, r = {}) {
  const isEdit = !!rowNumber;
  setHeader('New Patient Setup');
  const doctorOpts = ['Dr. McDermed', 'Dr. Chi'];
  const birthSexOpts = ['Male', 'Female'];
  const pcOpts = [
    ['In-Person', 'In-Person'],
    ['Virtual Requested', 'Virtual Requested (pending approval)']
  ];
  const initialCheck = evaluatePatientNameCoherence(r.patientName, r.firstName, r.lastName);
  const showFillSetupName = !!(String(r.patientName || '').trim() && !String(r.firstName || '').trim() && !String(r.lastName || '').trim());
  appEl.innerHTML = `<div class="form-shell"><div class="section-heading"><div><a class="back" id="backSetup">← Back to New Patient Setup</a><h1>${isEdit ? 'Edit Patient Setup' : 'Add Patient to New Patient Setup'}</h1><p class="muted">Use this only when a patient needs to be added manually.</p></div></div><form id="setupForm" class="form-card"><h2>Patient Information</h2><div class="grid three"><label>Initial Contact Date${dateTextInput('initialContactDate', r.initialContactDate || '')}</label><label>Scheduled On${dateTextInput('scheduledOn', r.scheduledOn || todayIso())}</label><label>Patient Name *<input name="patientName" required value="${esc(r.patientName || '')}"></label><label>First Name<input name="firstName" value="${esc(r.firstName || '')}"></label><label>Last Name<input name="lastName" value="${esc(r.lastName || '')}"></label><label>Birth Sex<select name="birthSex"><option value=""></option>${birthSexOpts.map(x => `<option value="${x}"${selectedAttr(r.birthSex, x)}>${x}</option>`).join('')}</select></label><div class="span-3 setup-name-tools"><button type="button" class="btn btn-sm" id="fillSetupNameFromPatient"${showFillSetupName ? '' : ' hidden'}>Fill First &amp; Last from Patient Name</button><div class="name-mismatch-warn" id="setupNameMismatchWarn" role="status"${initialCheck.coherent ? ' hidden' : ''}><span id="setupNameMismatchText">${initialCheck.coherent ? '' : esc(initialCheck.reason)}</span><button type="button" class="btn btn-sm" id="syncSetupNameToPatient">Sync Patient Name</button></div></div><label>Age<input type="number" min="0" max="130" name="age" value="${esc(r.age || '')}"></label><label>DOB${dateTextInput('dob', r.dob || '')}</label><label>Parent Name<input name="parentName" value="${esc(r.parentName || '')}"></label><label>Phone<input name="phone" value="${esc(r.phone || '')}"></label><label>Email<input name="email" value="${esc(r.email || '')}"></label><label>Grade<input name="grade" value="${esc(r.grade || '')}"></label><label>Referral Source<input name="referralSource" value="${esc(r.referralSource || '')}"></label><label>Amblyopia / Strabismus<select name="amblyopiaStrabismus"><option value="No">No</option><option value="Yes" ${String(r.amblyopiaStrabismus || '').toLowerCase() === 'yes' ? 'selected' : ''}>Yes</option></select></label></div><h2>Appointments &amp; Administrative Details</h2><div class="grid three"><label>Exam Type<input name="examType" value="${esc(r.examType || '')}"></label><label>Exam Doctor<select name="examDoctor"><option value=""></option>${doctorOpts.map(x => `<option value="${x}"${selectedAttr(r.examDoctor, x)}>${x}</option>`).join('')}</select></label><label>Vision Therapist<input name="visionTherapist" value="${esc(r.visionTherapist || '')}" placeholder="Technical exam therapist (VIP/VDE)"></label><label>Exam Date${dateTextInput('examDate', r.examDate || '')}</label><label>Exam Time${timeTextInput('examTime', r.examTime || '')}</label><label>Parent Meeting Date${dateTextInput('parentMeetingDate', r.parentMeetingDate || '')}</label><label>Parent Meeting Time${timeTextInput('parentMeetingTime', r.parentMeetingTime || '')}</label><label>PC Type / Request<select name="pcTypeRequest"><option value=""></option>${pcOpts.map(([v, l]) => `<option value="${v}"${selectedAttr(r.pcTypeRequest, v)}>${l}</option>`).join('')}</select></label><label class="span-3">Scheduling Notes / Observations<textarea name="schedulingNotes" rows="3">${esc(r.schedulingNotes || '')}</textarea></label></div><h2>Setup Tracking</h2><div class="grid three"><label>Add Patient to Crystal<select name="addPatientCrystal"><option value=""></option><option value="YES" ${String(r.addPatientCrystal).toUpperCase() === 'YES' ? 'selected' : ''}>YES</option></select></label><label>Schedule Patient on Crystal<select name="schedulePatientCrystal"><option value=""></option><option value="YES" ${String(r.schedulePatientCrystal).toUpperCase() === 'YES' ? 'selected' : ''}>YES</option></select></label><label>Send Initial Email<select name="sendInitialEmail"><option value=""></option><option value="YES" ${String(r.sendInitialEmail).toUpperCase() === 'YES' ? 'selected' : ''}>YES</option></select></label><label class="span-3">Notes<textarea name="notes">${esc(r.notes || '')}</textarea></label></div><div class="form-actions"><button type="button" class="btn" id="cancelSetupForm">Cancel</button><button type="submit" class="btn btn-primary">${isEdit ? 'Save Changes' : 'Add Patient'}</button></div></form></div>`;
  document.getElementById('backSetup').onclick = renderSetupLanding;
  document.getElementById('cancelSetupForm').onclick = renderSetupLanding;
  const setupForm = document.getElementById('setupForm');
  const pName = setupForm?.querySelector('[name=patientName]');
  const fName = setupForm?.querySelector('[name=firstName]');
  const lName = setupForm?.querySelector('[name=lastName]');
  const fillBtn = document.getElementById('fillSetupNameFromPatient');
  const mismatchBox = document.getElementById('setupNameMismatchWarn');
  const mismatchText = document.getElementById('setupNameMismatchText');
  const syncBtn = document.getElementById('syncSetupNameToPatient');
  let lastComposed = composePatientName(r.firstName, r.lastName);
  const syncSetupNameUi = () => {
    if (!pName || !fName || !lName) return;
    if (fillBtn) fillBtn.hidden = !(pName.value.trim() && !fName.value.trim() && !lName.value.trim());
    const check = evaluatePatientNameCoherence(pName.value, fName.value, lName.value);
    if (mismatchBox) mismatchBox.hidden = check.coherent;
    if (mismatchText) mismatchText.textContent = check.coherent ? '' : check.reason;
  };
  const syncSetupName = () => {
    if (!pName || !fName || !lName) return;
    const next = composePatientName(fName.value, lName.value);
    const cur = pName.value.trim();
    if (!cur || cur === lastComposed) pName.value = next;
    lastComposed = next;
    syncSetupNameUi();
  };
  if (fName) fName.addEventListener('input', syncSetupName);
  if (lName) lName.addEventListener('input', syncSetupName);
  if (pName) pName.addEventListener('input', syncSetupNameUi);
  if (fillBtn) fillBtn.onclick = () => {
    if (!pName || !fName || !lName) return;
    const split = splitNameExplicit(pName.value);
    fName.value = split.firstName;
    lName.value = split.lastName;
    lastComposed = composePatientName(split.firstName, split.lastName);
    syncSetupNameUi();
  };
  if (syncBtn) syncBtn.onclick = () => {
    if (!pName || !fName || !lName) return;
    const next = composePatientName(fName.value, lName.value);
    if (next) {
      pName.value = next;
      lastComposed = next;
      syncSetupNameUi();
    }
  };
  syncSetupNameUi();
  setupForm.onsubmit = async e => {
    e.preventDefault();
    if (pName && !pName.value.trim() && (fName?.value.trim() || lName?.value.trim())) {
      pName.value = composePatientName(fName?.value, lName?.value);
      lastComposed = pName.value;
    }
    const data = Object.fromEntries(new FormData(e.currentTarget).entries());
    const nameCheck = await resolvePatientNameCoherence(data, {
      onSync: (next) => {
        if (pName) pName.value = next;
        lastComposed = next;
        syncSetupNameUi();
      }
    });
    if (!nameCheck.ok) return;
    try {
      normalizeDates(data, [['scheduledOn', 'Scheduled On'], ['initialContactDate', 'Initial Contact Date'], ['dob', 'DOB'], ['examDate', 'Exam Date'], ['parentMeetingDate', 'Parent Meeting Date'], ['waitlistDate', 'Waitlist Date']]);
      normalizeTimes(data, [['examTime', 'Exam Time'], ['parentMeetingTime', 'Parent Meeting Time']]);
    } catch (err) { showToast(errorMessage(err), 'error'); return; }
    try {
      const guard = isEdit && window.UX ? window.UX.rowGuard(r) : null;
      if (isEdit) await window.clinicAPI.updateSetup(rowNumber, data, guard);
      else await window.clinicAPI.addSetup(data);
      showToast(isEdit ? 'Patient setup updated.' : 'Patient added to New Patient Setup.');
      renderSetupLanding();
    } catch (err) { showToast(errorMessage(err), 'error'); }
  };
}

// ---------------- Schedule Incomplete ----------------
function incompleteFollowupScript(r) {
  const parent = String(r.parentName || '').trim() || r.patientName || '[PARENT NAME]';
  const child = r.patientName || '[PATIENT NAME]';
  return `<details class="inline-reference" id="incompleteFollowupScript"><summary>Follow-up Call Script</summary><div><p>Hi ${esc(parent)}! This is Julia with Visual Health &amp; Learning Center. I hope you're doing well! I'm just following up on our previous conversation about scheduling a vision evaluation for ${esc(child)}. I wanted to check in and see if you had any additional questions or if there's anything I can help you with.</p><p>Thank you!</p></div></details>`;
}

function editIncompletePatient(rowNumber, r) {
  setHeader('Schedule Incomplete');
  appEl.innerHTML = `<div class="form-shell"><div class="section-heading"><div><a class="back" id="backEditIncomplete">← Back to ${esc(r.patientName)}</a><h1>Edit Patient Information</h1><p class="muted">Edit patient details without changing the scheduling status or initial contact date.</p></div></div><form class="form-card" id="editIncompleteForm"><div class="grid three">
    <label>Patient Name *<input name="patientName" required value="${esc(r.patientName)}"></label><label>Age<input type="number" min="0" max="130" name="age" value="${esc(r.age)}"></label><label>DOB${dateTextInput('dob', r.dob)}</label>
    <label>Parent Name<input name="parentName" value="${esc(r.parentName)}"></label><label>Phone<input name="phone" value="${esc(r.phone)}"></label><label>Email<input type="email" name="email" value="${esc(r.email)}"></label>
    <label>Grade<input name="grade" value="${esc(r.grade)}"></label><label>Referral Source<input name="referralSource" value="${esc(r.referralSource)}"></label><label>Amblyopia / Strabismus<select name="amblyopiaStrabismus"><option value="No">No</option><option value="Yes" ${String(r.amblyopiaStrabismus || '').toLowerCase() === 'yes' ? 'selected' : ''}>Yes</option></select></label></div>
    <div class="form-actions"><button type="button" class="btn" id="cancelEditIncomplete">Cancel</button><button class="btn btn-primary" type="submit">Save Patient Information</button></div></form></div>`;
  document.getElementById('backEditIncomplete').onclick = () => renderIncompleteDetail(rowNumber);
  document.getElementById('cancelEditIncomplete').onclick = () => renderIncompleteDetail(rowNumber);
  document.getElementById('editIncompleteForm').onsubmit = async e => {
    e.preventDefault();
    const changes = Object.fromEntries(new FormData(e.currentTarget).entries());
    try {
      normalizeDates(changes, [['dob', 'DOB']]);
      const original = r.formData || {};
      const guard = window.UX ? window.UX.rowGuard(r) : null;
      await window.clinicAPI.updateIncomplete(rowNumber, { formData: { ...original, ...changes }, amblyopiaStrabismus: changes.amblyopiaStrabismus }, guard);
      showToast('Patient information updated.');
      renderIncompleteDetail(rowNumber);
    } catch (err) { showToast(errorMessage(err), 'error'); }
  };
}

// ---------------- Waitlist UI Helpers ----------------
let waitlistActiveSection = 'testings';
const WAITLIST_UI = {
  testings: { title: 'Testings', fields: [['date', 'Date', 'date'], ['patientName', 'Patient Name', 'text'], ['type', 'Type', 'type'], ['doctor', 'Doctor', 'doctor'], ['dayTimePref', 'Day/Time Pref', 'text'], ['dateScheduled', 'Date Sched.', 'dateText'], ['notes', 'Notes', 'textarea']] },
  pcs: { title: "PC's", fields: [['date', 'Date', 'date'], ['patientName', "Patient's Name", 'text'], ['doctor', 'Doctor', 'doctor'], ['testingDate', 'Testing Date', 'dateText'], ['pcDate', 'PC Date', 'dateText'], ['note', 'Note', 'textarea'], ['contacted', 'Contacted', 'text']] },
  followup: { title: 'Follow-up', fields: [['date', 'Date', 'date'], ['patientName', "Patient's Name", 'text'], ['type', 'Type', 'text'], ['doctor', 'Doctor', 'doctor'], ['dayTimePref', 'Day/Time Pref.', 'text'], ['dateScheduled', 'Date scheduled', 'dateText'], ['request', 'Request', 'textarea'], ['notes', 'Notes', 'textarea']] },
  annuals: { title: 'Annuals', fields: [['date', 'Date', 'dateText'], ['patientName', 'Patient Name', 'text'], ['doctor', 'Doctor', 'doctor'], ['due', 'Due', 'text'], ['dateScheduled', 'Date Sched.', 'dateText'], ['notes', 'Notes', 'textarea'], ['offered', 'Offered', 'textarea']] }
};
function normalizeWaitlistSectionUI(section) { return typeof section === 'string' && WAITLIST_UI[section] ? section : 'testings'; }
function getWaitlistCfg(section) { return WAITLIST_UI[normalizeWaitlistSectionUI(section)] || WAITLIST_UI.testings; }
function waitlistVal(v) { return v === null || v === undefined ? '' : String(v); }
function waitlistDateMatches(value, from, to) {
  if (!from && !to) return true;
  if (!value) return false;
  const raw = String(value);
  let d;
  if (/^\d{4}-\d{2}-\d{2}/.test(raw)) d = new Date(raw.slice(0, 10) + 'T00:00:00');
  else { const m = raw.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/); d = m ? new Date(Number(m[3]), Number(m[1]) - 1, Number(m[2])) : new Date(raw); }
  if (Number.isNaN(d.getTime())) return false;
  try {
    if (from) { const f = new Date(parseUsDate(from, 'From') + 'T00:00:00'); if (d < f) return false; }
    if (to) { const t = new Date(parseUsDate(to, 'To') + 'T23:59:59'); if (d > t) return false; }
    return true;
  } catch { return true; }
}
function waitlistDisplayValue(value, type) {
  if (value === null || value === undefined || value === '') return '—';
  const raw = waitlistVal(value);
  return (type === 'date' || type === 'dateText') ? fmtDate(raw) : esc(raw);
}
function openingEditorHtml(o = {}) {
  return `<form id="openingForm" class="opening-form"><label>Dr<select name="doctor" required><option value=""></option><option value="Dr Jenna"${selectedAttr(o.doctor, 'Dr Jenna')}>Dr Jenna</option><option value="Dr Chi"${selectedAttr(o.doctor, 'Dr Chi')}>Dr Chi</option></select></label><label>Appointment Type<input name="appointmentType" required value="${esc(o.appointmentType || '')}"></label><label>Date${dateTextInput('date', o.date || todayIso(), true)}</label><label>Time${timeTextInput('time', o.time || '', true)}</label><div class="inline-actions"><button type="button" class="btn btn-ghost" id="cancelOpeningEdit">Cancel</button><button class="btn btn-primary">${o._row ? 'Save' : 'Add'}</button></div></form>`;
}
function waitlistFieldInput(key, label, type, r = {}) {
  const v = r[key] || '';
  if (key === 'patientName') return `<label>${esc(label)} *<input name="${key}" required value="${esc(v)}"></label>`;
  if (type === 'date') return `<label>${esc(label)}${dateTextInput(key, v || todayIso(), true)}</label>`;
  if (type === 'doctor') return `<label>${esc(label)}<select name="${key}" data-wl-doctor>${WaitlistRules.DOCTORS.map(option => `<option value="${esc(option)}"${WaitlistRules.doctorGroup(v) === option ? ' selected' : ''}>${esc(option)}</option>`).join('')}</select></label>`;
  if (type === 'type') return `<label>${esc(label)}<input name="${key}" list="wlTypes" value="${esc(v)}"><datalist id="wlTypes"><option value="VDE"><option value="VIP"><option value="NP99203"></datalist></label>`;
  if (type === 'textarea') return `<label class="span-2">${esc(label)}<textarea name="${key}" rows="3">${esc(v)}</textarea></label>`;
  const shown = /^\d{4}-\d{2}-\d{2}/.test(waitlistVal(v)) ? usDateValue(v) : v;
  return `<label>${esc(label)}<input name="${key}" value="${esc(shown)}"${type === 'dateText' ? ' placeholder="MM/DD/YYYY or text"' : ''}></label>`;
}
