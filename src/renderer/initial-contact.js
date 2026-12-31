'use strict';

// Initial Contact intake form, clinical/call scripts, sibling/family flow, and Payment Tracking handoff.
let currentInitialForm = null;
let generatedInitialPdf = null;
var currentInitialContext = {};

function initialAmblyopiaInfo() {
  return `<details class="inline-reference"><summary>Amblyopia Information — use as needed</summary><div><p>Amblyopia is often referred to as Lazy Eye. It is a condition where one eye is reduced and it cannot be corrected with contacts or glasses. Even though the eyes may be looking at the same image, the brain does not process the visual information as well from the amblyopic eye.</p><p>It can be caused either from an eye turn (strabismus) or a significant difference in prescription between the two eyes. When there is an eye turn the two eyes are looking at different images, causing double vision. To fix this the brain will ignore (suppress) one of the images. Over time this leads to amblyopia.</p><p><strong>Slower reading rates:</strong> Studies have shown that children with amblyopia read significantly slower than those without amblyopia.</p><p><strong>Tracking ability:</strong> is reduced. It is more difficult for the amblyopic eye to track words on a page or to follow a ball when playing a sport.</p><p><strong>Eye focusing:</strong> is decreased and less accurate. This can affect the ability to copy from the board and can cause difficulty with sustained reading and near work.</p><p><strong>3-D vision, or depth perception:</strong> is affected. It can impact balance and movement; for example, kids with poor depth perception are often described as clumsy.</p><p>Treatment usually consists of wearing glasses and if necessary, patching or eye drops, and vision therapy. The purpose of the glasses is to ensure a clear, crisp image projected on the eye. Patching or eye drops are then added to force the “weaker” eye to be utilized more.</p><p>Older kids, parents are often more concerned or motivated by: Wanting to Drive – but poor depth perception causing problems; Improving Sports performance; No 3D vision - Poor depth perception; Tired of patching (been treating it for years).</p></div></details>`;
}

function initialClinicalReferenceHtml() {
  return `<details class="clinical-reference"><summary>Clinical Reference — Conditions &amp; Scheduling Guidance</summary><div class="clinical-reference-body"><h4>Vision conditions commonly evaluated / treated</h4><ul><li>Learning-related vision problems</li><li>Convergence insufficiency and other convergence disorders</li><li>Binocular vision dysfunction (difficulty using the two eyes together)</li><li>Eye tracking / oculomotor problems</li><li>Focusing / accommodative dysfunction</li><li>Visual processing delays</li><li>Visual perceptual dysfunction</li><li>Amblyopia (lazy eye)</li><li>Strabismus (eye turn)</li><li>Diplopia (double vision)</li><li>Vision problems related to concussion, stroke, or brain injury</li><li>Visual snow and other neuro-optometric rehabilitation needs</li></ul><p class="reference-goal">Our goal is to identify how the visual system is functioning beyond eyesight alone and determine whether treatment may improve comfort, efficiency, and visual performance.</p><table class="reference-table"><thead><tr><th>Condition / Concern</th><th>Notes</th></tr></thead><tbody><tr><td>Amblyopia</td><td>Common specialty condition</td></tr><tr><td>Strabismus</td><td>Common specialty condition</td></tr><tr><td>Convergence insufficiency</td><td>Common specialty condition</td></tr><tr><td>Diplopia</td><td>Common specialty condition</td></tr><tr><td>Alternating exotropia</td><td>Common specialty condition</td></tr><tr><td>Myopia</td><td>VHLC does not provide myopia-control treatment; see referral section</td></tr><tr><td>Concussion / stroke / brain injury</td><td>Schedule as a VIP appointment</td></tr><tr><td>Visual snow</td><td>VHLC provides NORT (neuro-optometric rehabilitation therapy)</td></tr></tbody></table></div></details>`;
}

async function saveInitialWaitlistIfNeeded(data) {
  if (!(data.devWaitingList || data.youngWaitingList)) return { skipped: true };
  let info = await window.clinicAPI.getWaitlistInfo();
  if (!info?.connected) {
    info = await window.clinicAPI.chooseWaitlistWorkbook();
    if (!info?.connected) throw new Error('Waitlist was selected, but no Current Waitlist Excel was connected.');
  }
  const type = normalizeExamType(data.devExamType) || (data.youngExamType ? 'NP99203' : '');
  const payload = {
    date: data.waitlistDate || todayIso(),
    patientName: data.patientName,
    type,
    doctor: data.waitlistDoctor || 'Either',
    dayTimePref: data.waitlistDayTimePref || '',
    dateScheduled: data.devExamDate || data.youngExamDate || '',
    notes: data.waitlistNotes || ''
  };
  if (!payload.type) throw new Error('Choose the Exam Type before adding this patient to the waitlist.');
  return await window.clinicAPI.addWaitlist(payload);
}

function radioPrefill(name, value, label, current) {
  return `<label class="check-option"><input type="radio" name="${name}" value="${esc(value)}"${String(current || '') === String(value) ? ' checked' : ''}><span>${label}</span></label>`;
}

function symptomCheckboxes(p = {}) {
  const items = [
    ['sym_school', 'Suddenly not doing well in school'], ['sym_losing', 'Losing place when reading'],
    ['sym_tired', 'Tired when reading'], ['sym_covers', 'Covers one eye'],
    ['sym_blurry', 'Blurry vision'], ['sym_amblyopia', 'Turned or lazy eye (Amblyopia)'],
    ['sym_headaches', 'Headaches'], ['sym_close', 'Holding reading material close'],
    ['sym_blinking', 'Excessive blinking'], ['sym_adhd', 'ADHD'],
    ['sym_academic', 'Long standing academic problems'], ['sym_reversals', 'Reversals'],
    ['sym_bumping', 'Bumping into things'], ['sym_trauma', 'Head trauma/injury'],
    ['sym_special', 'Special needs: autistic, CP, downs'], ['sym_comprehension', 'Poor reading comprehension']
  ];
  return items.map(([k, l]) => `<label class="check-option"><input type="checkbox" name="${k}"${p[k] ? ' checked' : ''}><span>${l}</span></label>`).join('');
}

const ADMIN_DOCTOR_OPTIONS = Object.freeze(['Dr. McDermed', 'Dr. Chi']);
const ADMIN_BIRTH_SEX_OPTIONS = Object.freeze(['Male', 'Female']);
const ADMIN_PC_TYPE_OPTIONS = Object.freeze([
  { value: 'In-Person', label: 'In-Person' },
  { value: 'Virtual Requested', label: 'Virtual Requested (pending approval)' }
]);
const ADMIN_FIELD_KEYS = Object.freeze(['firstName', 'lastName', 'birthSex', 'examDoctor', 'visionTherapist', 'pcTypeRequest', 'schedulingNotes']);

function composePatientName(firstName, lastName) {
  return [String(firstName || '').trim(), String(lastName || '').trim()].filter(Boolean).join(' ');
}

function splitNameExplicit(fullName) {
  const parts = String(fullName || '').trim().split(/\s+/).filter(Boolean);
  if (parts.length <= 1) return { firstName: parts[0] || '', lastName: '' };
  return { firstName: parts[0], lastName: parts.slice(1).join(' ') };
}

function normalizeNameForCompare(v) {
  return String(v || '').trim().replace(/\s+/g, ' ').toLowerCase();
}

function evaluatePatientNameCoherence(patientName, firstName, lastName) {
  const full = String(patientName || '').trim().replace(/\s+/g, ' ');
  const first = String(firstName || '').trim().replace(/\s+/g, ' ');
  const last = String(lastName || '').trim().replace(/\s+/g, ' ');
  const composed = composePatientName(first, last);
  if (!composed) {
    return { coherent: true, action: 'none', composed: '', full, reason: '' };
  }
  if (!full) {
    return { coherent: true, action: 'compose', composed, full: composed, reason: '' };
  }
  if (normalizeNameForCompare(full) === normalizeNameForCompare(composed)) {
    return { coherent: true, action: 'none', composed, full, reason: '' };
  }
  return {
    coherent: false,
    action: 'confirm',
    composed,
    full,
    reason: `Patient Name (“${full}”) does not match First + Last Name (“${composed}”).`
  };
}

async function resolvePatientNameCoherence(record, options = {}) {
  const check = evaluatePatientNameCoherence(record?.patientName, record?.firstName, record?.lastName);
  if (check.action === 'none') return { ok: true, synced: false, check };
  if (check.action === 'compose') {
    record.patientName = check.composed;
    if (typeof options.onSync === 'function') options.onSync(check.composed);
    return { ok: true, synced: true, check };
  }
  const prefix = options.labelPrefix || '';
  const confirmFn = typeof options.confirmFn === 'function'
    ? options.confirmFn
    : (window.UX && typeof window.UX.confirm === 'function'
      ? (cfg) => window.UX.confirm(cfg)
      : (cfg) => Promise.resolve(typeof confirm === 'function' ? confirm(`${cfg.title}\n\n${cfg.message}`) : false));
  const accepted = await confirmFn({
    title: `${prefix}Patient Name does not match First & Last Name`,
    message: `Patient Name is “${check.full}”, while First + Last Name is “${check.composed}”. Update Patient Name to “${check.composed}” before saving? Choose Cancel to edit the names manually.`,
    confirmLabel: 'Sync Patient Name'
  });
  if (!accepted) return { ok: false, synced: false, check };
  record.patientName = check.composed;
  if (typeof options.onSync === 'function') options.onSync(check.composed);
  return { ok: true, synced: true, check };
}

function isYoungChildExamType(v) {
  const x = String(v || '').trim().toLowerCase();
  return x === 'young child' || x === 'low functioning';
}

function getAdminSchedulingVisibility(state = {}) {
  const hasYoung = !!(state.youngExamType || state.youngExamDate || state.youngExamTime || state.youngWaitingList);
  const hasDevFields = !!(state.devExamType || state.devExamDate || state.devExamTime || state.devWaitingList || state.parentMeetingDate || state.parentMeetingTime);
  const hasDev = hasDevFields || (!!state.doctor && !hasYoung);
  const hasPc = !!(state.parentMeetingDate || state.parentMeetingTime || state.devExamType === 'VDE' || state.devExamType === 'VIP');
  const isYoungOnly = hasYoung && !hasDevFields;
  return {
    hasYoung,
    hasDevFields,
    hasDev,
    hasPc,
    isYoungOnly,
    showExamDoctor: hasYoung || hasDev || !!String(state.examDoctor || '').trim(),
    showVisionTherapist: hasDev || !!String(state.visionTherapist || '').trim(),
    showPcType: hasPc || !!String(state.pcTypeRequest || '').trim()
  };
}

function reconcileExamDoctorState(state = {}) {
  const vis = getAdminSchedulingVisibility(state);
  const resolvedDoctor = String(state.examDoctor || state.doctor || '').trim();
  if (vis.isYoungOnly) {
    // Young Child / Low Functioning (99203): keep Exam Doctor for Setup/Crystal, NEVER populate official VDE/VIP doctor field.
    return { examDoctor: resolvedDoctor, doctor: '' };
  }
  if (vis.hasDevFields) {
    // VIP/VDE active: keep Exam Doctor and official VDE/VIP doctor strictly consistent.
    return { examDoctor: resolvedDoctor, doctor: resolvedDoctor };
  }
  return {
    examDoctor: resolvedDoctor,
    doctor: state.doctor ? resolvedDoctor : ''
  };
}

function setupUpdatePayloadFromForm(data) {
  const recDoc = reconcileExamDoctorState(data);
  return {
    initialContactDate: data.date || '', patientName: data.patientName || '', age: data.age || '', dob: data.dob || '',
    parentName: data.parentName || '', phone: data.phone || '', email: data.email || '', grade: data.grade || '', referralSource: data.referralSource || '',
    examType: normalizeExamType(data.devExamType) || data.youngExamType || '',
    examDate: data.devExamDate || data.youngExamDate || '',
    examTime: data.devExamTime || data.youngExamTime || '',
    parentMeetingDate: data.parentMeetingDate || '', parentMeetingTime: data.parentMeetingTime || '',
    amblyopiaStrabismus: (data.doctorAmblyopia || data.doctorStrabismus || data.sym_amblyopia || String(data.amblyopiaStrabismus || '').toLowerCase() === 'yes' || data.amblyopiaStrabismus === true) ? 'Yes' : 'No',
    firstName: data.firstName || '',
    lastName: data.lastName || '',
    birthSex: data.birthSex || '',
    examDoctor: recDoc.examDoctor,
    visionTherapist: data.visionTherapist || '',
    pcTypeRequest: data.pcTypeRequest || '',
    schedulingNotes: data.schedulingNotes || ''
  };
}

async function saveInitialFormBackToSetup(rowNumber, data, guard = null) {
  const res = await window.clinicAPI.updateSetup(rowNumber, setupUpdatePayloadFromForm(data), guard);
  await window.clinicAPI.saveSetupFormData(res?.rowNumber || rowNumber, data, {
    previousSignature: res?.previousSignature || '',
    expectedSignature: res?.signature || '',
    guard: res ? {
      expectedFileHash: res.fileHash || '',
      expectedRecordHash: res.recordHash || '',
      expectedIdentity: res.identity || null
    } : null
  });
}

function renderInitialSuccess(data, pdf, trackingRes, setupRes = null, setupError = '', note = '', trackingError = '') {
  setHeader('New Patient Setup', '+ New Initial Contact', () => renderInitialForm());
  appEl.innerHTML = `<section class="success-panel"><div class="success-icon">✓</div><h1>Initial Contact Completed</h1><p><strong>${esc(data.patientName)}</strong> has been processed.</p>${setupError ? `<div class="flash error">New Patient Setup could not be saved: ${esc(setupError)}</div>` : ''}${trackingError ? `<div class="flash error">${esc(note)}</div>` : `<div class="flash success">${esc(note || 'Saved successfully.')}</div>`}<div class="success-details">${trackingRes ? `<div><span>Payment Tracking row</span><strong>${trackingRes.rowNumber}</strong></div>` : ''}${setupRes ? `<div><span>New Patient Setup row</span><strong>${setupRes.rowNumber}</strong></div>` : ''}<div class="wide"><span>PDF</span><strong>${esc(pdf.exportedPath)}</strong></div></div><div class="inline-actions center"><button class="btn" id="openPdfSuccess">Open PDF</button><button class="btn btn-primary" id="newInitialSuccess">New Initial Contact</button><button class="btn" id="setupHomeSuccess">New Patient Setup</button><button class="btn" id="paymentHomeSuccess">Payment Tracking</button></div></section>`;
  document.getElementById('openPdfSuccess').onclick = () => window.clinicAPI.openGeneratedPdf(pdf.localPath);
  document.getElementById('newInitialSuccess').onclick = () => renderInitialForm();
  document.getElementById('setupHomeSuccess').onclick = () => renderSetupLanding();
  document.getElementById('paymentHomeSuccess').onclick = renderInitialLanding;
}

function setupRecordHasColumn(r, key) {
  if (!r || typeof r !== 'object') return false;
  if (r._presentColumns && typeof r._presentColumns === 'object') return Boolean(r._presentColumns[key]);
  return key in r;
}

function setupRecordToForm(r, extra = {}) {
  const isAmb = String(r.amblyopiaStrabismus || '').toLowerCase() === 'yes';
  const isYoung = isYoungChildExamType(r.examType);
  const base = {
    date: r.initialContactDate || '', patientName: r.patientName || '', age: r.age || '', dob: r.dob || '',
    parentName: r.parentName || '', phone: r.phone || '', email: r.email || '', grade: r.grade || '', referralSource: r.referralSource || '',
    youngExamType: isYoung ? (r.examType || '') : '',
    youngExamDate: isYoung ? (r.examDate || '') : '',
    youngExamTime: isYoung ? time12Value(r.examTime || '') : '',
    devExamType: isYoung ? '' : (r.examType || ''),
    devExamDate: isYoung ? '' : (r.examDate || ''),
    devExamTime: isYoung ? '' : time12Value(r.examTime || ''),
    parentMeetingDate: r.parentMeetingDate || '', parentMeetingTime: time12Value(r.parentMeetingTime || ''),
    amblyopiaStrabismus: isAmb ? 'Yes' : 'No',
    ...(isAmb ? { doctorAmblyopia: true, doctorStrabismus: true } : {})
  };
  const merged = { ...base, ...(extra || {}) };
  // Keep Setup Excel's current patientName authoritative over stale sidecar data on reopen.
  if (String(r.patientName || '').trim()) {
    merged.patientName = String(r.patientName).trim();
  }
  // Keep Setup Excel's examType routing authoritative when reopening edited records.
  if (isYoung) {
    merged.youngExamType = r.examType || '';
    merged.youngExamDate = r.examDate || extra?.youngExamDate || '';
    merged.youngExamTime = time12Value(r.examTime || extra?.youngExamTime || '');
    merged.devExamType = '';
    merged.devExamDate = '';
    merged.devExamTime = '';
  } else if (String(r.examType || '').trim()) {
    merged.devExamType = r.examType || '';
    merged.devExamDate = r.examDate || extra?.devExamDate || '';
    merged.devExamTime = time12Value(r.examTime || extra?.devExamTime || '');
    merged.youngExamType = '';
    merged.youngExamDate = '';
    merged.youngExamTime = '';
  }
  for (const k of ADMIN_FIELD_KEYS) {
    merged[k] = setupRecordHasColumn(r, k) ? String(r[k] ?? '') : String(extra?.[k] || '');
  }
  if (setupRecordHasColumn(r, 'examDoctor')) {
    if (!merged.examDoctor) {
      merged.doctor = '';
    } else {
      const recDoc = reconcileExamDoctorState({ ...merged, doctor: '' });
      merged.examDoctor = recDoc.examDoctor;
      merged.doctor = recDoc.doctor;
    }
  } else {
    const recDoc = reconcileExamDoctorState(merged);
    merged.examDoctor = recDoc.examDoctor;
    merged.doctor = recDoc.doctor;
  }
  return merged;
}

function initialStandardSections() {
  return {
    insurance: `<p><strong>DO YOU TAKE MY INSURANCE?</strong> I will be happy to talk with you about that but insurance coverage depends on the type of vision evaluation your child may need. Would it be alright with you if I asked you some questions first?</p>`,
    doctor: `<p><strong>DOCTOR Referral</strong></p><p>What did the doctor say as to why referring?</p>`,
    nonDoctor: `<p><strong>NOT A DOCTOR Referral</strong></p><p>Have you noticed you/child having any problems with school, avoiding homework or reading beyond what you would normally expect for a child his/her age?</p>`,
    nonDoctorAfter: `<p><strong>We hear that a lot. It's common among our patients and we're able to help.</strong></p>`,
    office: `<p><strong>INTRODUCE THE OFFICE:</strong> “Well, just to give you a background of our practice: We have two doctors here, Dr. Jenna McDermed and Dr. Chi Tran. They are both board certified developmental Optometrist’s. They both specialize in the diagnosis and treatment of vision problems that interfere with reading and learning, as well as non-surgical treatment of eye turns and lazy eyes. Most importantly they do specialized testing that addresses many underlying vision disorders that are not tested for in basic eye exams. Essentially, other doctors and specialists send their patients to our doctors when they see an area of concern that would require this type of specialized testing.”</p>`,
    youngScheduling: `<p><strong>99203 Young Child (0-4 years of age) or High Support Needs (age doesn’t matter):</strong> Based on the information you've given me, you have called the right place. You need to schedule a comprehensive evaluation with Dr. McDermed/Dr. Chi. This is a one hour appointment with Dr. McDermed/Dr. Chi. The doctor will be evaluating the overall health of your/your child's eyes, how the eyes move, checking if there is a need for a new prescription, and most importantly covering the areas of concern that we have just discussed. The fee for this evaluation is $130, do you prefer morning or afternoon?</p>`,
    devScheduling: `<p><strong>VDE – VIP:</strong> Based on what you have told me, you have called the right place. You need to schedule a Developmental Vision Evaluation. During this appointment, the doctor will be evaluating all the underlying visual skills required for reading and learning which could cause the type of symptoms that you are observing. The evaluation is very in-depth and takes about two hours to complete. The first part of testing will be performed by a technician, and the second part will be performed by the doctor. The consultation is scheduled in a separate appointment a week after the testing is completed and the meeting is with you and all parents or grandparents to ensure all information is taken into account in designing your child’s treatment plan. The fee for both appointments, including the report is $490.00.</p><p>The testing needs to be performed in the morning, because the doctor needs to see how your vision is functioning at that time day. Is there a particular day of the week that would be better for you? (Schedule the appointment.) The parent consultation takes about an hour to 1.5 hour. As I said, it is important to understand that both/all parents need to be there for this appointment. The doctor needs to ask both parents questions privately (not in front of your child). When is the best time for both you and your child’s father to come in to speak with the doctor? (Schedule the consultation.)</p>`,
    closingBeforeCard: `<p><strong>Closing the Phone Call:</strong></p><p>It’s important to remember that we have reserved 2 hours for the testing appointment, so it is important for you to arrive on time. There is some paperwork which will be needed prior to the appointment. It is 6 pages long, so if you don’t have time to fill this in prior to the appointment you will need to come 15 minutes before your scheduled appointment so you can fill it out.</p><p>Which email address would you like me to send it to?</p><p>In order to reserve the 3 hours of time, which includes the two hours of evaluation &amp; one hour doctor consultation, I need to take a non-refundable deposit of $50. If for some reason you need to cancel, as long as you reschedule, the deposit will be credited towards any services. What phone number would you like me to text the clickable invoice to?</p>`,
    closingAfterCard: `<ul><li>Thank you for all that information! You will receive two emails from us. One with your receipt and a second will include the paperwork we discussed &amp; the address to our facility with some helpful tips to keep you from getting lost when you arrive.</li><li>Before we go, do you have any other questions?</li><li>Alright great!! So just to recap, your appointments are scheduled for: (recap appointment dates/times)</li><li>We will email you the week before and call the day before your appointment to remind you. Other than that, I hope you have a great day and we will see you soon!!!</li></ul>`,
    caller: `<p><strong>IF CALLER ASKS:</strong></p><p><strong>Insurance:</strong> Our doctors are considered private pay or out-of-network providers for all insurances. All fees and payments are due at the time of service.</p><ul><li>Keep in mind that insurance companies vary on what they cover and what they don’t; every plan is different. The initial evaluation may be covered if you have out-of-network benefits. We will provide you with a receipt so you may submit to your insurance company for reimbursement.</li><li>We provide many different types of vision therapy, such as specialized eyeglasses, home exercises, or in-office programs. So the best thing to do is to schedule the evaluation and then the doctor can give you more details.</li></ul><p><strong>Financial Concerns about the Appointment:</strong> It’s more important that you come in for the evaluation so the doctor can figure out the depth of the visual problem and discuss all treatment options with you.</p><p><strong>Asking about Vision Therapy program:</strong> The length of the program and the fees really vary, depending on the depth of the visual problem. We provide many different types of vision therapy, such as specialized eyeglasses, home exercises, or in-office programs. The doctor will discuss all treatment options after the evaluation. IF THE PARENT IS NOT SATISFIED WITH THIS ANSWER AND REALLY WANTS THE COST FOR VT – the fee per session is $____, the length of the program depends on the actual vision problem. The best thing to do would be to schedule the evaluation so the doctor can figure out what is going on and determine your best treatment options. When is the best time for you to come in?</p><p><strong>Refuses to give cc over the phone:</strong> No problem. We can send you a digital invoice, and you can pay the invoice online. However, we can only hold the appointment for 24 hours, and we will have to release if you haven’t been able to pay the deposit.</p><p><strong>Doesn’t want to pay by cc:</strong> You are welcome to drop off payment. Generally, we can only hold a spot for 24 hours, but I understand you may not be able to get here that soon. When do you think you can drop it off? No problem, I can hold the spot until then. Call me if there’s any difficulties.</p>`,
    amblyopiaInfo: ''
  };
}

function initialScriptSections(variant) {
  const s = initialStandardSections();
  if (variant === 'amblyopia') {
    return {
      ...s,
      doctor: `<p><strong>Amblyopia Calls:</strong></p><p>Since this is the first time you are hearing that your child has lazy eye, what’s your understanding of what lazy eye is? Or what did your doctor tell you?</p><p>Ask for symptoms</p><p><strong>IF no symptoms:</strong> That’s great that you aren’t currently seeing any problems because those are often problems children can have who have lazy eye.</p><p><strong>NEXT (even if the patient has symptoms):</strong> Left untreated, Lazy eye can cause a variety of problems including permanent loss of vision in the effected eye, you really need to schedule an appointment so the doctor can determine the depth of the problem and review treatment options with you as well. Because your eye doctor referred you here, we are assuming the problem is significant enough that it warrants treatment and referred you here because we specialize in treating these types of vision problems. The best thing to do is to schedule the evaluation, when is the best time…. (Schedule the appointment)</p>`,
      nonDoctor: '', nonDoctorAfter: '', office: s.office, amblyopiaInfo: initialAmblyopiaInfo()
    };
  }
  if (variant === 'concussion') {
    return {
      ...s,
      insurance: `<p><strong>IF ASKS ABOUT INSURANCE FIRST:</strong> Some insurance plans do reimburse our patients for the evaluation depending on the case, may I ask, how did you hear of our office?</p>`,
      doctor: `<p><strong>CALLING TBI PATIENTS REFERRED BY CONCUSSION SPECIALISTS:</strong></p><p><strong>Send a text:</strong> Dr. Mbeo referred you to our office for an evaluation to determine how we can help with your recovery. I will be calling you shortly for your convenience to schedule that appointment. If now isn’t a good time, please text me some times/days that will work for you. This is Amia from Drs. McDermed &amp; Tran’s office.</p><p><strong>Once on the phone:</strong> repeat the above and then move into the telephone intake form below.</p><p>What is your understanding is of why referred you? (What did the doctor say as to why he/she was referring you here?)</p><p>Based on what you have shared with me, I need to gather more information and discuss what is involved in the testing. Before I get started do you have any specific questions? Aside from insurance</p><p>Good questions. I will answer all of those during this call. However, this can take from 20 to 30 minutes. Is this still a good time for you?</p>`,
      nonDoctor: '', nonDoctorAfter: '',
      office: `<p><strong>IF CALLER IS UNCERTAIN WHY THEY WERE REFERRED TO YOUR OFFICE:</strong> First, you mentioned that you are uncertain why you were referred to our office.</p><p>Most people don’t realize that the majority of people who experience a concussion/head injury/stroke/neurological problems have a variety of different problems that are caused by vision problems that resulted from the concussion/head injury/stroke. In addition, in many cases, if these vision problems aren’t identified and treated, the overall recovery process can be slowed down dramatically. For example, we have seen a number of people who had struggled for years before they came here, and our doctors have been able to help.</p><p>Typically it requires more in-depth testing than a regular eye exam to identify these vision problems and to determine the best course of treatment.</p><p>Our doctors have been able to help a lot of patients who were told nothing else could be done to help people who struggled with maintaining their balance while walking, as well as had trouble with reading or working on a computer to mention a few things. (you can add in headaches or other symptoms that were checked off above)</p><p>You were referred here to have one of our doctors determine if a vision problem is contributing to your/your spouse challenges resulting from the concussion (or whatever the patient had experienced prior to the symptoms starting). (Pause, give the person a moment to digest the information, then continue with the script)</p><p>Does this make sense to you - Do you have any questions so far?</p>`,
      youngScheduling: '',
      devScheduling: `<p><strong>CONTINUE WITH SCHEDULING:</strong></p><p>You’ve called the right place. Based on what you/your spouse is experiencing, the best thing to do is to schedule an evaluation with one of our doctors.</p><p>The evaluation takes about approx. 2 hours. There is a separate appointment after that with you and anyone involved in your life and care to review the results and treatment options with the doctor. It is best if you can bring someone with you as the doctor will be providing a lot of information, and patients often appreciate having someone with them.</p><p>The total fee is $490.00.</p><p><strong>(IF THEY HAVE AN ATTORNEY OR THE PATIENT SAYS I NEED TO TALK WITH MY ATTORNEY to see if they will pay for it: ASK) – HAS THE ATTORNEY PAID FOR OTHER MEDICAL APPOINTMENTS?</strong> If yes, say: for your convenience, we can send an email to your attorney with all the information and an invoice prior to the appointment to get authorization for the appointment. But in the meantime, we need to get you on the schedule because the doctors’ schedule fills up very quickly.</p><p>Our first available appointment for the evaluation is ____________ (at least 3 weeks out to ensure enough time to receive payment). When would be the best day of the week for you to come in for the evaluation? SCHEDULE THE EVALUATION. Schedule the consultation appointment.</p><p>If attorney, say: Please keep in mind, payment is due prior to the appointment, but we will reach out to you if we have any difficulties working with your attorney.</p><p><strong>NOTE:</strong> When an attorney is involved, email case manager explaining the situation, payment is required prior to the appointments – see Dr. McD for additional details.</p>`,
      closingBeforeCard: `<p><strong>If no attorney:</strong> Review the $50 deposit script with patient.</p><p><strong>PREPARE THE PATIENT FOR NEXT STEP</strong></p><p>We have a Questionnaire that the doctor requires to be filled out prior to your first appointment. I will email you a link to our patient portal where you can fill out this questionnaire online. Please check your spam folders if you do not receive the email, and contact our office if you have difficulty filling it out.</p><p>What is your email address?</p><p>If we do not receive this questionnaire in advance you will need to come in 30 minutes prior to your appointment to fill out a paper copy prior to your appointment. If you do not arrive early the doctor may not have time to complete your full evaluation. Please also Fax/Email/Bring any previous vision records, eyeglasses, and relevant professional reports (e.g. neuropsych, neurologist, physiatrist, OT, PT, etc.).</p>`,
      closingAfterCard: `<p>Any other questions or any questions I didn’t answer?</p><p><strong>IF PATIENT SAYS THEY WILL CALL BACK – they need to check with spouse (or someone else)</strong></p><p>OK, our schedule fills up very quickly. I would recommend we get you scheduled, since I can’t promise that this appointment will still be available when you call back. If you need to reschedule to a different time, that’s OK, but I want to make sure you don’t have to wait longer than necessary. Is it OK if I give you a call back tomorrow to see if this appointment still works for you? Which is better for you a phone call or a text message?</p><p><strong>If the patient chooses not to schedule</strong></p><p>I will keep your information on file. IF REFERRED – I will also notify Dr._____ (referral source) of your decision. However, please know we are here if you change your mind.</p><p><strong>REASON PATIENT DID NOT SCHEDULE:</strong></p>`,
      caller: `<p><strong>Financial Concerns about the Appointment:</strong> I understand that the cost of the appointment can be concerning, but do know that we have successfully treated many patients with symptoms very similar to yours. It is important that you come in for the evaluation so the doctor can determine the depth of the vision problem and to what degree the vision problem is causing the (list the chief concerns/symptoms). In addition, the doctor will discuss all treatment options with you. As I mentioned, our first available appointment for the evaluation is ____________ with Dr. ___________. Is there a better day for you to come in?</p><p><strong>If caller asked about insurance at the beginning of the call (or at any other point):</strong> Review the script you are using to explain the insurance.</p>`,
      amblyopiaInfo: ''
    };
  }
  return s;
}

function renderScriptSections(variant) {
  const x = initialScriptSections(variant);
  for (const key of ['insurance', 'doctor', 'nonDoctor', 'nonDoctorAfter', 'office', 'youngScheduling', 'devScheduling', 'closingBeforeCard', 'closingAfterCard', 'caller']) {
    const el = document.querySelector(`[data-script-slot="${key}"]`);
    if (el) el.innerHTML = x[key] || '';
  }
  const amb = document.getElementById('amblyopiaInfoSlot');
  if (amb) amb.innerHTML = x.amblyopiaInfo || '';
  const hidden = document.querySelector('[name=scriptVariant]');
  if (hidden) hidden.value = variant;
  document.querySelectorAll('[data-script-variant]').forEach(b => b.classList.toggle('active', b.dataset.scriptVariant === variant));
}

async function v210EnsureSetupFromInitial(data) {
  try {
    const payload = ('_referralRow' in data || !currentInitialContext?.referralRow)
      ? data
      : { ...data, _referralRow: currentInitialContext.referralRow, _referralExpectedName: currentInitialContext.referralExpectedName || '', _referralExpectedDob: currentInitialContext.referralExpectedDob || '', _referralExpectedDate: currentInitialContext.referralExpectedDate || '' };
    const res = await window.clinicAPI.addSetupFromInitial(payload);
    await window.clinicAPI.saveSetupFormData(res.rowNumber, payload, {
      expectedSignature: res?.signature || '',
      guard: res ? {
        expectedFileHash: res.fileHash || '',
        expectedRecordHash: res.recordHash || '',
        expectedIdentity: res.identity || null
      } : null
    });
    return { res, error: '', skipped: false };
  } catch (e) { return { res: null, error: errorMessage(e), skipped: false }; }
}

// All children use the same phone script, but each tab owns its clinical data.
function saveActiveSibling(session) {
  const form = document.getElementById('initialForm');
  if (!form) return;
  const entry = collectForm(form);
  session.patients[session.index] = entry;
  session.patients = InitialFamily.syncShared(session.patients, entry);
}
function familyWithoutCardData(data) {
  const out = { ...data };
  for (const key of InitialFamily.privateCardFields) delete out[key];
  return out;
}
function normalizeFamilyPatient(data) {
  const result = { ...data };
  // The active tab was already normalized during form validation; other tabs retain US display dates.
  for (const key of ['date', 'dob', 'youngExamDate', 'devExamDate', 'parentMeetingDate', 'waitlistDate']) {
    if (/^\d{4}-\d{2}-\d{2}$/.test(String(result[key] || ''))) result[key] = usDateValue(result[key]);
  }
  normalizeDates(result, [['date', 'Date'], ['dob', 'D.O.B.'], ['youngExamDate', 'Young Child Exam Date'], ['devExamDate', 'Exam Date'], ['parentMeetingDate', 'Parent Meeting Date'], ['waitlistDate', 'Waitlist Date']]);
  normalizeTimes(result, [['youngExamTime', 'Exam Time'], ['devExamTime', 'Exam Time'], ['parentMeetingTime', 'Parent Meeting Time']]);
  result.devExamType = normalizeExamType(result.devExamType);
  return result;
}
function familyIntakeHtml(session, allowSiblings) {
  if (!allowSiblings) return '';
  const links = session.patients.map((p, i) => `<button type="button" class="family-patient-tab ${i === session.index ? 'active' : ''}" data-family-index="${i}" aria-current="${i === session.index ? 'page' : 'false'}">${esc(p.patientName || `Patient ${i + 1}`)}</button>`).join('');
  return `<section class="family-intake-bar" aria-label="Patients in this family"><div class="family-intake-top"><div><strong>Patients in this call</strong><p>Parent contact details start from the first patient and can be edited separately for each child. Exams and concerns are saved per patient.</p></div><button type="button" class="btn btn-primary" id="addInitialSibling" ${session.patients.length >= 8 ? 'disabled' : ''}>+ Add Sibling</button></div><div class="family-intake-tabs">${links}</div>${session.patients.length > 1 ? `<div class="family-intake-bottom"><span>Editing patient ${session.index + 1} of ${session.patients.length}</span><button type="button" class="btn btn-ghost btn-sm" id="removeInitialSibling">Remove this patient</button></div>` : ''}</section>`;
}

function renderInitialFamilyTracking(entries) {
  setHeader('Initial Contact & New Patient Setup');
  const fields = entries.map((entry, i) => {
    const f = entry.data, examDate = f.devExamDate || f.youngExamDate || '', examType = normalizeExamType(f.devExamType) || f.youngExamType || '';
    return `<section class="family-payment-card" data-family-payment="${i}"><div class="family-payment-title"><strong>${esc(f.patientName)}</strong><button type="button" class="btn btn-sm" data-open-family-pdf="${i}">Open PDF</button></div><div class="grid three"><label>Date of Initial Contact${dateTextInput(`date_${i}`, f.date)}</label><label>Exam Scheduled${dateTextInput(`examDate_${i}`, examDate)}</label><label>Exam Type<input name="examType_${i}" value="${esc(examType)}"></label><label>Parent Meeting${dateTextInput(`parentMeeting_${i}`, f.parentMeetingDate)}</label><label>Deposit needed?<select name="depositNeeded_${i}"><option value="YES" selected>YES</option><option value="NO">NO</option></select></label><label>Deposit taken?<input name="depositTaken_${i}" placeholder="Blank / YES / NO/FES"></label></div></section>`;
  }).join('');
  appEl.innerHTML = `<div class="form-shell family-final-shell"><div class="section-heading"><div><h1>Review sibling records</h1><p class="muted">${entries.length} separate PDFs generated. New Patient Setup and Waitlist were processed individually. Check the payment tracking for each child before finishing.</p></div></div><form id="familyPaymentForm" class="form-card"><h2>Payment tracking</h2>${fields}<div class="form-actions"><button type="button" class="btn" id="skipFamilyPayments">Finish without Payment Tracking</button><button type="submit" class="btn btn-primary">Save all to Payment Tracking</button></div></form></div>`;
  document.querySelectorAll('[data-open-family-pdf]').forEach(btn => { btn.onclick = () => window.clinicAPI.openGeneratedPdf(entries[Number(btn.dataset.openFamilyPdf)].pdf.localPath).catch(err => showToast(errorMessage(err), 'error')); });
  const finish = (tracking = null) => renderInitialFamilySuccess(entries, tracking);
  document.getElementById('skipFamilyPayments').onclick = () => { if (confirm('Finish without saving the payment records? You can add them later from New Patient Setup.')) finish(null); };
  document.getElementById('familyPaymentForm').onsubmit = async e => {
    e.preventDefault();
    const form = e.currentTarget;
    if (!form.reportValidity()) return;
    const submissions = [];
    try {
      entries.forEach(({ data }, i) => {
        const value = k => form.elements.namedItem(`${k}_${i}`).value;
        submissions.push({ patientName: data.patientName, age: data.age, initialContactDate: parseUsDate(value('date'), 'Initial Contact Date'), referralSource: data.referralSource, examScheduled: parseUsDate(value('examDate'), 'Exam Scheduled'), examType: value('examType'), parentMeeting: parseUsDate(value('parentMeeting'), 'Parent Meeting'), depositNeeded: value('depositNeeded'), depositTaken: value('depositTaken') });
      });
    } catch (err) { showToast(errorMessage(err), 'error'); return; }
    const button = form.querySelector('[type=submit]');
    button.disabled = true;
    button.textContent = 'Saving patients...';
    try {
      const result = await window.clinicAPI.saveInitialFamilyTracking(submissions);
      showToast('Payment Tracking saved for the family.');
      finish(result);
    } catch (err) {
      showToast(errorMessage(err), 'error');
      button.disabled = false;
      button.textContent = 'Save all to Payment Tracking';
    }
  };
}

function renderInitialFamilySuccess(entries, tracking) {
  setHeader('Initial Contact & New Patient Setup', '+ New Initial Contact', () => renderInitialForm());
  const cards = entries.map(({ data, pdf, setup, waitlistError }, i) => {
    const track = tracking?.results?.[i];
    return `<div class="family-success-patient"><div><strong>${esc(data.patientName)}</strong><p>${setup?.res ? 'New Patient Setup saved' : `New Patient Setup: ${esc(setup?.error || 'not saved')}`}${waitlistError ? ` · Waitlist: ${esc(waitlistError)}` : ''}${track ? ` · Payment Tracking row ${track.rowNumber}${track.existing ? ' (already existed)' : ''}` : ''}</p><small>${esc(pdf.exportedPath)}</small></div><button type="button" class="btn btn-sm" data-family-finished-pdf="${i}">Open PDF</button></div>`;
  }).join('');
  appEl.innerHTML = `<section class="success-panel family-success-shell"><div class="success-icon">✓</div><h1>Family intake completed</h1><p>${entries.length} separate patient PDFs were generated. Each patient was processed independently.</p>${tracking ? '' : '<p class="muted">Payment Tracking was skipped. You can add it later from New Patient Setup.</p>'}<div class="family-success-list">${cards}</div><div class="inline-actions center"><button class="btn btn-primary" id="newFamilyContact">New Initial Contact</button><button class="btn" id="familySetupHome">New Patient Setup</button></div></section>`;
  document.querySelectorAll('[data-family-finished-pdf]').forEach(btn => { btn.onclick = () => window.clinicAPI.openGeneratedPdf(entries[Number(btn.dataset.familyFinishedPdf)].pdf.localPath).catch(err => showToast(errorMessage(err), 'error')); });
  document.getElementById('newFamilyContact').onclick = () => renderInitialForm();
  document.getElementById('familySetupHome').onclick = () => renderSetupLanding();
}

function renderInitialForm(prefill = {}, context = {}) {
  currentInitialContext = context || {};
  setHeader('Initial Contact & New Patient Setup');
  generatedInitialPdf = null;
  const variant = prefill.scriptVariant || 'standard';
  const today = usDateValue(new Date().toISOString().slice(0, 10));
  const allowSiblings = !context.setupRow && !context.incompleteRow;
  const family = context.familySession || { patients: [{ ...prefill }], index: 0 };
  const check = (k) => boolAttr(!!prefill[k]);
  const referralRowVal = prefill._referralRow || (family.index === 0 ? context.referralRow : '') || '';
  const initialReconciledDoc = reconcileExamDoctorState(prefill);
  const initialOfficialDoctor = initialReconciledDoc.doctor;
  const initialExamDoctor = initialReconciledDoc.examDoctor;
  const initialAdminVis = getAdminSchedulingVisibility({ ...prefill, doctor: initialOfficialDoctor, examDoctor: initialExamDoctor });
  const initialShowFillNameBtn = !!(String(prefill.patientName || '').trim() && !String(prefill.firstName || '').trim() && !String(prefill.lastName || '').trim());
  const initialNameCheck = evaluatePatientNameCoherence(prefill.patientName, prefill.firstName, prefill.lastName);
  appEl.innerHTML = `<div class="initial-modern-shell"><div class="section-heading"><div><a class="back" id="initialBackLink">← Back</a><h1>${context.setupRow ? 'Edit Initial Contact' : 'New Initial Contact'}</h1></div></div>
  ${familyIntakeHtml(family, allowSiblings)}
  <div class="script-switcher"><span>Script:</span><button type="button" data-script-variant="standard" class="${variant === 'standard' ? 'active' : ''}">Standard Initial Contact</button><button type="button" data-script-variant="concussion" class="${variant === 'concussion' ? 'active' : ''}">Concussion / TBI</button><button type="button" data-script-variant="amblyopia" class="${variant === 'amblyopia' ? 'active' : ''}">Amblyopia</button></div>
  <form id="initialForm"><input type="hidden" name="scriptVariant" value="${esc(variant)}"><input type="hidden" name="_referralRow" value="${esc(referralRowVal)}">
  <section class="flow-card demographics-card pdf-order-block"><div class="grid three"><label>Date<input type="text" class="us-date" inputmode="numeric" autocomplete="off" placeholder="MM/DD/YYYY" name="date" value="${esc(prefill.date ? usDateValue(prefill.date) : today)}" required></label><label class="span-2">Patient's name<input name="patientName" required value="${esc(prefill.patientName || '')}"></label><label>Age<input type="number" min="0" max="130" name="age" value="${esc(prefill.age || '')}"></label><label>D.O.B.${dateTextInput('dob', prefill.dob || '')}</label><label>Parent's name<input name="parentName" value="${esc(prefill.parentName || '')}"></label><label>Phone<input name="phone" value="${esc(prefill.phone || '')}"></label><label>Email Address<input type="email" name="email" value="${esc(prefill.email || '')}"></label><label>Grade<select name="grade"><option value=""></option>${['Preschool', 'PreKindergarten', 'Kindergarten', '1st', '2nd', '3rd', '4th', '5th', '6th', '7th', '8th', '9th', '10th', '11th', '12th', 'College'].map(x => `<option${selectedAttr(prefill.grade, x)}>${x}</option>`).join('')}</select></label><label class="span-2">How did you hear of our office (Who referred you):<input name="referralSource" value="${esc(prefill.referralSource || '')}"></label></div></section>
  <section class="flow-section pdf-order-block"><div class="script-flow" data-script-slot="insurance"></div></section>
  <section class="flow-section pdf-order-block"><div class="script-flow" data-script-slot="doctor"></div><div class="subtle-fields referral-fields"><div class="check-row"><label class="check-option"><input type="checkbox" name="doctorAmblyopia"${check('doctorAmblyopia')}><span>Amblyopia</span></label><label class="check-option"><input type="checkbox" name="doctorStrabismus"${check('doctorStrabismus')}><span>Cross Eye (Strabismus)</span></label><label class="check-option"><input type="checkbox" name="doctorConvergence"${check('doctorConvergence')}><span>Convergence Insufficiency</span></label></div><div class="question-row"><span>Do you or your child wear glasses or contacts?</span>${radioPrefill('glassesContacts', 'Yes', 'Yes', prefill.glassesContacts)}${radioPrefill('glassesContacts', 'No', 'No', prefill.glassesContacts)}</div><div class="question-row"><span>Was a new RX given?</span>${radioPrefill('newRx', 'Yes', 'Yes', prefill.newRx)}${radioPrefill('newRx', 'No', 'No', prefill.newRx)}</div><label>Notes<textarea name="doctorNotes" rows="3">${esc(prefill.doctorNotes || '')}</textarea></label></div>
  <div class="script-flow script-gap" data-script-slot="nonDoctor"></div><div class="subtle-fields referral-fields"><div class="symptom-grid">${symptomCheckboxes(prefill)}</div><div class="script-flow after-symptoms" data-script-slot="nonDoctorAfter"></div><label>Notes<textarea name="nonDoctorNotes" rows="3">${esc(prefill.nonDoctorNotes || '')}</textarea></label></div>${initialClinicalReferenceHtml()}</section>
  <section class="flow-section pdf-order-block"><div class="script-flow" data-script-slot="office"></div><div id="amblyopiaInfoSlot"></div></section>
  <section class="flow-section pdf-order-block"><div class="pdf-section-title">Appointment Scheduling</div><div class="script-flow" data-script-slot="youngScheduling"></div><div class="appointment-entry"><div class="grid four"><label>Exam Type<select name="youngExamType"><option value=""></option><option${selectedAttr(prefill.youngExamType, 'Young Child')}>Young Child</option><option${selectedAttr(prefill.youngExamType, 'Low Functioning')}>Low Functioning</option></select></label><label>Date${dateTextInput('youngExamDate', prefill.youngExamDate || '')}</label><label>Time${timeTextInput('youngExamTime', prefill.youngExamTime || '')}</label><label class="check-option compact-check"><input type="checkbox" name="youngWaitingList"${check('youngWaitingList')}><span>Waiting List</span></label></div></div><div class="pdf-or">OR</div><div class="script-flow" data-script-slot="devScheduling"></div><div class="appointment-entry"><div class="grid three"><label>Doctor<select name="doctor"><option value=""></option><option${selectedAttr(initialOfficialDoctor, 'Dr. McDermed')}>Dr. McDermed</option><option${selectedAttr(initialOfficialDoctor, 'Dr. Chi')}>Dr. Chi</option></select></label><label>Exam Type<select name="devExamType"><option value=""></option>${['VDE', 'VIP'].map(x => `<option${selectedAttr(prefill.devExamType, x)}>${x}</option>`).join('')}</select></label><label>Exam Date${dateTextInput('devExamDate', prefill.devExamDate || '')}</label><label>Exam Time${timeTextInput('devExamTime', prefill.devExamTime || '')}</label><label>Parent Meeting Date${dateTextInput('parentMeetingDate', prefill.parentMeetingDate || '')}</label><label>Parent Meeting Time${timeTextInput('parentMeetingTime', prefill.parentMeetingTime || '')}</label><label class="check-option compact-check"><input type="checkbox" name="devWaitingList"${check('devWaitingList')}><span>Waiting List</span></label></div></div><div id="waitlistExtraFields" class="waitlist-inline-fields" hidden><div class="grid four"><label>Date Added${dateTextInput('waitlistDate', prefill.waitlistDate || todayIso())}</label><label>Doctor Preference<select name="waitlistDoctor"><option value="Either"${selectedAttr(prefill.waitlistDoctor || 'Either', 'Either')}>Either</option><option value="Dr Jenna"${selectedAttr(prefill.waitlistDoctor, 'Dr Jenna')}>Dr Jenna</option><option value="Dr Chi"${selectedAttr(prefill.waitlistDoctor, 'Dr Chi')}>Dr Chi</option></select></label><label class="span-2">Day/Time Pref<input name="waitlistDayTimePref" value="${esc(prefill.waitlistDayTimePref || '')}"></label><label class="span-4">Notes<textarea name="waitlistNotes" rows="2">${esc(prefill.waitlistNotes || '')}</textarea></label></div></div></section>
  <section class="flow-section pdf-order-block"><div class="script-flow" data-script-slot="closingBeforeCard"></div><div class="script-flow after-card-script" data-script-slot="closingAfterCard"></div></section>
  <section class="flow-section pdf-order-block"><div class="script-flow" data-script-slot="caller"></div><label class="inline-cost">VT cost per session $<input name="vtCostPerSession" value="${esc(prefill.vtCostPerSession || '')}"></label></section>
  <section class="flow-card admin-info-card" id="administrativeInfoSection" aria-label="Administrative Information">
    <div class="admin-info-head">
      <div><h2>Administrative Information</h2><p class="admin-info-sub">App-only setup details for Crystal and scheduling. Not part of the official script and never included in the official PDF.</p></div>
      <button type="button" class="btn btn-sm" id="fillAdminNameFromPatient"${initialShowFillNameBtn ? '' : ' hidden'}>Fill First &amp; Last from Patient Name</button>
    </div>
    <div class="grid three">
      <label>First Name<input name="firstName" value="${esc(prefill.firstName || '')}" placeholder="For Crystal profile"></label>
      <label>Last Name<input name="lastName" value="${esc(prefill.lastName || '')}" placeholder="For Crystal profile"></label>
      <label>Birth Sex<select name="birthSex"><option value=""></option>${ADMIN_BIRTH_SEX_OPTIONS.map(x => `<option value="${x}"${selectedAttr(prefill.birthSex, x)}>${x}</option>`).join('')}</select></label>
      <div class="span-3 name-mismatch-warn" id="adminNameMismatchWarn" role="status"${initialNameCheck.coherent ? ' hidden' : ''}><span id="adminNameMismatchText">${initialNameCheck.coherent ? '' : esc(initialNameCheck.reason)}</span><button type="button" class="btn btn-sm" id="syncAdminNameToPatient">Sync Patient Name</button></div>
      <label id="adminExamDoctorField"${initialAdminVis.showExamDoctor ? '' : ' hidden'}>Exam Doctor<select name="examDoctor"><option value=""></option>${ADMIN_DOCTOR_OPTIONS.map(x => `<option value="${x}"${selectedAttr(initialExamDoctor, x)}>${x}</option>`).join('')}</select></label>
      <label id="adminVisionTherapistField"${initialAdminVis.showVisionTherapist ? '' : ' hidden'}>Vision Therapist<input name="visionTherapist" value="${esc(prefill.visionTherapist || '')}" placeholder="Technical exam therapist (VIP/VDE)"></label>
      <label id="adminPcTypeField"${initialAdminVis.showPcType ? '' : ' hidden'}>PC Type / Request<select name="pcTypeRequest"><option value=""></option>${ADMIN_PC_TYPE_OPTIONS.map(x => `<option value="${x.value}"${selectedAttr(prefill.pcTypeRequest, x.value)}>${x.label}</option>`).join('')}</select></label>
      <label class="span-3">Scheduling Notes / Observations<textarea name="schedulingNotes" rows="3" placeholder="Optional internal observations for New Patient Setup (not printed on the official PDF)">${esc(prefill.schedulingNotes || '')}</textarea></label>
    </div>
    <p class="admin-info-hint" id="adminSchedulingHint"${(initialAdminVis.showExamDoctor || initialAdminVis.showVisionTherapist || initialAdminVis.showPcType) ? ' hidden' : ''}>Exam Doctor, Vision Therapist, and PC Type / Request appear automatically when an appointment is entered above.</p>
  </section>
  <div class="sticky-form-actions"><button type="button" class="btn" id="cancelInitial">${context.setupRow ? 'Back to Setup' : 'Cancel'}</button>${context.setupRow ? `<button type="button" class="btn" id="saveSetupOnly">Save changes only (no PDF)</button><button type="submit" class="btn btn-primary">Save changes &amp; generate new PDF</button>` : `<button type="button" class="btn" id="saveIncompleteBtn">Add to Schedule Incomplete</button><button type="submit" class="btn btn-primary">Generate PDF &amp; Continue →</button>`}</div></form></div>`;
  const formEl = document.getElementById('initialForm');
  const nameInput = document.querySelector('#initialForm [name=patientName]');
  const firstInput = document.querySelector('#initialForm [name=firstName]');
  const lastInput = document.querySelector('#initialForm [name=lastName]');
  const fillNameBtn = document.getElementById('fillAdminNameFromPatient');
  const nameMismatchBox = document.getElementById('adminNameMismatchWarn');
  const nameMismatchText = document.getElementById('adminNameMismatchText');
  const syncNameBtn = document.getElementById('syncAdminNameToPatient');
  const officialDoctorEl = document.querySelector('#initialForm [name=doctor]');
  const examDoctorEl = document.querySelector('#initialForm [name=examDoctor]');
  const visionTherapistEl = document.querySelector('#initialForm [name=visionTherapist]');
  const pcTypeEl = document.querySelector('#initialForm [name=pcTypeRequest]');
  let lastComposedName = composePatientName(prefill.firstName, prefill.lastName);

  const syncSiblingTabLabel = () => {
    if (!allowSiblings || !nameInput) return;
    const tab = document.querySelector(`[data-family-index="${family.index}"]`);
    if (tab) tab.textContent = nameInput.value.trim() || `Patient ${family.index + 1}`;
  };
  const syncFillNameBtn = () => {
    if (!nameInput || !firstInput || !lastInput) return;
    if (fillNameBtn) fillNameBtn.hidden = !(nameInput.value.trim() && !firstInput.value.trim() && !lastInput.value.trim());
    const check = evaluatePatientNameCoherence(nameInput.value, firstInput.value, lastInput.value);
    if (nameMismatchBox) nameMismatchBox.hidden = check.coherent;
    if (nameMismatchText) nameMismatchText.textContent = check.coherent ? '' : check.reason;
  };
  const syncPatientNameFromParts = () => {
    if (!nameInput || !firstInput || !lastInput) return;
    const composed = composePatientName(firstInput.value, lastInput.value);
    const current = nameInput.value.trim();
    if (!current || current === lastComposedName) {
      nameInput.value = composed;
      syncSiblingTabLabel();
    }
    lastComposedName = composed;
    syncFillNameBtn();
  };
  if (firstInput) firstInput.addEventListener('input', syncPatientNameFromParts);
  if (lastInput) lastInput.addEventListener('input', syncPatientNameFromParts);
  if (nameInput) nameInput.addEventListener('input', () => {
    syncSiblingTabLabel();
    syncFillNameBtn();
  });
  if (fillNameBtn) fillNameBtn.onclick = () => {
    if (!nameInput || !firstInput || !lastInput) return;
    const split = splitNameExplicit(nameInput.value);
    firstInput.value = split.firstName;
    lastInput.value = split.lastName;
    lastComposedName = composePatientName(split.firstName, split.lastName);
    syncFillNameBtn();
  };
  if (syncNameBtn) syncNameBtn.onclick = () => {
    if (!nameInput || !firstInput || !lastInput) return;
    const next = composePatientName(firstInput.value, lastInput.value);
    if (next) {
      nameInput.value = next;
      lastComposedName = next;
      syncSiblingTabLabel();
      syncFillNameBtn();
    }
  };
  syncFillNameBtn();

  const readSchedulingState = () => ({
    youngExamType: document.querySelector('#initialForm [name=youngExamType]')?.value || '',
    youngExamDate: document.querySelector('#initialForm [name=youngExamDate]')?.value || '',
    youngExamTime: document.querySelector('#initialForm [name=youngExamTime]')?.value || '',
    youngWaitingList: !!document.querySelector('#initialForm [name=youngWaitingList]')?.checked,
    devExamType: document.querySelector('#initialForm [name=devExamType]')?.value || '',
    devExamDate: document.querySelector('#initialForm [name=devExamDate]')?.value || '',
    devExamTime: document.querySelector('#initialForm [name=devExamTime]')?.value || '',
    doctor: officialDoctorEl?.value || '',
    devWaitingList: !!document.querySelector('#initialForm [name=devWaitingList]')?.checked,
    parentMeetingDate: document.querySelector('#initialForm [name=parentMeetingDate]')?.value || '',
    parentMeetingTime: document.querySelector('#initialForm [name=parentMeetingTime]')?.value || '',
    examDoctor: examDoctorEl?.value || '',
    visionTherapist: visionTherapistEl?.value || '',
    pcTypeRequest: pcTypeEl?.value || ''
  });
  const syncDoctorWithSchedulingMode = () => {
    if (!officialDoctorEl || !examDoctorEl) return;
    const reconciled = reconcileExamDoctorState(readSchedulingState());
    officialDoctorEl.value = reconciled.doctor;
    examDoctorEl.value = reconciled.examDoctor;
  };
  const syncAdminSchedulingFields = () => {
    const vis = getAdminSchedulingVisibility(readSchedulingState());
    const docField = document.getElementById('adminExamDoctorField');
    const vtField = document.getElementById('adminVisionTherapistField');
    const pcField = document.getElementById('adminPcTypeField');
    const hint = document.getElementById('adminSchedulingHint');
    if (docField) docField.hidden = !vis.showExamDoctor;
    if (vtField) vtField.hidden = !vis.showVisionTherapist;
    if (pcField) pcField.hidden = !vis.showPcType;
    if (hint) hint.hidden = (vis.showExamDoctor || vis.showVisionTherapist || vis.showPcType);
  };
  const onSchedulingFieldChange = () => {
    syncDoctorWithSchedulingMode();
    syncAdminSchedulingFields();
  };
  if (officialDoctorEl) officialDoctorEl.addEventListener('change', () => {
    if (examDoctorEl) examDoctorEl.value = officialDoctorEl.value;
    syncAdminSchedulingFields();
  });
  if (examDoctorEl) examDoctorEl.addEventListener('change', () => {
    const vis = getAdminSchedulingVisibility(readSchedulingState());
    // Keep official VDE/VIP doctor in sync when VDE/VIP scheduling is active (avoid touching VDE/VIP PDF box for Young Child 99203).
    if (officialDoctorEl) {
      if (vis.isYoungOnly) officialDoctorEl.value = '';
      else if (vis.hasDevFields || !examDoctorEl.value) officialDoctorEl.value = examDoctorEl.value;
    }
    syncAdminSchedulingFields();
  });
  if (visionTherapistEl) visionTherapistEl.addEventListener('input', syncAdminSchedulingFields);
  if (pcTypeEl) pcTypeEl.addEventListener('change', onSchedulingFieldChange);
  for (const sel of [
    '[name=youngExamType]', '[name=youngExamDate]', '[name=youngExamTime]', '[name=youngWaitingList]',
    '[name=devExamType]', '[name=devExamDate]', '[name=devExamTime]', '[name=devWaitingList]',
    '[name=parentMeetingDate]', '[name=parentMeetingTime]'
  ]) {
    const el = document.querySelector(`#initialForm ${sel}`);
    if (el) {
      el.addEventListener('change', onSchedulingFieldChange);
      el.addEventListener('input', onSchedulingFieldChange);
    }
  }
  syncDoctorWithSchedulingMode();
  syncAdminSchedulingFields();

  const applyReconciledDoctorToData = (data) => {
    const recDoc = reconcileExamDoctorState(data);
    data.examDoctor = recDoc.examDoctor;
    data.doctor = recDoc.doctor;
    return data;
  };
  const ensureCoherentAdminFields = () => {
    if (nameInput && !nameInput.value.trim() && (firstInput?.value.trim() || lastInput?.value.trim())) {
      nameInput.value = composePatientName(firstInput?.value, lastInput?.value);
      lastComposedName = nameInput.value;
      syncSiblingTabLabel();
      syncFillNameBtn();
    }
    syncDoctorWithSchedulingMode();
  };
  const confirmSingleNameCoherence = async (data) => resolvePatientNameCoherence(data, {
    onSync: (next) => {
      if (nameInput) nameInput.value = next;
      lastComposedName = next;
      syncSiblingTabLabel();
      syncFillNameBtn();
    }
  });
  const confirmFamilyNameCoherence = async (patients) => {
    for (let i = 0; i < patients.length; i++) {
      const res = await resolvePatientNameCoherence(patients[i], {
        labelPrefix: `Patient ${i + 1}: `,
        onSync: (next) => {
          family.patients[i].patientName = next;
          if (i === family.index && nameInput) {
            nameInput.value = next;
            lastComposedName = next;
            syncSiblingTabLabel();
            syncFillNameBtn();
          }
        }
      });
      if (!res.ok) return false;
    }
    return true;
  };

  if (allowSiblings) {
    const navigate = index => { if (index === family.index) return; ensureCoherentAdminFields(); saveActiveSibling(family); family.index = index; renderInitialForm(family.patients[index], { ...context, familySession: family }); };
    document.querySelectorAll('[data-family-index]').forEach(tab => { tab.onclick = () => navigate(Number(tab.dataset.familyIndex)); });
    document.getElementById('addInitialSibling').onclick = () => {
      if (family.patients.length >= 8) { showToast('Maximum of eight patients per family.', 'error'); return; }
      ensureCoherentAdminFields();
      saveActiveSibling(family);
      const sibling = InitialFamily.makeSibling(family.patients[0], family.patients[family.index]);
      family.patients.push(sibling);
      family.index = family.patients.length - 1;
      renderInitialForm(sibling, { ...context, familySession: family });
    };
    const remove = document.getElementById('removeInitialSibling');
    if (remove) remove.onclick = () => {
      if (!confirm('Remove this patient from the family intake? Unsaved patient details will be lost.')) return;
      family.patients.splice(family.index, 1);
      family.index = Math.min(family.index, family.patients.length - 1);
      renderInitialForm(family.patients[family.index], { ...context, familySession: family });
    };
  }
  renderScriptSections(variant);
  document.querySelectorAll('[data-script-variant]').forEach(b => { b.onclick = () => renderScriptSections(b.dataset.scriptVariant); });
  const syncWaitlistFields = () => {
    const box = document.getElementById('waitlistExtraFields');
    if (box) box.hidden = !(document.querySelector('[name=devWaitingList]')?.checked || document.querySelector('[name=youngWaitingList]')?.checked);
  };
  document.querySelectorAll('[name=devWaitingList],[name=youngWaitingList]').forEach(x => x.addEventListener('change', syncWaitlistFields));
  syncWaitlistFields();
  const back = () => {
    if (context.setupRow) renderSetupLanding(context.setupRow);
    else if (context.incompleteRow) renderScheduleIncompleteLanding();
    else if (context.referralRow) renderReferralDetail(context.referralRow);
    else renderSetupLanding();
  };
  document.getElementById('initialBackLink').onclick = back;
  document.getElementById('cancelInitial').onclick = back;
  if (allowSiblings && family.patients.length > 1) {
    const incomplete = document.getElementById('saveIncompleteBtn');
    if (incomplete) incomplete.textContent = 'Save family to Schedule Incomplete';
  }
  if (document.getElementById('saveIncompleteBtn')) document.getElementById('saveIncompleteBtn').onclick = async () => {
    ensureCoherentAdminFields();
    const form = formEl || document.getElementById('initialForm');
    if (!form.reportValidity()) return;
    const data = applyReconciledDoctorToData(collectForm(form));
    try {
      normalizeDates(data, [['date', 'Date'], ['dob', 'D.O.B.'], ['youngExamDate', 'Young Child Exam Date'], ['devExamDate', 'Exam Date'], ['parentMeetingDate', 'Parent Meeting Date'], ['waitlistDate', 'Waitlist Date']]);
      normalizeTimes(data, [['youngExamTime', 'Exam Time'], ['devExamTime', 'Exam Time'], ['parentMeetingTime', 'Parent Meeting Time']]);
    } catch (err) { showToast(errorMessage(err), 'error'); return; }
    if (allowSiblings && family.patients.length > 1) {
      family.patients[family.index] = data;
      family.patients = InitialFamily.syncShared(family.patients, data);
      let patients;
      try { patients = family.patients.map(normalizeFamilyPatient).map(applyReconciledDoctorToData); }
      catch (err) { showToast(errorMessage(err), 'error'); return; }
      if (!(await confirmFamilyNameCoherence(patients))) return;
      try { InitialFamily.collectNames(patients); }
      catch (err) { showToast(errorMessage(err), 'error'); return; }
      const reason = await window.UX.askReason({ title: 'Save this family to Schedule Incomplete?', message: 'Each child will have their own record; the same follow-up reason will be used for this call.', label: 'Reason', placeholder: 'For example: parent needs to confirm school schedules.', confirmLabel: 'Save patients' });
      if (reason === null) return;
      const saveBtn = document.getElementById('saveIncompleteBtn');
      saveBtn.disabled = true;
      let saved = 0;
      try {
        for (const patient of patients) { await window.clinicAPI.addIncomplete(familyWithoutCardData(patient), reason); saved++; }
        showToast(`${saved} patients saved to Schedule Incomplete.`);
        renderScheduleIncompleteLanding();
      } catch (err) {
        showToast(`${saved} saved; one or more could not be saved: ${errorMessage(err)}`, 'error');
        saveBtn.disabled = false;
      }
      return;
    }
    if (!(await confirmSingleNameCoherence(data)).ok) return;
    let priorReason = '';
    if (context.incompleteRow) { try { priorReason = (await window.clinicAPI.getIncomplete(context.incompleteRow))?.comments || ''; } catch {} }
    const reason = await window.UX.askReason({ title: 'Why did the schedule not get completed?', message: 'This is saved with the patient in Schedule Incomplete so you know what to say when you call back.', label: 'Reason', placeholder: 'For example: needs to check work schedule, call back Friday afternoon.', value: priorReason, confirmLabel: 'Save to Schedule Incomplete' });
    if (reason === null) return;
    try {
      const safeData = familyWithoutCardData(data);
      if (context.incompleteRow) await window.clinicAPI.updateIncomplete(context.incompleteRow, { formData: safeData, status: 'Follow-up', comments: reason }, context.incompleteGuard || null);
      else await window.clinicAPI.addIncomplete(safeData, reason);
      showToast('Patient saved to Schedule Incomplete.');
      renderScheduleIncompleteLanding();
    } catch (err) { showToast(errorMessage(err), 'error'); }
  };
  if (document.getElementById('saveSetupOnly')) document.getElementById('saveSetupOnly').onclick = async () => {
    ensureCoherentAdminFields();
    const data = applyReconciledDoctorToData(collectForm(document.getElementById('initialForm')));
    if (!(await confirmSingleNameCoherence(data)).ok) return;
    try {
      normalizeDates(data, [['date', 'Date'], ['dob', 'D.O.B.'], ['youngExamDate', 'Young Child Exam Date'], ['devExamDate', 'Exam Date'], ['parentMeetingDate', 'Parent Meeting Date'], ['waitlistDate', 'Waitlist Date']]);
      normalizeTimes(data, [['youngExamTime', 'Exam Time'], ['devExamTime', 'Exam Time'], ['parentMeetingTime', 'Parent Meeting Time']]);
      await saveInitialFormBackToSetup(context.setupRow, familyWithoutCardData(data), context.setupGuard || null);
      showToast('New Patient Setup information updated.');
      renderSetupLanding(context.setupRow);
    } catch (err) { showToast(errorMessage(err), 'error'); }
  };
  document.getElementById('initialForm').onsubmit = async e => {
    e.preventDefault();
    ensureCoherentAdminFields();
    const data = applyReconciledDoctorToData(collectForm(e.currentTarget));
    try {
      normalizeDates(data, [['date', 'Date'], ['dob', 'D.O.B.'], ['youngExamDate', 'Young Child Exam Date'], ['devExamDate', 'Exam Date'], ['parentMeetingDate', 'Parent Meeting Date'], ['waitlistDate', 'Waitlist Date']]);
      normalizeTimes(data, [['youngExamTime', 'Exam Time'], ['devExamTime', 'Exam Time'], ['parentMeetingTime', 'Parent Meeting Time']]);
    } catch (err) { showToast(errorMessage(err), 'error'); return; }
    data.devExamType = normalizeExamType(data.devExamType);
    if (allowSiblings && family.patients.length > 1) {
      family.patients[family.index] = data;
      family.patients = InitialFamily.syncShared(family.patients, data);
      let patients;
      try {
        patients = family.patients.map(normalizeFamilyPatient).map(applyReconciledDoctorToData).map(familyWithoutCardData);
      } catch (err) { showToast(errorMessage(err), 'error'); return; }
      if (!(await confirmFamilyNameCoherence(patients))) return;
      try {
        InitialFamily.collectNames(patients);
      } catch (err) { showToast(errorMessage(err), 'error'); return; }
      const button = e.currentTarget.querySelector('[type=submit]');
      button.disabled = true;
      button.textContent = 'Generating sibling PDFs...';
      try {
        const exported = await window.clinicAPI.generateInitialFamilyPdfs(patients);
        if (!exported) { button.disabled = false; button.textContent = 'Generate PDFs & Continue'; return; }
        const entries = [];
        for (let i = 0; i < patients.length; i++) {
          const child = patients[i], pdf = exported.files[i];
          let waitlistError = '';
          try { await saveInitialWaitlistIfNeeded(child); } catch (err) { waitlistError = errorMessage(err); }
          const setup = await v210EnsureSetupFromInitial(child);
          entries.push({ data: child, pdf, setup, waitlistError });
        }
        currentInitialForm = patients[0];
        showToast(`${entries.length} individual PDFs generated.`);
        renderInitialFamilyTracking(entries);
      } catch (err) {
        showToast(errorMessage(err), 'error');
        button.disabled = false;
        button.textContent = 'Generate PDFs & Continue';
      }
      return;
    }
    if (!(await confirmSingleNameCoherence(data)).ok) return;
    const safeData = familyWithoutCardData(data);
    currentInitialForm = safeData;
    if (context.setupRow) {
      try {
        await saveInitialFormBackToSetup(context.setupRow, safeData, context.setupGuard || null);
        const result = await window.clinicAPI.generateInitialPdf(safeData);
        if (!result) { showToast('New Patient Setup was updated, but no new PDF was generated.'); renderSetupLanding(context.setupRow); return; }
        showToast('New Patient Setup updated and new PDF generated.');
        renderSetupLanding(context.setupRow);
      } catch (err) { showToast(errorMessage(err), 'error'); }
      return;
    }
    try {
      const result = await window.clinicAPI.generateInitialPdf(safeData);
      if (!result) return;
      generatedInitialPdf = result;
      let waitlistResult = null;
      try { waitlistResult = await saveInitialWaitlistIfNeeded(safeData); } catch (waitErr) { showToast(`PDF generated, but Waitlist could not be updated: ${errorMessage(waitErr)}`, 'error'); return; }
      const setup = await v210EnsureSetupFromInitial(safeData);
      currentInitialContext = { ...currentInitialContext, createdSetup: setup, waitlistResult };
      if (context.incompleteRow && (safeData.devExamDate || safeData.youngExamDate)) {
        try { await window.clinicAPI.updateIncomplete(context.incompleteRow, { status: 'Scheduled', formData: safeData }, context.incompleteGuard || null); } catch {}
      }
      if (setup.error) showToast(`PDF generated, but New Patient Setup could not be saved: ${setup.error}`, 'error');
      renderInitialTracking(safeData, result, setup);
    } catch (err) { showToast(errorMessage(err), 'error'); }
  };
}

function renderInitialTracking(data, pdf, setupState = null) {
  setHeader('Initial Contact & New Patient Setup');
  const examDate = data.devExamDate || data.youngExamDate || '', examType = normalizeExamType(data.devExamType) || data.youngExamType || '', parentMeeting = data.parentMeetingDate || '';
  appEl.innerHTML = `<div class="form-shell"><div class="section-heading"><div><a class="back" id="backInitial">← Back to Initial Contact</a><h1>Add to Payment Tracking</h1><p class="muted">The New Patient Setup record is saved independently. If the Payment Tracking Excel is open elsewhere, you can add it later from New Patient Setup.</p></div><button class="btn" id="openGeneratedPdf">Open Generated PDF</button></div><form id="trackingForm" class="form-card"><h2>From Initial Contact</h2><div class="grid three"><label>Patient Name<input name="patientName" value="${esc(data.patientName)}" readonly></label><label>Age<input name="age" value="${esc(data.age)}" readonly></label><label>Date of Initial Contact${dateTextInput('initialContactDate', data.date)}</label><label class="span-2">Referral Source<input name="referralSource" value="${esc(data.referralSource)}"></label><label>Exam Scheduled${dateTextInput('examScheduled', examDate)}</label><label>Exam Type<input name="examType" value="${esc(examType)}"></label><label>Parent Meeting${dateTextInput('parentMeeting', parentMeeting)}</label></div><h2>Payment</h2><div class="grid two"><label>Does the patient need a deposit?<select name="depositNeeded"><option value="YES" selected>YES</option><option value="NO">NO</option></select></label><label>Deposit taken?<input name="depositTaken" placeholder="Blank or choose a quick value below"></label></div><div class="quick-values"><span>Quick values:</span><button type="button" class="chip" data-deposit="YES via link">YES via link</button><button type="button" class="chip" data-deposit="YES via cc">YES via cc</button><button type="button" class="chip" data-deposit="NO/FES">NO/FES</button><button type="button" class="chip" data-deposit="">Clear</button></div><div class="form-actions"><button type="button" class="btn" id="cancelTracking">Finish Without Payment Tracking</button><button type="submit" class="btn btn-primary">Save &amp; Finish</button></div></form></div>`;
  document.getElementById('backInitial').onclick = () => renderInitialForm(currentInitialForm || {}, currentInitialContext || {});
  document.getElementById('openGeneratedPdf').onclick = () => window.clinicAPI.openGeneratedPdf(pdf.localPath).catch(e => showToast(errorMessage(e), 'error'));
  document.querySelectorAll('[data-deposit]').forEach(b => { b.onclick = () => { document.querySelector('[name=depositTaken]').value = b.dataset.deposit; }; });
  const setup = setupState || currentInitialContext?.createdSetup || { res: null, error: '' };
  document.getElementById('cancelTracking').onclick = async () => { renderInitialSuccess(data, pdf, null, setup.res, setup.error, 'Payment Tracking was skipped. You can add the patient later from New Patient Setup.'); };
  document.getElementById('trackingForm').onsubmit = async e => {
    e.preventDefault();
    const payload = Object.fromEntries(new FormData(e.currentTarget).entries());
    try { normalizeDates(payload, [['initialContactDate', 'Date of Initial Contact'], ['examScheduled', 'Exam Scheduled'], ['parentMeeting', 'Parent Meeting']]); }
    catch (err) { showToast(errorMessage(err), 'error'); return; }
    let trackingRes = null, trackingError = '';
    try {
      const list = await window.clinicAPI.listInitialTracking();
      const existing = list.records.find(x => window.UX ? window.UX.isSamePaymentRecord(x, payload) : (normalizeHeaderUI(x.patientName) === normalizeHeaderUI(payload.patientName) && !!payload.initialContactDate && x.initialContactDate === payload.initialContactDate));
      trackingRes = existing ? { rowNumber: existing._row, worksheet: list.worksheet, existing: true } : await window.clinicAPI.saveInitialTracking(payload);
    } catch (err) { trackingError = errorMessage(err); }
    const note = trackingError ? `New Patient Setup was saved, but Payment Tracking could not be updated: ${trackingError}` : (trackingRes?.existing ? 'Patient already existed in Payment Tracking.' : 'Saved to Payment Tracking.');
    renderInitialSuccess(payload, pdf, trackingRes, setup.res, setup.error, note, trackingError);
  };
}
