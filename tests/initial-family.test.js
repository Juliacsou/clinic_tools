const assert = require('node:assert/strict');
const Family = require('../src/initial-family');

assert.deepEqual(Family.sharedFields, ['date', 'referralSource']);
assert.deepEqual(Family.initialContactDefaults, ['parentName', 'phone', 'email']);

const first = {
  date: '10/22/2026', patientName: 'Child One', age: '7', dob: '04/01/2019',
  parentName: 'Parent Example', phone: '555-0100', email: 'parent@example.test',
  referralSource: 'School', doctorNotes: 'Only child one', devExamDate: '11/03/2026',
  cardNumber: 'TEST ONLY', cardCode: 'TEST', grade: '2nd', scriptVariant: 'standard',
  firstName: 'Child', lastName: 'One', birthSex: 'Female', examDoctor: 'Dr. McDermed',
  visionTherapist: 'VT One', pcTypeRequest: 'In-Person', schedulingNotes: 'Note One'
};

// 1. makeSibling copies truly shared fields AND initial contact defaults, while keeping clinical/admin fields per patient
const sibling2Base = Family.makeSibling(first);
for (const key of [...Family.sharedFields, ...Family.initialContactDefaults]) {
  assert.equal(sibling2Base[key], first[key], `${key} should be prefilled when adding a sibling`);
}
for (const field of [
  'patientName', 'age', 'dob', 'grade', 'doctorNotes', 'devExamDate',
  'firstName', 'lastName', 'birthSex', 'examDoctor', 'visionTherapist', 'pcTypeRequest', 'schedulingNotes',
  ...Family.privateCardFields
]) {
  assert.equal(sibling2Base[field], undefined, `${field} must stay specific to each patient`);
}

// 2. syncShared propagates ONLY date and referralSource; parentName, phone, and email stay completely independent
const sibling2 = {
  ...sibling2Base,
  patientName: 'Child Two',
  age: '4',
  devExamDate: '12/01/2026',
  parentName: 'Other Guardian',
  phone: '555-0200',
  email: 'guardian2@example.test'
};
const sibling3 = {
  ...Family.makeSibling(first),
  patientName: 'Child Three',
  age: '9',
  parentName: 'Parent Example',
  phone: '', // intentionally blank
  email: ''  // intentionally blank
};

// Editing contacts + shared fields on patient 1 must sync date & referralSource ONLY, without touching contacts of siblings 2 & 3
const firstEdited = {
  ...first,
  date: '10/25/2026',
  referralSource: 'Pediatrician',
  parentName: 'Parent Updated',
  phone: '555-0999',
  email: 'updated@example.test'
};
const syncedFromFirst = Family.syncShared([firstEdited, sibling2, sibling3], firstEdited);
assert.equal(syncedFromFirst[0].date, '10/25/2026');
assert.equal(syncedFromFirst[1].date, '10/25/2026');
assert.equal(syncedFromFirst[2].date, '10/25/2026');
assert.equal(syncedFromFirst[0].referralSource, 'Pediatrician');
assert.equal(syncedFromFirst[1].referralSource, 'Pediatrician');
assert.equal(syncedFromFirst[2].referralSource, 'Pediatrician');

// Contacts remain strictly independent on all three members (including intentional blanks on member 3)
assert.equal(syncedFromFirst[0].parentName, 'Parent Updated');
assert.equal(syncedFromFirst[0].phone, '555-0999');
assert.equal(syncedFromFirst[0].email, 'updated@example.test');
assert.equal(syncedFromFirst[1].parentName, 'Other Guardian');
assert.equal(syncedFromFirst[1].phone, '555-0200');
assert.equal(syncedFromFirst[1].email, 'guardian2@example.test');
assert.equal(syncedFromFirst[2].parentName, 'Parent Example');
assert.equal(syncedFromFirst[2].phone, '', 'Intentionally blank phone must stay blank');
assert.equal(syncedFromFirst[2].email, '', 'Intentionally blank email must stay blank');

// Editing/clearing contacts on member 2 must NOT alter member 1 or member 3
const sibling2Cleared = { ...syncedFromFirst[1], parentName: '', phone: '', email: '', referralSource: 'Dr. Referral' };
const syncedFromSecond = Family.syncShared([syncedFromFirst[0], sibling2Cleared, syncedFromFirst[2]], sibling2Cleared);
assert.equal(syncedFromSecond[0].referralSource, 'Dr. Referral');
assert.equal(syncedFromSecond[2].referralSource, 'Dr. Referral');
assert.equal(syncedFromSecond[0].parentName, 'Parent Updated');
assert.equal(syncedFromSecond[0].phone, '555-0999');
assert.equal(syncedFromSecond[0].email, 'updated@example.test');
assert.equal(syncedFromSecond[1].parentName, '');
assert.equal(syncedFromSecond[1].phone, '');
assert.equal(syncedFromSecond[1].email, '');
assert.equal(syncedFromSecond[2].parentName, 'Parent Example');
assert.equal(syncedFromSecond[2].phone, '');
assert.equal(syncedFromSecond[2].email, '');

// Adding a 4th member from the 1st member copies the 1st member's CURRENT contacts without touching existing members
const sibling4Base = Family.makeSibling(syncedFromSecond[0]);
assert.equal(sibling4Base.parentName, 'Parent Updated');
assert.equal(sibling4Base.phone, '555-0999');
assert.equal(sibling4Base.email, 'updated@example.test');
assert.equal(sibling4Base.date, '10/25/2026');
assert.equal(sibling4Base.referralSource, 'Dr. Referral');
assert.equal(sibling4Base.scriptVariant, 'standard');

// When adding a sibling from an active 2nd member with a different scriptVariant,
// scriptVariant is inherited from the active member while contacts still come from the 1st member
const activeSecondWithConcussion = {
  ...syncedFromSecond[1],
  parentName: 'Second Parent Only',
  phone: '555-8888',
  email: 'second@example.test',
  scriptVariant: 'concussion'
};
const siblingFromSecond = Family.makeSibling(syncedFromSecond[0], activeSecondWithConcussion);
assert.equal(siblingFromSecond.scriptVariant, 'concussion', 'New sibling must inherit scriptVariant from the active patient');
assert.equal(siblingFromSecond.parentName, 'Parent Updated', 'New sibling must still copy Parent Name from the first patient');
assert.equal(siblingFromSecond.phone, '555-0999', 'New sibling must still copy Phone from the first patient');
assert.equal(siblingFromSecond.email, 'updated@example.test', 'New sibling must still copy Email from the first patient');
assert.equal(siblingFromSecond.date, '10/25/2026');
assert.equal(siblingFromSecond.referralSource, 'Dr. Referral');

// Patient-specific fields and validation rules remain intact
assert.equal(syncedFromSecond[0].patientName, 'Child One');
assert.equal(syncedFromSecond[1].patientName, 'Child Two');
assert.equal(syncedFromSecond[0].devExamDate, '11/03/2026');
assert.equal(syncedFromSecond[1].devExamDate, '12/01/2026');
Family.collectNames(syncedFromSecond);
assert.throws(() => Family.collectNames([{ patientName: 'Kid' }, { patientName: ' kid ' }]), /more than once/);
assert.throws(() => Family.collectNames([{ patientName: 'A' }, {}]), /patient 2/);
assert.throws(() => Family.collectNames(Array.from({ length: 9 }, (_, i) => ({ patientName: `Patient ${i}` }))), /eight/);
console.log('Family intake rules passed');
