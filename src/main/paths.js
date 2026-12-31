'use strict';

const fs = require('fs');
const fsp = fs.promises;
const path = require('path');
const ExcelJS = require('exceljs');
const WorkbookSettings = require('../workbook-settings');
const WorkbookIO = require('../workbook-io');

function createClinicPaths({ app, appRoot, dataDir }) {
  function templatePath(filename) {
    return app.isPackaged
      ? path.join(process.resourcesPath, 'template', filename)
      : path.join(appRoot(), 'assets', filename);
  }

  function referralsDir() { return path.join(dataDir(), 'referrals'); }
  function backupsDir() { return path.join(dataDir(), 'backups'); }
  function defaultReferralWorkbookPath() { return path.join(dataDir(), 'Referral_Follow_Up.xlsx'); }
  function referralSettingsPath() { return path.join(referralsDir(), 'settings.json'); }
  function referralWorkbookState() { return WorkbookSettings.resolveWorkbookPath(referralSettingsPath(), defaultReferralWorkbookPath()); }
  function workbookPath() { return referralWorkbookState().workbookPath; }

  function initialDir() { return path.join(dataDir(), 'initial-contact'); }
  function initialFormsDir() { return path.join(initialDir(), 'forms'); }
  function initialBackupsDir() { return path.join(initialDir(), 'backups'); }
  function initialSettingsPath() { return path.join(initialDir(), 'settings.json'); }
  function initialSimulationPath() { return path.join(initialDir(), 'Initial_Contact_Tracking_SIMULATION.xlsx'); }

  function cancellationDir() { return path.join(dataDir(), 'exam-cancellations'); }
  function cancellationBackupsDir() { return path.join(cancellationDir(), 'backups'); }
  function cancellationSettingsPath() { return path.join(cancellationDir(), 'settings.json'); }
  function cancellationSimulationPath() { return path.join(cancellationDir(), 'Exam_Cancellations_SIMULATION.xlsx'); }

  function setupDir() { return path.join(dataDir(), 'new-patient-setup'); }
  function setupBackupsDir() { return path.join(setupDir(), 'backups'); }
  function defaultSetupWorkbookPath() { return path.join(setupDir(), 'New_Patient_Setup.xlsx'); }
  function setupSettingsPath() { return path.join(setupDir(), 'setup-settings.json'); }
  function setupWorkbookState() { return WorkbookSettings.resolveWorkbookPath(setupSettingsPath(), defaultSetupWorkbookPath()); }
  function setupWorkbookPath() { return setupWorkbookState().workbookPath; }
  function setupFormDataPath() { return path.join(setupDir(), 'initial-contact-data.json'); }

  function defaultIncompleteWorkbookPath() { return path.join(setupDir(), 'Schedule_Incomplete.xlsx'); }
  function incompleteSettingsPath() { return path.join(setupDir(), 'incomplete-settings.json'); }
  function incompleteWorkbookState() { return WorkbookSettings.resolveWorkbookPath(incompleteSettingsPath(), defaultIncompleteWorkbookPath()); }
  function incompleteWorkbookPath() { return incompleteWorkbookState().workbookPath; }
  function incompleteBackupsDir() { return path.join(setupDir(), 'schedule-incomplete-backups'); }

  function waitlistDir() { return path.join(dataDir(), 'waitlist'); }
  function waitlistBackupsDir() { return path.join(waitlistDir(), 'backups'); }
  function waitlistSettingsPath() { return path.join(waitlistDir(), 'settings.json'); }
  function defaultOpeningsWorkbookPath() { return path.join(waitlistDir(), 'Openings.xlsx'); }
  function openingsSettingsPath() { return path.join(waitlistDir(), 'openings-settings.json'); }
  function openingsWorkbookState() { return WorkbookSettings.resolveWorkbookPath(openingsSettingsPath(), defaultOpeningsWorkbookPath()); }
  function waitlistOpeningsPath() { return openingsWorkbookState().workbookPath; }
  function reportsDir() { return path.join(dataDir(), 'reports'); }

  async function replaceKnownBrokenWorkbook(targetPath, templateFile, knownBadHashes) {
    if (!fs.existsSync(targetPath)) return;
    const hash = WorkbookIO.fileSha256(targetPath);
    if (!knownBadHashes.includes(hash)) return;
    const recoveryDir = path.join(path.dirname(targetPath), 'recovery-backups');
    await fsp.mkdir(recoveryDir, { recursive: true });
    const stamp = new Date().toISOString().replace(/[-:T.Z]/g, '').slice(0, 17);
    await fsp.copyFile(targetPath, path.join(recoveryDir, `${path.basename(targetPath, '.xlsx')}_pre_v2_6_${stamp}.xlsx`));
    await fsp.copyFile(templateFile, targetPath);
  }

  async function ensureOpeningsWorkbook() {
    await fsp.mkdir(waitlistDir(), { recursive: true });
    if (!fs.existsSync(defaultOpeningsWorkbookPath())) {
      const wb = new ExcelJS.Workbook();
      const ws = wb.addWorksheet('Openings');
      ws.addRow(['Dr', 'Appointment Type', 'Date', 'Time']);
      ws.getRow(1).font = { bold: true, color: { argb: 'FFFFFFFF' } };
      ws.getRow(1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF17345C' } };
      ws.columns = [{ width: 18 }, { width: 22 }, { width: 15 }, { width: 14 }];
      ws.autoFilter = 'A1:D1';
      await WorkbookIO.safeWriteWorkbook(defaultOpeningsWorkbookPath(), wb, { label: 'Waitlist Openings workbook' });
    }
  }

  async function ensureDataFiles() {
    await fsp.mkdir(referralsDir(), { recursive: true });
    await fsp.mkdir(backupsDir(), { recursive: true });
    await fsp.mkdir(initialFormsDir(), { recursive: true });
    await fsp.mkdir(initialBackupsDir(), { recursive: true });
    await fsp.mkdir(cancellationBackupsDir(), { recursive: true });
    await fsp.mkdir(setupBackupsDir(), { recursive: true });
    await fsp.mkdir(incompleteBackupsDir(), { recursive: true });
    await fsp.mkdir(waitlistBackupsDir(), { recursive: true });
    await fsp.mkdir(reportsDir(), { recursive: true });

    const defaults = [
      [defaultReferralWorkbookPath(), 'Referral_Follow_Up.xlsx'],
      [initialSimulationPath(), 'Initial_Contact_Tracking_SIMULATION.xlsx'],
      [cancellationSimulationPath(), 'Exam_Cancellations_SIMULATION.xlsx'],
      [defaultSetupWorkbookPath(), 'New_Patient_Setup.xlsx'],
      [defaultIncompleteWorkbookPath(), 'Schedule_Incomplete.xlsx']
    ];
    for (const [target, tpl] of defaults) {
      if (!fs.existsSync(target)) {
        await fsp.copyFile(templatePath(tpl), target);
      }
    }

    await ensureOpeningsWorkbook();

    // v2.5 shipped two internal workbooks with an Excel table definition that
    // ExcelJS could not parse. Repair only the untouched v2.5 copies by hash,
    // preserving any workbook that the user has already changed.
    await replaceKnownBrokenWorkbook(
      cancellationSimulationPath(),
      templatePath('Exam_Cancellations_SIMULATION.xlsx'),
      ['7130e7c20332b5b749b72bc3da6508401720ed31e4e1dec0419a138c56da5d93']
    );
    await replaceKnownBrokenWorkbook(
      defaultSetupWorkbookPath(),
      templatePath('New_Patient_Setup.xlsx'),
      ['94f94bc9725debee4222f4eacce9a891fea15518e35c060c657f9a7e8a4299e8']
    );
  }

  return {
    appRoot,
    dataDir,
    templatePath,
    referralsDir,
    backupsDir,
    defaultReferralWorkbookPath,
    referralSettingsPath,
    referralWorkbookState,
    workbookPath,
    initialDir,
    initialFormsDir,
    initialBackupsDir,
    initialSettingsPath,
    initialSimulationPath,
    cancellationDir,
    cancellationBackupsDir,
    cancellationSettingsPath,
    cancellationSimulationPath,
    setupDir,
    setupBackupsDir,
    defaultSetupWorkbookPath,
    setupSettingsPath,
    setupWorkbookState,
    setupWorkbookPath,
    setupFormDataPath,
    defaultIncompleteWorkbookPath,
    incompleteSettingsPath,
    incompleteWorkbookState,
    incompleteWorkbookPath,
    incompleteBackupsDir,
    waitlistDir,
    waitlistBackupsDir,
    waitlistSettingsPath,
    defaultOpeningsWorkbookPath,
    openingsSettingsPath,
    openingsWorkbookState,
    waitlistOpeningsPath,
    reportsDir,
    ensureOpeningsWorkbook,
    ensureDataFiles
  };
}

module.exports = { createClinicPaths };
