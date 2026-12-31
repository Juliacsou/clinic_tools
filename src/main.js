'use strict';

const { app, BrowserWindow, ipcMain, dialog, shell, clipboard } = require('electron');
const path = require('path');
const { pathToFileURL } = require('url');
const { createClinicPaths } = require('./main/paths');
const { ALLOWED_USERS, createSessionUserStore } = require('./main/audit-user');
const { registerReferralsBackend } = require('./main/referrals-backend');
const { registerInitialBackend } = require('./main/initial-backend');
const { registerCancellationsBackend } = require('./main/cancellations-backend');
const { registerSetupBackend } = require('./main/setup-backend');
const { registerIncompleteBackend } = require('./main/incomplete-backend');
const { registerWaitlistBackend } = require('./main/waitlist-backend');
const registerWeeklyBackend = require('./weekly-backend');
const registerMonthlyBackend = require('./monthly-backend');

let mainWindow;
let writeQueue = Promise.resolve();
const userSession = createSessionUserStore();

function appRoot() {
  if (app.isPackaged) {
    return process.env.PORTABLE_EXECUTABLE_DIR || path.dirname(process.execPath);
  }
  return path.resolve(__dirname, '..');
}

const dataFolder = require('./data-directory').manager(app, () => path.join(appRoot(), 'data'));
function dataDir() { return dataFolder.current(); }
function getMainWindow() { return mainWindow; }

function queueWrite(fn) {
  const task = writeQueue.then(fn, fn);
  writeQueue = task.catch(() => {});
  return task;
}

const paths = createClinicPaths({ app, appRoot, dataDir });

// Core app IPC handlers
ipcMain.handle('app:get-current-user', async () => ({
  user: userSession.getCurrentUser(),
  allowedUsers: ALLOWED_USERS
}));
ipcMain.handle('app:set-current-user', async (_, name) => userSession.setCurrentUser(name));
ipcMain.handle('app:data-location', async () => dataDir());
ipcMain.handle('app:choose-data-location', () => queueWrite(async () => {
  const picker = await dialog.showOpenDialog(mainWindow, {
    title: 'Choose Clinic Tools data folder',
    properties: ['openDirectory', 'createDirectory']
  });
  if (picker.canceled || !picker.filePaths[0]) return null;
  const destination = await dataFolder.describe(picker.filePaths[0]);
  if (destination.kind === 'current') return { path: dataDir(), unchanged: true };
  const existing = destination.kind === 'existing';
  const choice = await dialog.showMessageBox(mainWindow, {
    type: 'question',
    buttons: [existing ? 'Use this existing data folder' : 'Copy my current data here', 'Cancel'],
    defaultId: 1,
    cancelId: 1,
    noLink: true,
    title: 'Confirm data folder',
    message: existing ? 'Use the existing Clinic Tools data in this folder?' : 'Copy all existing Clinic Tools data into this empty folder?',
    detail: (existing
      ? 'Nothing will be copied or overwritten. Verify this is the correct existing data folder.'
      : 'The current data folder will remain intact as a backup. No files will be deleted.') + '\n\n' + destination.path
  });
  if (choice.response !== 0) return null;
  const result = await dataFolder.switchTo(destination.path, existing ? 'existing' : 'copy');
  await paths.ensureDataFiles();
  return result;
}));
ipcMain.handle('app:copy-text', async (_, text) => {
  if (text !== null && text !== undefined && typeof text !== 'string' && typeof text !== 'number') {
    throw new Error('Invalid clipboard payload.');
  }
  const value = String(text ?? '');
  if (value.length > 200000) throw new Error('Clipboard payload is too large.');
  clipboard.writeText(value);
  return true;
});

// Domain backends
const backendCtx = { ipcMain, dialog, shell, getMainWindow, paths, queueWrite, userSession };
const { markMatchingReferralScheduled } = registerReferralsBackend(backendCtx);
registerInitialBackend(backendCtx);
registerCancellationsBackend(backendCtx);
registerSetupBackend(backendCtx);
registerIncompleteBackend({ ...backendCtx, markMatchingReferralScheduled });
registerWaitlistBackend(backendCtx);

/* Weekly & Monthly Reports: separate, privacy-preserving Crystal PM CSV import + Excel export. */
registerWeeklyBackend({ ipcMain, dialog, shell, mainWindow: getMainWindow, dataDir, queueWrite });
registerMonthlyBackend({ ipcMain, dialog, shell, mainWindow: getMainWindow, dataDir, queueWrite });

function createWindow() {
  mainWindow = new BrowserWindow({
    width: 1550,
    height: 900,
    minWidth: 1120,
    minHeight: 720,
    backgroundColor: '#f4f7fb',
    icon: path.join(__dirname, 'icon.png'),
    autoHideMenuBar: true,
    webPreferences: {
      preload: path.join(__dirname, 'preload.js'),
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: true,
      webSecurity: true
    }
  });
  const indexPath = path.join(__dirname, 'index.html');
  const allowedUrl = pathToFileURL(indexPath).href;
  mainWindow.webContents.setWindowOpenHandler(() => ({ action: 'deny' }));
  mainWindow.webContents.on('will-navigate', (event, targetUrl) => {
    if (targetUrl !== allowedUrl) event.preventDefault();
  });
  mainWindow.webContents.on('will-attach-webview', (event) => {
    event.preventDefault();
  });
  mainWindow.loadFile(indexPath);
}

app.whenReady().then(async () => {
  dataFolder.initialise();
  await paths.ensureDataFiles();
  createWindow();
  app.on('activate', () => { if (BrowserWindow.getAllWindows().length === 0) createWindow(); });
}).catch(e => {
  dialog.showErrorBox('Clinic Tools data folder', e.message);
  app.quit();
});

app.on('window-all-closed', () => {
  if (process.platform !== 'darwin') app.quit();
});
