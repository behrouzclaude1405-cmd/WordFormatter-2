const { app, BrowserWindow, ipcMain, dialog, Menu, shell } = require('electron');
const path = require('path'), fs = require('fs'), os = require('os');

const ICON = path.join(__dirname, 'assets', 'logo.png');
let win;

function createWindow() {
  Menu.setApplicationMenu(null);
  win = new BrowserWindow({
    width: 1000, height: 820, minWidth: 720, minHeight: 560,
    title: 'تبدیل سوال و جواب به A4 دو ستونه',
    icon: ICON, autoHideMenuBar: true, backgroundColor: '#f4f7f8',
    webPreferences: { preload: path.join(__dirname, 'preload.js'), contextIsolation: true, nodeIntegration: false, sandbox: true }
  });
  win.loadFile(path.join(__dirname, 'app', 'index.html'));
  win.webContents.setWindowOpenHandler(({ url }) => { shell.openExternal(url); return { action: 'deny' }; });
}

// ساخت PDF از صفحه‌های HTML و ذخیره با پنجره‌ی «ذخیره به‌عنوان»
ipcMain.handle('save-pdf', async (_e, html, suggestedName) => {
  const tmp = path.join(os.tmpdir(), 'qa-conv-' + Date.now() + '.html');
  fs.writeFileSync(tmp, html, 'utf8');
  const w = new BrowserWindow({ show: false, webPreferences: { sandbox: true } });
  try {
    await w.loadFile(tmp);
    await new Promise(r => setTimeout(r, 400));
    const data = await w.webContents.printToPDF({ pageSize: 'A4', landscape: true, printBackground: true, preferCSSPageSize: true, margins: { marginType: 'none' } });
    const r = await dialog.showSaveDialog(win, { defaultPath: suggestedName || 'output.pdf', filters: [{ name: 'PDF', extensions: ['pdf'] }] });
    if (r.canceled || !r.filePath) return null;
    fs.writeFileSync(r.filePath, data);
    return r.filePath;
  } finally { w.destroy(); try { fs.unlinkSync(tmp); } catch (e) {} }
});

app.whenReady().then(createWindow);
app.on('window-all-closed', () => app.quit());
