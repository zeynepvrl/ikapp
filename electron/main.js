const { app, BrowserWindow } = require('electron');
const path = require('path');
const {app, BrowserWindow} = require('electron');
const {autoUpdater} = require('electron-updater');

function createWindow() {
  const win = new BrowserWindow({
    width: 1200,
    height: 850,
    minWidth: 900,
    minHeight: 600,
    webPreferences: {
      nodeIntegration: true,
      contextIsolation: false,
    },
  });

  win.loadFile('index.html');
  win.setMenuBarVisibility(false);
  setTimeout(() => {
    autoUpdater.checkForUpdatesAndNotify();
  }, 3000);
}

app.whenReady().then(createWindow);

app.on('window-all-closed', () => {
  if (process.platform !== 'darwin') app.quit();
});

app.on('activate', () => {
  if (BrowserWindow.getAllWindows().length === 0) createWindow();
});


autoUpdater.on('update-available', () => {
  console.log('Güncelleme bulundu, indiriliyor...');
});

autoUpdater.on('update-downloaded', () => {
  console.log('Güncelleme indirildi, uygulama kapandığında kurulacak.');
});

autoUpdater.on('error', (err) => {
  console.error('Güncelleme hatası:', err);
});