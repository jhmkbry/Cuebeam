const { app, BrowserWindow, screen } = require('electron');
const path = require('node:path');

function createWindow() {
  const win = new BrowserWindow({
    width: 1440,
    height: 960,
    minWidth: 980,
    minHeight: 680,
    backgroundColor: '#0e1013',
    title: 'Cuebeam',
    webPreferences: {
      nodeIntegration: false,
      contextIsolation: true
    }
  });
  win.webContents.setWindowOpenHandler(({ frameName }) => {
    if (frameName === 'cuebeam-stage') {
      return {
        action: 'allow',
        overrideBrowserWindowOptions: {
          title: 'Cuebeam Stage',
          backgroundColor: '#090b0c',
          autoHideMenuBar: true,
          fullscreen: false,
          webPreferences: {
            nodeIntegration: false,
            contextIsolation: true
          }
        }
      };
    }
    return { action: 'allow' };
  });

  win.webContents.on('did-create-window', (childWin, details) => {
    if (details.frameName === 'cuebeam-stage') {
      childWin.setMenuBarVisibility(false);

      // Put the stage on the second display when one is connected. Electron
      // can do this reliably; regular browser windows cannot request a
      // specific monitor for security reasons.
      const displays = screen.getAllDisplays();
      const parentBounds = win.getBounds();
      const parentCenter = {
        x: parentBounds.x + Math.round(parentBounds.width / 2),
        y: parentBounds.y + Math.round(parentBounds.height / 2)
      };
      const parentDisplay = screen.getDisplayNearestPoint(parentCenter);
      const targetDisplay = displays.find(display => display.id !== parentDisplay.id) || parentDisplay;
      childWin.setBounds(targetDisplay.bounds);
      childWin.setFullScreen(true);

      childWin.webContents.on('before-input-event', (event, input) => {
        if (input.type !== 'keyDown') return;
        const isF = (input.key === 'f' || input.key === 'F') && !input.control && !input.meta && !input.alt;
        if (input.key === 'F11' || isF) {
          event.preventDefault();
          childWin.setFullScreen(!childWin.isFullScreen());
        } else if (input.key === 'Escape' && childWin.isFullScreen()) {
          event.preventDefault();
          childWin.setFullScreen(false);
        }
      });
    }
  });

  win.loadFile(path.join(__dirname, 'index.html'));
}

app.whenReady().then(() => {
  createWindow();
  app.on('activate', () => {
    if (BrowserWindow.getAllWindows().length === 0) createWindow();
  });
});

app.on('window-all-closed', () => {
  if (process.platform !== 'darwin') app.quit();
});
