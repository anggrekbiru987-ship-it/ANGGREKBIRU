const { app, BrowserWindow, shell } = require('electron');
const http = require('node:http');
const fs = require('node:fs');
const path = require('node:path');

const MIME_TYPES = {
  '.html': 'text/html; charset=utf-8',
  '.js': 'text/javascript; charset=utf-8',
  '.mjs': 'text/javascript; charset=utf-8',
  '.css': 'text/css; charset=utf-8',
  '.json': 'application/json; charset=utf-8',
  '.png': 'image/png',
  '.jpg': 'image/jpeg',
  '.jpeg': 'image/jpeg',
  '.gif': 'image/gif',
  '.svg': 'image/svg+xml',
  '.ico': 'image/x-icon',
  '.webp': 'image/webp',
  '.woff': 'font/woff',
  '.woff2': 'font/woff2',
  '.ttf': 'font/ttf',
};

const DIST_DIR = path.join(__dirname, '..', 'dist');
const PREFERRED_PORT = 4173;
let staticServer = null;

function resolveSafeFilePath(urlPath) {
  const cleanPath = decodeURIComponent((urlPath || '/').split('?')[0]);
  const normalized = path.normalize(cleanPath).replace(/^(\.\.[/\\])+/, '');
  const relative = normalized === path.sep ? 'index.html' : normalized.replace(/^[/\\]+/, '');
  const candidate = path.resolve(DIST_DIR, relative);

  if (!candidate.startsWith(DIST_DIR)) {
    return null;
  }
  if (fs.existsSync(candidate) && fs.statSync(candidate).isFile()) {
    return candidate;
  }
  // SPA fallback for extension-less routes
  if (!path.extname(relative)) {
    const indexPath = path.join(DIST_DIR, 'index.html');
    if (fs.existsSync(indexPath)) return indexPath;
  }
  return null;
}

function startStaticServer() {
  return new Promise((resolve, reject) => {
    const server = http.createServer((req, res) => {
      try {
        const filePath = resolveSafeFilePath(req.url);
        if (!filePath) {
          res.writeHead(404, { 'Content-Type': 'text/plain; charset=utf-8' });
          res.end('Not Found');
          return;
        }
        const ext = path.extname(filePath).toLowerCase();
        res.writeHead(200, {
          'Content-Type': MIME_TYPES[ext] || 'application/octet-stream',
          'Cache-Control': ext === '.html' ? 'no-cache' : 'public, max-age=31536000',
        });
        fs.createReadStream(filePath).pipe(res);
      } catch {
        res.writeHead(500, { 'Content-Type': 'text/plain; charset=utf-8' });
        res.end('Internal Server Error');
      }
    });

    const listenOnPort = (port) => {
      server.once('error', (err) => {
        if (port !== 0 && (err.code === 'EADDRINUSE' || err.code === 'EACCES')) {
          listenOnPort(0);
        } else {
          reject(err);
        }
      });
      server.listen(port, '127.0.0.1', () => {
        const addr = server.address();
        staticServer = server;
        resolve(`http://localhost:${addr.port}`);
      });
    };

    listenOnPort(PREFERRED_PORT);
  });
}

function isAllowedAuthPopup(url) {
  if (!url || url === 'about:blank' || url.startsWith('about:blank')) {
    return true;
  }
  try {
    const parsed = new URL(url);
    return (
      /(^|\.)google\.(com|co\.id)$/i.test(parsed.hostname) ||
      parsed.hostname.endsWith('googleapis.com') ||
      parsed.hostname.endsWith('firebaseapp.com') ||
      parsed.hostname.endsWith('gstatic.com') ||
      parsed.hostname.endsWith('googleusercontent.com') ||
      parsed.hostname === 'localhost' ||
      parsed.hostname === '127.0.0.1'
    );
  } catch {
    return false;
  }
}

async function createMainWindow(appUrl) {
  const win = new BrowserWindow({
    width: 1280,
    height: 820,
    minWidth: 960,
    minHeight: 640,
    title: 'TirtaMeter DATA2025',
    autoHideMenuBar: true,
    backgroundColor: '#f8fafc',
    webPreferences: {
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: true,
    },
  });

  win.webContents.setWindowOpenHandler(({ url }) => {
    // Allow Firebase Google Sign-In popup windows (Firebase opens about:blank first, then redirects)
    if (isAllowedAuthPopup(url)) {
      return {
        action: 'allow',
        overrideBrowserWindowOptions: {
          width: 520,
          height: 680,
          autoHideMenuBar: true,
          parent: win,
          webPreferences: {
            contextIsolation: true,
            nodeIntegration: false,
            sandbox: true,
          },
        },
      };
    }
    if (/^https?:\/\//i.test(url)) {
      void shell.openExternal(url);
    }
    return { action: 'deny' };
  });

  win.webContents.on('did-create-window', (childWin) => {
    childWin.webContents.on('will-navigate', (event, targetUrl) => {
      if (!isAllowedAuthPopup(targetUrl)) {
        event.preventDefault();
        if (/^https?:\/\//i.test(targetUrl)) {
          void shell.openExternal(targetUrl);
        }
      }
    });
  });

  await win.loadURL(appUrl);
}

const hasLock = app.requestSingleInstanceLock();
if (!hasLock) {
  app.quit();
} else {
  app.whenReady().then(async () => {
    try {
      // Remove the Electron token so Google OAuth does not block sign-in as an unsupported browser
      app.userAgentFallback = app.userAgentFallback
        .replace(/\s*Electron\/[^\s]+/i, '')
        .trim();

      const appUrl = await startStaticServer();
      await createMainWindow(appUrl);

      app.on('activate', () => {
        if (BrowserWindow.getAllWindows().length === 0) {
          void createMainWindow(appUrl);
        }
      });
    } catch (err) {
      console.error('Failed to start TirtaMeter desktop app:', err);
      app.quit();
    }
  });

  app.on('second-instance', () => {
    const win = BrowserWindow.getAllWindows()[0];
    if (win) {
      if (win.isMinimized()) win.restore();
      win.focus();
    }
  });

  app.on('window-all-closed', () => {
    if (staticServer) {
      staticServer.close();
      staticServer = null;
    }
    if (process.platform !== 'darwin') {
      app.quit();
    }
  });
}
