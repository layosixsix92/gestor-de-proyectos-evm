const { app, BrowserWindow, shell } = require('electron');
const path = require('path');

// --- FLAGS ANTI-LAG (Aceleración de Hardware) ---
app.commandLine.appendSwitch('disable-renderer-backgrounding');
app.commandLine.appendSwitch('high-dpi-support', '1');
app.commandLine.appendSwitch('force_high_performance_gpu');
app.commandLine.appendSwitch('enable-smooth-scrolling');
app.commandLine.appendSwitch('enable-gpu-rasterization');

function createWindow() {
  const win = new BrowserWindow({
    width: 1400, 
    height: 900, 
    minWidth: 1100, 
    minHeight: 700,
    webPreferences: {
      nodeIntegration: true,
      contextIsolation: false,
      backgroundThrottling: false, 
      offscreen: false,
      webSecurity: false // Útil para leer archivos locales sin restricciones de CORS
    },
    show: false, // Evita el flash blanco al arrancar
    autoHideMenuBar: true // Oculta el menú superior (Archivo, Editar, etc.) para un look más profesional
  });

  // Muestra la ventana solo cuando esté lista y renderizada
  win.once('ready-to-show', () => win.show());

  // Redirigir enlaces externos (como tu botón de Soporte de WhatsApp) al navegador nativo
  win.webContents.setWindowOpenHandler(({ url }) => {
    shell.openExternal(url);
    return { action: 'deny' };
  });

  // --- LÓGICA VITE: Desarrollo vs Producción ---
  // Si estamos en desarrollo, carga el localhost de Vite. 
  // Si estamos en el .exe, carga el index.html compilado.
  const isDev = !app.isPackaged;

  if (isDev) {
    win.loadURL('http://localhost:5173');
  } else {
    win.loadFile(path.join(__dirname, 'dist', 'index.html'));
  }
}

app.whenReady().then(createWindow);

app.on('window-all-closed', () => {
  if (process.platform !== 'darwin') {
    app.quit();
  }
});

app.on('activate', () => {
  if (BrowserWindow.getAllWindows().length === 0) {
    createWindow();
  }
});