const { app, BrowserWindow, Menu, shell, dialog } = require("electron");
const path = require("path");

const isDev = process.env.NODE_ENV === "development" || !app.isPackaged;

function createWindow() {
  const win = new BrowserWindow({
    width: 1400,
    height: 900,
    minWidth: 1100,
    minHeight: 700,
    title: "LE MEILLEUR — Application de Caisse",
    webPreferences: {
      nodeIntegration: false,
      contextIsolation: true,
    },
    backgroundColor: "#0A0F1E",
    show: false,
  });

  if (isDev) {
    win.loadURL("http://localhost:5173");
  } else {
    win.loadFile(path.join(__dirname, "../dist/index.html"));
  }

  win.once("ready-to-show", () => {
    win.show();
    win.maximize();
  });

  win.webContents.setWindowOpenHandler(({ url }) => {
    shell.openExternal(url);
    return { action: "deny" };
  });

  return win;
}

function createMenu() {
  const template = [
    {
      label: "Application",
      submenu: [
        { label: "🏪 LE MEILLEUR — Caisse v1.0", enabled: false },
        { type: "separator" },
        { label: "Plein écran (F11)", accelerator: "F11", click: (_, win) => win.setFullScreen(!win.isFullScreen()) },
        { type: "separator" },
        { label: "Quitter", accelerator: "Alt+F4", click: () => app.quit() },
      ],
    },
    {
      label: "Affichage",
      submenu: [
        { label: "Actualiser", accelerator: "F5", role: "reload" },
        { type: "separator" },
        { label: "Zoom +", role: "zoomIn" },
        { label: "Zoom −", role: "zoomOut" },
        { label: "Zoom normal", role: "resetZoom" },
      ],
    },
    {
      label: "Aide",
      submenu: [
        {
          label: "À propos",
          click: () => {
            dialog.showMessageBox({
              type: "info",
              title: "LE MEILLEUR",
              message: "Application de caisse — LE MEILLEUR",
              detail: "Version 1.0.0\nDéveloppé pour le magasin LE MEILLEUR\nKinshasa, RDC",
            });
          },
        },
      ],
    },
  ];
  Menu.setApplicationMenu(Menu.buildFromTemplate(template));
}

app.whenReady().then(() => {
  createWindow();
  createMenu();
});

app.on("window-all-closed", () => {
  if (process.platform !== "darwin") app.quit();
});
