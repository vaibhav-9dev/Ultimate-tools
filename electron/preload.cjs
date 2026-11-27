const { contextBridge } = require('electron');

contextBridge.exposeInMainWorld('ultimateOfficeDesktop', {
  platform: process.platform,
  arch: process.arch,
  isDesktopApp: true,
});
