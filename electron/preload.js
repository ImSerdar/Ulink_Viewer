'use strict';

const { contextBridge, ipcRenderer } = require('electron');

contextBridge.exposeInMainWorld('electronAPI', {
  isElectron: true,
  platform: process.platform,
  loadRoster: () => ipcRenderer.invoke('roster:load'),
  saveRoster: (accounts) => ipcRenderer.invoke('roster:save', accounts),
  loadSettings: () => ipcRenderer.invoke('settings:load'),
  saveSettings: (settings) => ipcRenderer.invoke('settings:save', settings),
  preparePartition: (partitionName) => ipcRenderer.invoke('session:prepare', partitionName),
  clearPartition: (partitionName) => ipcRenderer.invoke('session:clear', partitionName),
  openSpreadsheetDialog: () => ipcRenderer.invoke('file:open-dialog'),
  parseSpreadsheetBuffer: (bytes, fileName) =>
    ipcRenderer.invoke('file:parse-buffer', { bytes, fileName }),
  exportRosterDialog: (options) => ipcRenderer.invoke('file:export-dialog', options),
  detectTextBlaze: () => ipcRenderer.invoke('extensions:detect-text-blaze'),
  pickExtensionFolder: () => ipcRenderer.invoke('extensions:pick-folder'),
  openExternal: (url) => ipcRenderer.invoke('shell:open-external', url)
});
