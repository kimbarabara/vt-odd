// preload.js
// Renderer(UI)와 Main Process 사이의 안전한 통신 채널

const { contextBridge, ipcRenderer } = require('electron');

contextBridge.exposeInMainWorld('claudeAPI', {
  runSkill: (skillName, userInput) =>
    ipcRenderer.invoke('run-skill', { skillName, userInput }),
  saveXlsx: (words, fileName, phase1Count) =>
    ipcRenderer.invoke('save-xlsx', { words, fileName, phase1Count }),
});
