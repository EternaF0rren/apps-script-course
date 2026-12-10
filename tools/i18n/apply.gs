/**
 * Служебный скрипт автора курса: применяет пакет правок перевода к англоязычной копии урока.
 * Пакет — JSON с documentId, revisionId и списком запросов Docs API (собирается в Python
 * из прочитанного документа). Нужен отдельный проект Apps Script с подключённым
 * сервисом Google Docs API (Services → Docs).
 */
const I18N_BASE = 'https://raw.githubusercontent.com/EternaF0rren/apps-script-course/main/tools/i18n/';

function applyBatch_(name) {
  const b = JSON.parse(UrlFetchApp.fetch(I18N_BASE + name + '.json?t=' + Date.now()).getContentText());
  // Защита: если документ изменился после чтения, Google отклонит весь пакет целиком
  const res = Docs.Documents.batchUpdate(
    { requests: b.requests, writeControl: { requiredRevisionId: b.revisionId } }, b.documentId);
  if (b.after && b.after.length) {
    Docs.Documents.batchUpdate(
      { requests: b.after, writeControl: { requiredRevisionId: res.writeControl.requiredRevisionId } }, b.documentId);
  }
  console.log(name + ': ' + b.requests.length + ' + ' + (b.after || []).length + ' requests applied');
}

function applyM0() { applyBatch_('M0'); }
function applyM1() { applyBatch_('M1'); }
function applyM2() { applyBatch_('M2'); }
function applyM3() { applyBatch_('M3'); }
function applyM4() { applyBatch_('M4'); }
function applyM5() { applyBatch_('M5'); }
function applyM6() { applyBatch_('M6'); }
function applyM7() { applyBatch_('M7'); }
function applyM8() { applyBatch_('M8'); }
function applyMP() { applyBatch_('MP'); }
