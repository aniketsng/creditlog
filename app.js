(function () {
  'use strict';

  const STORAGE_KEY = 'hisab-ledger-v1';
  const state = { parties: [], entries: [], selectedPartyId: null, query: '' };
  let persistedData = { parties: [], entries: [] };
  const moneyFormat = new Intl.NumberFormat('en-IN', { style: 'currency', currency: 'INR', maximumFractionDigits: 2 });
  const dateFormat = new Intl.DateTimeFormat('en-IN', { day: 'numeric', month: 'short', year: 'numeric' });
  const root = document.querySelector('#view-root');
  const partyDialog = document.querySelector('#party-dialog');
  const entryDialog = document.querySelector('#entry-dialog');
  const dataDialog = document.querySelector('#data-dialog');
  const settingsDatabaseName = 'credit-log-settings';
  const settingsStoreName = 'settings';
  const excelHandleKey = 'auto-save-workbook';
  let excelFileHandle = null;
  let excelPermissionState = 'off';
  let excelWriteQueue = Promise.resolve();
  let toastTimer;

  function uid() {
    return globalThis.crypto?.randomUUID ? crypto.randomUUID() : `h-${Date.now()}-${Math.random().toString(36).slice(2, 10)}`;
  }

  function escapeHtml(value) {
    return String(value ?? '').replace(/[&<>"']/g, (character) => ({
      '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;'
    })[character]);
  }

  function money(value) {
    return moneyFormat.format(Math.round((Number(value) + Number.EPSILON) * 100) / 100);
  }

  function todayValue() {
    const now = new Date();
    return `${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, '0')}-${String(now.getDate()).padStart(2, '0')}`;
  }

  function dateLabel(value) {
    if (!value) return 'No date';
    const date = new Date(`${value}T12:00:00`);
    return Number.isNaN(date.getTime()) ? 'No date' : dateFormat.format(date);
  }

  function toast(message) {
    const element = document.querySelector('#toast');
    element.textContent = message;
    element.classList.add('show');
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => element.classList.remove('show'), 3200);
  }

  function load() {
    try {
      const saved = JSON.parse(localStorage.getItem(STORAGE_KEY) || '{"parties":[],"entries":[]}');
      if (!Array.isArray(saved.parties) || !Array.isArray(saved.entries)) throw new Error('Stored ledger data has an unexpected format.');
      state.parties = saved.parties;
      state.entries = saved.entries;
      persistedData = { parties: saved.parties.map((party) => ({ ...party })), entries: saved.entries.map((entry) => ({ ...entry })) };
    } catch (error) {
      console.error('Could not load the saved ledger.', error);
      toast('Saved data could not be read. Your existing browser data has not been changed.');
    }
  }

  function save() {
    try {
      const serialized = JSON.stringify({ parties: state.parties, entries: state.entries });
      localStorage.setItem(STORAGE_KEY, serialized);
      persistedData = JSON.parse(serialized);
      queueExcelAutoSave();
      return true;
    } catch (error) {
      state.parties = persistedData.parties;
      state.entries = persistedData.entries;
      console.error('Could not save ledger changes.', error);
      toast('Could not save changes in this browser. Check available storage and try again.');
      return false;
    }
  }

  function openSettingsDatabase() {
    if (!window.indexedDB) throw new Error('This browser does not support saved Excel auto-save settings.');
    return new Promise((resolve, reject) => {
      const request = indexedDB.open(settingsDatabaseName, 1);
      request.onupgradeneeded = () => {
        if (!request.result.objectStoreNames.contains(settingsStoreName)) {
          request.result.createObjectStore(settingsStoreName);
        }
      };
      request.onsuccess = () => resolve(request.result);
      request.onerror = () => reject(request.error || new Error('Could not open Excel auto-save settings.'));
      request.onblocked = () => reject(new Error('Excel auto-save settings are blocked by another open app tab.'));
    });
  }

  async function settingsRequest(mode, operation) {
    const database = await openSettingsDatabase();
    try {
      return await new Promise((resolve, reject) => {
        const transaction = database.transaction(settingsStoreName, mode);
        const request = operation(transaction.objectStore(settingsStoreName));
        let result;
        request.onsuccess = () => { result = request.result; };
        request.onerror = () => reject(request.error || new Error('Could not access Excel auto-save settings.'));
        transaction.oncomplete = () => resolve(result);
        transaction.onerror = () => reject(transaction.error || new Error('Could not save Excel auto-save settings.'));
        transaction.onabort = () => reject(transaction.error || new Error('Excel auto-save settings update was cancelled.'));
      });
    } finally {
      database.close();
    }
  }

  function updateExcelAutoSaveUi() {
    const title = document.querySelector('#excel-autosave-title');
    const status = document.querySelector('#excel-autosave-status');
    const disableButton = document.querySelector('.excel-autosave-disable');
    if (!title || !status || !disableButton) return;

    if (!excelFileHandle) {
      title.textContent = 'Set up Excel auto-save';
      status.textContent = excelPermissionState === 'error'
        ? 'Auto-save settings could not be restored'
        : 'Choose a workbook to update it automatically';
      disableButton.hidden = true;
      return;
    }

    title.textContent = 'Change Excel auto-save file';
    status.textContent = excelPermissionState === 'ready'
      ? `Automatically updating ${excelFileHandle.name}`
      : `Choose this file again to resume updates: ${excelFileHandle.name}`;
    disableButton.hidden = false;
  }

  async function restoreExcelAutoSave() {
    try {
      excelFileHandle = await settingsRequest('readonly', (store) => store.get(excelHandleKey)) || null;
      if (excelFileHandle) {
        const permission = await excelFileHandle.queryPermission({ mode: 'readwrite' });
        excelPermissionState = permission === 'granted' ? 'ready' : 'needs-permission';
      }
    } catch (error) {
      console.error('Could not restore Excel auto-save settings.', error);
      excelPermissionState = 'error';
    }
    updateExcelAutoSaveUi();
  }

  async function writeExcelWorkbook(fileHandle, data) {
    const permission = await fileHandle.queryPermission({ mode: 'readwrite' });
    if (permission !== 'granted') throw new Error('File access is no longer allowed. Choose the workbook again from Import / Export.');
    const bytes = window.creditLogExcel.createWorkbook(data);
    const writable = await fileHandle.createWritable();
    try {
      await writable.write(bytes);
      await writable.close();
    } catch (error) {
      try {
        await writable.abort();
      } catch (abortError) {
        console.error('Could not cancel an incomplete Excel file update.', abortError);
      }
      throw error;
    }
  }

  function queueExcelAutoSave() {
    if (!excelFileHandle) return;
    const fileHandle = excelFileHandle;
    const data = {
      parties: state.parties.map((party) => ({ ...party })),
      entries: state.entries.map((entry) => ({ ...entry }))
    };
    excelWriteQueue = excelWriteQueue.then(() => writeExcelWorkbook(fileHandle, data)).then(
      () => {
        if (fileHandle !== excelFileHandle) return;
        excelPermissionState = 'ready';
        updateExcelAutoSaveUi();
      },
      (error) => {
        if (fileHandle !== excelFileHandle) return;
        console.error('Excel auto-save failed.', error);
        excelPermissionState = 'needs-permission';
        updateExcelAutoSaveUi();
        toast(`Saved in Credit Log, but Excel auto-save failed: ${error.message}`);
      }
    );
  }

  async function setupExcelAutoSave() {
    if (!window.isSecureContext || typeof window.showSaveFilePicker !== 'function') {
      toast('Excel auto-save needs a supported browser on localhost or HTTPS. Your records will still save in Credit Log.');
      return;
    }
    try {
      const fileHandle = await window.showSaveFilePicker({
        suggestedName: 'credit-log.xlsx',
        types: [{
          description: 'Excel workbook',
          accept: { 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet': ['.xlsx'] }
        }]
      });
      if (!confirm(`Credit Log will replace the contents of "${fileHandle.name}" with its people and entries. Continue?`)) return;
      await excelWriteQueue;
      const data = {
        parties: state.parties.map((party) => ({ ...party })),
        entries: state.entries.map((entry) => ({ ...entry }))
      };
      await writeExcelWorkbook(fileHandle, data);
      await settingsRequest('readwrite', (store) => store.put(fileHandle, excelHandleKey));
      excelFileHandle = fileHandle;
      excelPermissionState = 'ready';
      updateExcelAutoSaveUi();
      toast(`Excel auto-save is on for ${fileHandle.name}.`);
    } catch (error) {
      if (error.name === 'AbortError') return;
      console.error('Could not set up Excel auto-save.', error);
      toast(`Could not set up Excel auto-save: ${error.message}`);
    }
  }

  async function disableExcelAutoSave() {
    const previousHandle = excelFileHandle;
    excelFileHandle = null;
    updateExcelAutoSaveUi();
    try {
      await excelWriteQueue;
      await settingsRequest('readwrite', (store) => store.delete(excelHandleKey));
      excelPermissionState = 'off';
      updateExcelAutoSaveUi();
      toast('Excel auto-save turned off.');
    } catch (error) {
      excelFileHandle = previousHandle;
      excelPermissionState = 'ready';
      updateExcelAutoSaveUi();
      console.error('Could not turn off Excel auto-save.', error);
      toast(`Could not turn off Excel auto-save: ${error.message}`);
    }
  }

  function partyBalance(partyId) {
    return state.entries.reduce((balance, entry) => {
      if (entry.partyId !== partyId) return balance;
      return balance + (entry.direction === 'given' ? Number(entry.amount) : -Number(entry.amount));
    }, 0);
  }

  function partyEntries(partyId) {
    return state.entries.filter((entry) => entry.partyId === partyId)
      .sort((a, b) => b.date.localeCompare(a.date) || (b.createdAt || '').localeCompare(a.createdAt || ''));
  }

  function signedBalance(balance) {
    if (balance > 0) return `<strong class="positive">${money(balance)}</strong><small>To receive</small>`;
    if (balance < 0) return `<strong class="negative">${money(Math.abs(balance))}</strong><small>To pay</small>`;
    return '<strong>₹0</strong><small>Settled</small>';
  }

  function avatar(party) {
    const initials = party.name.trim().split(/\s+/).slice(0, 2).map((part) => part[0] || '').join('');
    return `<span class="avatar ${party.type === 'Supplier' ? 'alt' : ''}">${escapeHtml(initials || '?')}</span>`;
  }

  function partyCard(party) {
    const balance = partyBalance(party.id);
    const entries = partyEntries(party.id);
    const entryCount = entries.length;
    return `<article class="party-card">
      <div class="party-card-main-row">
        <button class="party-card-main" type="button" data-action="open-party" data-id="${escapeHtml(party.id)}" aria-label="Open ${escapeHtml(party.name)} details">
          ${avatar(party)}<span class="row-copy"><strong>${escapeHtml(party.name)}</strong><small>${escapeHtml(party.type || 'Customer')}${party.phone ? ` · ${escapeHtml(party.phone)}` : ''}</small></span>
        </button>
        <span class="balance">${signedBalance(balance)}</span>
      </div>
      <div class="party-card-footer"><span>${entryCount} ${entryCount === 1 ? 'entry' : 'entries'}</span><div>
        <button class="text-link" type="button" data-action="edit-party" data-id="${escapeHtml(party.id)}">Edit</button>
        <button class="text-link party-delete" type="button" data-action="delete-party" data-id="${escapeHtml(party.id)}">Delete</button>
      </div></div>
    </article>`;
  }

  function totalBalances() {
    const values = state.parties.map((party) => partyBalance(party.id));
    return {
      receive: values.filter((balance) => balance > 0).reduce((sum, balance) => sum + balance, 0),
      pay: values.filter((balance) => balance < 0).reduce((sum, balance) => sum + Math.abs(balance), 0)
    };
  }

  function showEmpty(icon, title, copy, buttonLabel, action) {
    return `<div class="empty-state"><span class="empty-icon">${icon}</span><strong>${title}</strong><br />${copy}${buttonLabel ? `<p><button class="button button-primary button-small" type="button" data-action="${action}">${buttonLabel}</button></p>` : ''}</div>`;
  }

  function renderOverview() {
    const totals = totalBalances();
    const query = state.query.trim().toLocaleLowerCase();
    const people = [...state.parties]
      .filter((party) => `${party.name} ${party.phone || ''} ${party.type || ''}`.toLocaleLowerCase().includes(query))
      .sort((a, b) => Math.abs(partyBalance(b.id)) - Math.abs(partyBalance(a.id)));
    root.innerHTML = `<div class="page-heading" id="page-top"><div><p class="eyebrow">YOUR BUSINESS AT A GLANCE</p><h1>Good ${new Date().getHours() < 12 ? 'morning' : new Date().getHours() < 17 ? 'afternoon' : 'evening'}.</h1><p class="page-description">${dateFormat.format(new Date())} · Your people and balances, all together.</p></div></div>
      <div class="summary-grid">
        <article class="summary-card primary"><div class="summary-label">People owe you <span class="summary-icon">↑</span></div><div class="summary-value">${money(totals.receive)}</div><div class="summary-foot">Total balance to receive</div></article>
        <article class="summary-card"><div class="summary-label">You owe <span class="summary-icon out">↓</span></div><div class="summary-value">${money(totals.pay)}</div><div class="summary-foot">Total balance to pay</div></article>
      </div>
      <div class="dashboard-grid">
        <section class="panel" id="people-section">
          <div class="people-tools"><label class="search-box">⌕<input id="party-search" value="${escapeHtml(state.query)}" placeholder="Search people" aria-label="Search people" /></label></div>
          ${people.length ? `<div class="people-list">${people.map(partyCard).join('')}</div>` : showEmpty(state.parties.length ? '⌕' : '♧', state.parties.length ? 'No matches' : 'Your list is empty', state.parties.length ? 'Try another name or phone number.' : 'Add customers, suppliers, or anyone you keep a balance with.', '', '')}
        </section>
      </div>
      <button class="floating-add" type="button" data-action="add-party" aria-label="Add person" title="Add person"><span aria-hidden="true">+</span></button>`;
  }

  function renderPartyDetail(party) {
    const balance = partyBalance(party.id);
    const entries = partyEntries(party.id);
    root.innerHTML = `<div class="page-heading" id="page-top">
        <div><p class="eyebrow">PERSON DETAILS</p><h1>${escapeHtml(party.name)}</h1><p class="page-description">${escapeHtml(party.type || 'Customer')}${party.phone ? ` · ${escapeHtml(party.phone)}` : ''}</p></div>
        <button class="button button-outline" type="button" data-action="back-to-people">← Back to people</button>
      </div>
      <section class="detail-summary">
        ${avatar(party)}
        <div class="row-copy"><strong>Current balance</strong><small>${balance > 0 ? 'This person owes you' : balance < 0 ? 'You owe this person' : 'Settled'}</small></div>
        <span class="balance">${signedBalance(balance)}</span>
        <div class="detail-actions"><button class="button button-outline" type="button" data-action="edit-party" data-id="${escapeHtml(party.id)}">Edit person</button></div>
      </section>
      <section class="panel" id="person-entries">
        <div class="panel-heading"><div><h2>In / out entries</h2><p>${entries.length} ${entries.length === 1 ? 'entry' : 'entries'}</p></div><button class="button button-primary button-small" type="button" data-action="add-entry">＋ Add entry</button></div>
        <div class="party-ledger" aria-label="${escapeHtml(party.name)} entries">
          ${entries.length ? entries.map((entry) => {
            const isGiven = entry.direction === 'given';
            return `<div class="party-ledger-entry">
              <span class="entry-badge ${isGiven ? 'given' : 'received'}">${isGiven ? 'Out' : 'In'}</span>
              <span class="party-ledger-copy"><strong>${dateLabel(entry.date)}</strong>${entry.note ? `<small>${escapeHtml(entry.note)}</small>` : ''}</span>
              <span class="entry-amount ${isGiven ? 'negative' : 'positive'}">${isGiven ? '−' : '+'}${money(entry.amount)}</span>
              <button class="entry-edit" type="button" data-action="edit-entry" data-id="${escapeHtml(entry.id)}" aria-label="Edit entry" title="Edit entry">✎</button>
              <button class="entry-remove" type="button" data-action="delete-entry" data-id="${escapeHtml(entry.id)}" aria-label="Delete entry">×</button>
            </div>`;
          }).join('') : '<p class="party-ledger-empty">No entries for this person yet.</p>'}
        </div>
      </section>`;
  }

  function render() {
    const selectedParty = state.parties.find((party) => party.id === state.selectedPartyId);
    if (selectedParty) renderPartyDetail(selectedParty);
    else renderOverview();
  }

  function openPartyDialog(party = null) {
    const form = document.querySelector('#party-form');
    form.reset();
    form.elements.id.value = party?.id || '';
    form.elements.name.value = party?.name || '';
    form.elements.phone.value = party?.phone || '';
    form.elements.type.value = party?.type || 'Customer';
    form.elements.notes.value = party?.notes || '';
    document.querySelector('#party-title').textContent = party ? 'Edit person' : 'Add a person';
    partyDialog.showModal();
  }

  function openEntryDialog(entry = null) {
    if (!state.parties.length) {
      toast('Add a person before recording a ledger entry.');
      openPartyDialog();
      return;
    }
    const select = document.querySelector('#entry-party');
    select.innerHTML = state.parties.map((party) => `<option value="${escapeHtml(party.id)}">${escapeHtml(party.name)}</option>`).join('');
    const form = document.querySelector('#entry-form');
    form.reset();
    const partyId = entry?.partyId || state.selectedPartyId;
    select.value = state.parties.some((party) => party.id === partyId)
      ? partyId
      : state.parties[0].id;
    form.elements.entryId.value = entry?.id || '';
    form.elements.direction.value = entry?.direction || 'given';
    form.elements.amount.value = entry ? String(entry.amount) : '';
    form.elements.date.value = entry?.date || todayValue();
    form.elements.note.value = entry?.note || '';
    document.querySelector('#entry-title').textContent = entry ? 'Update entry' : 'Record money';
    document.querySelector('#entry-submit').textContent = entry ? 'Update entry' : 'Save entry';
    entryDialog.showModal();
  }

  function goToDashboard() {
    state.query = '';
    state.selectedPartyId = null;
    render();
    document.querySelector('#page-top').scrollIntoView({ behavior: 'smooth', block: 'start' });
  }

  function scrollToSection(selector) {
    document.querySelector(selector)?.scrollIntoView({ behavior: 'smooth', block: 'start' });
  }

  function download(blob, filename) {
    const url = URL.createObjectURL(blob);
    const anchor = document.createElement('a');
    anchor.href = url;
    anchor.download = filename;
    anchor.click();
    setTimeout(() => URL.revokeObjectURL(url), 1000);
  }

  function exportExcel() {
    try {
      const bytes = window.creditLogExcel.createWorkbook({ parties: state.parties, entries: state.entries });
      download(new Blob([bytes], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }), 'credit-log.xlsx');
      toast('Excel workbook downloaded as credit-log.xlsx.');
    } catch (error) {
      console.error('Excel export failed.', error);
      toast(`Excel export failed: ${error.message}`);
    }
  }

  function csvCell(value) {
    const text = String(value ?? '');
    return /[",\r\n]/.test(text) ? `"${text.replace(/"/g, '""')}"` : text;
  }

  function exportCsv() {
    const rows = [
      ['Entry ID', 'Party ID', 'Party Name', 'Date', 'Direction', 'Amount (INR)', 'Note'],
      ...state.entries.map((entry) => [
        entry.id, entry.partyId, state.parties.find((party) => party.id === entry.partyId)?.name || '',
        entry.date, entry.direction, entry.amount, entry.note || ''
      ])
    ];
    const csv = `\ufeff${rows.map((row) => row.map(csvCell).join(',')).join('\r\n')}`;
    download(new Blob([csv], { type: 'text/csv;charset=utf-8' }), 'credit-log-entries.csv');
    toast('CSV file exported. Excel can open this file.');
  }

  function parseCsv(text) {
    const rows = [];
    let row = [];
    let field = '';
    let quoted = false;
    for (let index = 0; index < text.length; index += 1) {
      const char = text[index];
      if (quoted) {
        if (char === '"' && text[index + 1] === '"') { field += '"'; index += 1; }
        else if (char === '"') quoted = false;
        else field += char;
      } else if (char === '"' && field === '') quoted = true;
      else if (char === ',') { row.push(field); field = ''; }
      else if (char === '\n' || char === '\r') {
        if (char === '\r' && text[index + 1] === '\n') index += 1;
        row.push(field); rows.push(row); row = []; field = '';
      } else field += char;
    }
    if (field || row.length) { row.push(field); rows.push(row); }
    return rows.filter((values) => values.some((value) => String(value).trim()));
  }

  function headerIndex(headers, ...names) {
    const normalized = headers.map((header) => String(header ?? '').trim().toLowerCase().replace(/[^a-z0-9]/g, ''));
    return normalized.findIndex((header) => names.some((name) => header === name.replace(/[^a-z0-9]/gi, '').toLowerCase()));
  }

  function cell(row, index) {
    return index < 0 ? '' : String(row[index] ?? '').trim();
  }

  function normalizeDate(value) {
    const raw = String(value ?? '').trim();
    if (/^\d{4}-\d{2}-\d{2}$/.test(raw)) return raw;
    if (/^\d+(\.\d+)?$/.test(raw)) {
      const serial = Number(raw);
      if (serial > 20000 && serial < 100000) {
        const date = new Date(Date.UTC(1899, 11, 30) + Math.floor(serial) * 86400000);
        return `${date.getUTCFullYear()}-${String(date.getUTCMonth() + 1).padStart(2, '0')}-${String(date.getUTCDate()).padStart(2, '0')}`;
      }
    }
    const parsed = new Date(raw);
    return Number.isNaN(parsed.getTime()) ? '' : `${parsed.getFullYear()}-${String(parsed.getMonth() + 1).padStart(2, '0')}-${String(parsed.getDate()).padStart(2, '0')}`;
  }

  function validateAndMerge(sheets, csvMode = false) {
    const partyRows = sheets.Parties || [];
    const entryRows = sheets.Entries || (csvMode ? sheets.CSV || [] : []);
    let importedParties = 0;
    let importedEntries = 0;
    let skipped = 0;
    const partyMap = new Map(state.parties.map((party) => [party.id, party.id]));
    const knownPartyIds = new Set(state.parties.map((party) => party.id));
    const knownEntryIds = new Set(state.entries.map((entry) => entry.id));
    const headers = partyRows[0] || [];
    const nameCol = headerIndex(headers, 'Name', 'Party Name', 'Person');
    const partyIdCol = headerIndex(headers, 'Party ID', 'ID');
    const phoneCol = headerIndex(headers, 'Phone', 'Mobile', 'Phone Number');
    const typeCol = headerIndex(headers, 'Type', 'Party Type');
    const notesCol = headerIndex(headers, 'Notes', 'Note');
    if (partyRows.length && nameCol < 0) throw new Error('The Parties sheet needs a Name column.');
    const entryHeaders = entryRows[0] || [];
    const idCol = headerIndex(entryHeaders, 'Entry ID', 'Transaction ID', 'ID');
    const entryPartyIdCol = headerIndex(entryHeaders, 'Party ID', 'Contact ID');
    const entryPartyNameCol = headerIndex(entryHeaders, 'Party Name', 'Person', 'Name', 'Party');
    const dateCol = headerIndex(entryHeaders, 'Date', 'Entry Date', 'Transaction Date');
    const directionCol = headerIndex(entryHeaders, 'Direction', 'Type');
    const amountCol = headerIndex(entryHeaders, 'Amount (INR)', 'Amount', 'Value');
    const noteCol = headerIndex(entryHeaders, 'Note', 'Notes', 'Description', 'Details');
    if (entryRows.length && entryPartyIdCol < 0 && entryPartyNameCol < 0) throw new Error('The Entries sheet needs a Party ID or Party Name column.');
    if (entryRows.length && (dateCol < 0 || directionCol < 0 || amountCol < 0)) throw new Error('The Entries sheet needs Date, Direction, and Amount columns.');

    for (const row of partyRows.slice(1)) {
      const name = cell(row, nameCol);
      if (!name) { skipped += 1; continue; }
      const sourceId = cell(row, partyIdCol);
      const existing = sourceId && state.parties.find((party) => party.id === sourceId);
      if (existing) { partyMap.set(sourceId, existing.id); continue; }
      const party = {
        id: sourceId && !knownPartyIds.has(sourceId) ? sourceId : uid(),
        name,
        phone: cell(row, phoneCol),
        type: ['Customer', 'Supplier', 'Other'].includes(cell(row, typeCol)) ? cell(row, typeCol) : 'Customer',
        notes: cell(row, notesCol),
        createdAt: new Date().toISOString()
      };
      state.parties.push(party);
      knownPartyIds.add(party.id);
      if (sourceId) partyMap.set(sourceId, party.id);
      importedParties += 1;
    }

    if (!entryRows.length) return { importedParties, importedEntries, skipped };
    for (const row of entryRows.slice(1)) {
      const sourceId = cell(row, idCol);
      if (sourceId && knownEntryIds.has(sourceId)) { skipped += 1; continue; }
      const sourcePartyId = cell(row, entryPartyIdCol);
      let partyId = partyMap.get(sourcePartyId) || (knownPartyIds.has(sourcePartyId) ? sourcePartyId : '');
      const partyName = cell(row, entryPartyNameCol);
      if (!partyId && partyName) {
        let party = state.parties.find((item) => item.name.toLocaleLowerCase() === partyName.toLocaleLowerCase());
        if (!party) {
          party = { id: uid(), name: partyName, phone: '', type: 'Customer', notes: '', createdAt: new Date().toISOString() };
          state.parties.push(party);
          knownPartyIds.add(party.id);
          importedParties += 1;
        }
        partyId = party.id;
        if (sourcePartyId) partyMap.set(sourcePartyId, partyId);
      }
      const directionValue = cell(row, directionCol).toLocaleLowerCase();
      const direction = ['given', 'gave', 'out', 'you gave', 'debit'].includes(directionValue) ? 'given'
        : ['received', 'got', 'in', 'you received', 'credit'].includes(directionValue) ? 'received' : '';
      const amount = Number(cell(row, amountCol).replace(/[,₹\s]/g, ''));
      const date = normalizeDate(cell(row, dateCol));
      if (!partyId || !direction || !Number.isFinite(amount) || amount <= 0 || !date) { skipped += 1; continue; }
      const id = sourceId && !knownEntryIds.has(sourceId) ? sourceId : uid();
      state.entries.push({
        id, partyId, direction, amount: Math.round(amount * 100) / 100, date,
        note: cell(row, noteCol), createdAt: new Date().toISOString()
      });
      knownEntryIds.add(id);
      importedEntries += 1;
    }
    return { importedParties, importedEntries, skipped };
  }

  async function importFile(file) {
    if (!file) return;
    try {
      let sheets;
      if (file.name.toLowerCase().endsWith('.csv')) {
        const rows = parseCsv(await file.text());
        if (!rows.length) throw new Error('The CSV file is empty.');
        sheets = { CSV: rows };
      } else {
        sheets = await window.creditLogExcel.readWorkbook(file);
      }
      if (!sheets.Parties && !sheets.Entries && !sheets.CSV) {
        throw new Error('Workbook must contain Parties and/or Entries sheets with Credit Log column headings.');
      }
      const result = validateAndMerge(sheets, Boolean(sheets.CSV));
      if (!result.importedParties && !result.importedEntries) {
        if (!save()) return;
        render();
        toast(result.skipped ? `No new records imported. ${result.skipped} rows were skipped.` : 'No new records found in that file.');
        return;
      }
      if (!save()) return;
      state.selectedPartyId = null;
      render();
      toast(`Imported ${result.importedParties} people and ${result.importedEntries} entries${result.skipped ? `; skipped ${result.skipped} rows` : ''}.`);
    } catch (error) {
      console.error('Excel import failed.', error);
      toast(`Import failed: ${error.message}`);
    } finally {
      document.querySelector('#import-file').value = '';
    }
  }

  function handleAction(action, id) {
    if (action === 'add-party') openPartyDialog();
    else if (action === 'add-entry') openEntryDialog();
    else if (action === 'open-party') {
      state.selectedPartyId = id;
      render();
      scrollToSection('#page-top');
    } else if (action === 'back-to-people') {
      state.selectedPartyId = null;
      render();
      scrollToSection('#people-section');
    } else if (action === 'edit-party') openPartyDialog(state.parties.find((party) => party.id === id));
    else if (action === 'edit-entry') {
      const entry = state.entries.find((item) => item.id === id);
      if (!entry) { toast('That entry could not be found.'); return; }
      openEntryDialog(entry);
    }
    else if (action === 'delete-party') {
      const party = state.parties.find((item) => item.id === id);
      if (!party || !confirm(`Delete ${party.name} and all ${partyEntries(id).length} of its ledger entries?`)) return;
      state.parties = state.parties.filter((item) => item.id !== id);
      state.entries = state.entries.filter((entry) => entry.partyId !== id);
      if (!save()) return;
      if (state.selectedPartyId === id) state.selectedPartyId = null;
      render();
      scrollToSection('#people-section');
      toast('Person and related entries deleted.');
    } else if (action === 'delete-entry') {
      if (!confirm('Delete this ledger entry?')) return;
      state.entries = state.entries.filter((entry) => entry.id !== id);
      if (!save()) return;
      render();
      toast('Ledger entry deleted.');
    } else if (action === 'data-menu') {
      updateExcelAutoSaveUi();
      dataDialog.showModal();
    } else if (action === 'excel-autosave') {
      dataDialog.close();
      void setupExcelAutoSave();
    } else if (action === 'disable-excel-autosave') {
      void disableExcelAutoSave();
    }
    else if (action === 'import') {
      dataDialog.close();
      document.querySelector('#import-file').click();
    } else if (action === 'export') {
      dataDialog.close();
      exportExcel();
    } else if (action === 'export-csv') {
      dataDialog.close();
      exportCsv();
    }
  }

  document.addEventListener('click', (event) => {
    const closeButton = event.target.closest('[data-close]');
    if (closeButton) { document.querySelector(`#${closeButton.dataset.close}`).close(); return; }
    const viewButton = event.target.closest('[data-view]');
    if (viewButton) {
      event.preventDefault();
      goToDashboard();
      return;
    }
    const actionButton = event.target.closest('[data-action]');
    if (actionButton) handleAction(actionButton.dataset.action, actionButton.dataset.id);
  });

  document.addEventListener('keydown', (event) => {
    if ((event.key === 'Enter' || event.key === ' ') && event.target.matches('[role="button"][data-action]')) {
      event.preventDefault();
      handleAction(event.target.dataset.action, event.target.dataset.id);
    }
  });

  document.querySelector('#party-form').addEventListener('submit', (event) => {
    event.preventDefault();
    const form = event.currentTarget;
    const data = new FormData(form);
    const id = String(data.get('id') || '');
    const existing = state.parties.find((party) => party.id === id);
    const party = {
      id: existing?.id || uid(),
      name: String(data.get('name')).trim(),
      phone: String(data.get('phone') || '').trim(),
      type: String(data.get('type') || 'Customer'),
      notes: String(data.get('notes') || '').trim(),
      createdAt: existing?.createdAt || new Date().toISOString()
    };
    if (!party.name) { toast('Enter a name for this person.'); return; }
    if (existing) state.parties = state.parties.map((item) => item.id === id ? party : item);
    else state.parties.push(party);
    if (!save()) return;
    partyDialog.close();
    state.selectedPartyId = existing ? id : null;
    render();
    if (!existing) scrollToSection('#people-section');
    toast(existing ? 'Person details updated.' : 'Person added to your book.');
  });

  document.querySelector('#entry-form').addEventListener('submit', (event) => {
    event.preventDefault();
    const data = new FormData(event.currentTarget);
    const entryId = String(data.get('entryId') || '');
    const existing = state.entries.find((entry) => entry.id === entryId);
    if (entryId && !existing) { toast('That entry no longer exists.'); return; }
    const amount = Number(data.get('amount'));
    if (!Number.isFinite(amount) || amount <= 0) { toast('Enter an amount greater than zero.'); return; }
    const date = String(data.get('date') || '');
    if (!date) { toast('Choose a date for this entry.'); return; }
    const partyId = String(data.get('partyId'));
    const entry = {
      id: existing?.id || uid(),
      partyId,
      direction: String(data.get('direction')),
      amount: Math.round(amount * 100) / 100,
      date,
      note: String(data.get('note') || '').trim(),
      createdAt: existing?.createdAt || new Date().toISOString()
    };
    if (existing) state.entries = state.entries.map((item) => item.id === entryId ? entry : item);
    else state.entries.push(entry);
    if (!save()) return;
    entryDialog.close();
    state.selectedPartyId = partyId;
    render();
    scrollToSection('#person-entries');
    toast(existing ? 'Ledger entry updated.' : 'Ledger entry saved.');
  });

  document.querySelector('#import-file').addEventListener('change', (event) => importFile(event.currentTarget.files[0]));
  document.querySelector('#view-root').addEventListener('input', (event) => {
    if (event.target.id === 'party-search') {
      const cursor = event.target.selectionStart;
      state.query = event.target.value;
      renderOverview();
      const input = document.querySelector('#party-search');
      input.focus();
      input.setSelectionRange(cursor, cursor);
    }
  });
  load();
  render();
  void restoreExcelAutoSave();

  if ('serviceWorker' in navigator && location.protocol !== 'file:') {
    window.addEventListener('load', () => {
      navigator.serviceWorker.register('./service-worker.js')
        .catch((error) => console.error('Service worker registration failed.', error));
    });
  }
})();
