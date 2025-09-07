"use strict";

function clamp(n, min, max) { return Math.max(min, Math.min(max, n)); }

// === Undo/Redo Infrastruktur ===
const undoBtn = document.getElementById('undoBtn');
const redoBtn = document.getElementById('redoBtn');
const historyStack = [];
const redoStack = [];

function updateUndoRedoButtons() {
  if (undoBtn) {
    undoBtn.disabled = historyStack.length === 0;
  }
  if (redoBtn) {
    redoBtn.disabled = redoStack.length === 0;
  }
}

function pushHistory(undo, redo) {
  historyStack.push({ undo, redo });
  // Neues Ereignis löscht Redo-Stack
  redoStack.length = 0;
  updateUndoRedoButtons();
}

function performUndo() {
  const entry = historyStack.pop();
  if (!entry) return;
  try { entry.undo(); } catch (_) {}
  redoStack.push(entry);
  updateUndoRedoButtons();
}

function performRedo() {
  const entry = redoStack.pop();
  if (!entry) return;
  try { entry.redo(); } catch (_) {}
  historyStack.push(entry);
  updateUndoRedoButtons();
}

undoBtn?.addEventListener('click', (e) => { e.preventDefault(); performUndo(); });
redoBtn?.addEventListener('click', (e) => { e.preventDefault(); performRedo(); });

// Tastatur-Shortcuts: Ctrl/Cmd+Z (Undo), Ctrl+Y / Shift+Cmd+Z / Ctrl+Shift+Z (Redo)
document.addEventListener('keydown', (e) => {
  const isMac = navigator.platform.toUpperCase().includes('MAC');
  const mod = isMac ? e.metaKey : e.ctrlKey;
  if (!mod) return;
  // Redo
  if (e.key.toLowerCase() === 'y' || (e.shiftKey && e.key.toLowerCase() === 'z')) {
    e.preventDefault();
    performRedo();
    return;
  }
  // Undo
  if (e.key.toLowerCase() === 'z') {
    e.preventDefault();
    performUndo();
  }
});
function setInvalid(el, invalid) {
  if (!el) return;
  el.classList.toggle('border-red-500', !!invalid);
  el.classList.toggle('bg-red-50', !!invalid);
  el.classList.toggle('text-red-700', !!invalid);
}
function formatPriceValue(val) {
  let s = String(val ?? '').trim();
  if (s === '') return (0).toLocaleString('de-DE', { minimumFractionDigits: 2, maximumFractionDigits: 2, useGrouping: false });
  // nur erlaubte Zeichen behalten
  s = s.replace(/[^0-9.,]/g, '');
  // Wenn Komma vorhanden: Punkte als Tausender entfernen
  if (s.includes(',')) s = s.replace(/\./g, '');
  // In JS-Parsingformat umwandeln
  const num = parseFloat(s.replace(',', '.'));
  const n = Number.isFinite(num) && num >= 0 ? num : 0;
  return n.toLocaleString('de-DE', { minimumFractionDigits: 2, maximumFractionDigits: 2, useGrouping: false });
}

function recalcRow(tr) {
  const anzahlInp = tr.querySelector('.anzahl');
  const preisInp  = tr.querySelector('.preis');
  const addInp    = tr.querySelector('.addqty');
  const gEuroEl   = tr.querySelector('.gesamtEuro');
  const applyBtn  = tr.querySelector('.btn-apply-addqty');

  const anzahl = parseInt((anzahlInp?.value ?? '0'), 10) || 0;
  let preis    = parseFloat((preisInp?.value ?? '0').toString().replace(/\./g, '').replace(',', '.')) || 0;
  let addqty   = parseInt((addInp?.value ?? '0'), 10) || 0;

  const clampedAdd = clamp(addqty, 0, Number.MAX_SAFE_INTEGER);

  // Button-Sichtbarkeit steuern (nur zeigen, wenn Abzug > 0)
  if (applyBtn) {
    applyBtn.classList.toggle('hidden', !(addqty > 0));
  }

  const future = clamp(anzahl + clampedAdd, 0, Number.MAX_SAFE_INTEGER);
  const sum  = future * Math.max(0, preis);

  if (gEuroEl) gEuroEl.textContent = new Intl.NumberFormat('de-DE', { style: 'currency', currency: 'EUR' }).format(sum);
}

function recalcTotals() {
  const rows = document.querySelectorAll('#itemsBody tr');
  let totalE = 0;
  rows.forEach(tr => {
    const anzahlInp = tr.querySelector('.anzahl');
    const preisInp  = tr.querySelector('.preis');
    const addInp    = tr.querySelector('.addqty');

    const anzahl = parseInt((anzahlInp?.value ?? '0'), 10) || 0;
    const preis  = parseFloat((preisInp?.value ?? '0').toString().replace(/\./g, '').replace(',', '.')) || 0;
    const addqty = parseInt((addInp?.value ?? '0'), 10) || 0;

    const clampedAdd = clamp(addqty, 0, Number.MAX_SAFE_INTEGER);
    const future = clamp(anzahl + clampedAdd, 0, Number.MAX_SAFE_INTEGER);
    const sum  = future * Math.max(0, preis);

    totalE += sum;
  });

  document.getElementById('totalEuro').textContent = new Intl.NumberFormat('de-DE', { style: 'currency', currency: 'EUR' }).format(totalE);
}

function recalcAll() {
  const rows = document.querySelectorAll('#itemsBody tr');
  rows.forEach(recalcRow);
  recalcTotals();
}

// Event Delegation für Eingabefelder (auch für dynamisch hinzugefügte Zeilen)
const itemsBody = document.getElementById('itemsBody');
// Excel-ähnliches Select-All bei Fokus in Eingabefelder (global, nicht in recalcTotals)
if (itemsBody) {
  itemsBody.addEventListener('focusin', (e) => {
    const el = e.target;
    if (!(el instanceof HTMLInputElement)) return;
    if (!el.matches('input[type="text"], input[type="number"]')) return;
    try { el.select(); } catch (_) {}
    const preventMouseUp = (ev) => { ev.preventDefault(); };
    el.addEventListener('mouseup', preventMouseUp, { once: true });
  });
  
  // --- Drag & Drop Sortierung ---
  function getOrderArray() {
    return Array.from(itemsBody.querySelectorAll('tr[data-row-id]')).map(tr => parseInt(tr.dataset.rowId, 10));
  }
  function applyOrder(order) {
    const map = new Map();
    Array.from(itemsBody.querySelectorAll('tr[data-row-id]')).forEach(tr => map.set(parseInt(tr.dataset.rowId, 10), tr));
    order.forEach(id => {
      const tr = map.get(id);
      if (tr) itemsBody.appendChild(tr);
    });
    recalcAll();
  }
  function getDragAfterElement(container, y) {
    const draggables = [...container.querySelectorAll('tr[data-row-id]:not(.dragging)')];
    return draggables.reduce((closest, child) => {
      const box = child.getBoundingClientRect();
      const offset = y - (box.top + box.height / 2);
      if (offset < 0 && offset > closest.offset) {
        return { offset, element: child };
      } else {
        return closest;
      }
    }, { offset: Number.NEGATIVE_INFINITY, element: null }).element;
  }
  let dragStartOrder = [];
  let dragFromHandle = false;
  let dragGhost = null;
  let draggingId = null;
  let dropBeforeId = null; // ID der Zeile, vor der gedroppt wird (null = ans Ende)
  let dropLine = null;
  const container = itemsBody.closest('.overflow-x-auto') || itemsBody.parentElement || document.body;
  if (container && getComputedStyle(container).position === 'static') {
    try { container.style.position = 'relative'; } catch(_) {}
  }
  itemsBody.addEventListener('mousedown', (e) => {
    dragFromHandle = !!e.target.closest('td.handle');
  });
  itemsBody.addEventListener('dragstart', (e) => {
    // Erlaubt: Start über Handle ODER überall, solange nicht direkt auf einem Eingabeelement gestartet wurde
    const onFormEl = !!e.target.closest('input, textarea, select, button');
    if (onFormEl && !dragFromHandle) { e.preventDefault(); return; }
    const tr = e.target.closest('tr[data-row-id]');
    if (!tr) return;
    draggingId = parseInt(tr.dataset.rowId, 10);
    dragStartOrder = getOrderArray();
    tr.classList.add('dragging', 'opacity-50');
    e.dataTransfer.effectAllowed = 'move';
    try { e.dataTransfer.setData('text/plain', tr.dataset.rowId); } catch(_) {}
    // Während Drag Textauswahl global verhindern
    document.documentElement.classList.add('dnd-active');
    // Eigene Drag-Vorschau (Ghost) erstellen
    try {
      if (dragGhost) { dragGhost.remove(); dragGhost = null; }
      const rect = tr.getBoundingClientRect();
      const table = document.createElement('table');
      table.style.borderCollapse = 'separate';
      table.style.background = '#fff';
      table.style.borderRadius = '10px';
      table.style.boxShadow = '0 12px 24px rgba(0,0,0,0.12), 0 2px 6px rgba(0,0,0,0.06)';
      // Kein Scale, damit nichts optisch "einspringt"
      table.style.pointerEvents = 'none';
      table.style.width = rect.width + 'px';
      const tbody = document.createElement('tbody');
      const ghostRow = document.createElement('tr');
      const origTds = Array.from(tr.children);
      origTds.forEach((td) => {
        const gtd = td.cloneNode(true);
        const w = td.getBoundingClientRect().width;
        gtd.style.width = w + 'px';
        gtd.style.boxSizing = 'border-box';
        gtd.style.background = '#ffffff';
        gtd.style.opacity = '0.96';
        // Handle im Ghost nach vorn holen
        if (gtd.classList.contains('handle')) {
          gtd.style.position = 'relative';
          gtd.style.zIndex = '50';
        }
        ghostRow.appendChild(gtd);
      });
      tbody.appendChild(ghostRow);
      table.appendChild(tbody);
      const wrap = document.createElement('div');
      wrap.style.position = 'fixed';
      wrap.style.top = '-1000px';
      wrap.style.left = '-1000px';
      wrap.className = 'drag-ghost';
      wrap.appendChild(table);
      document.body.appendChild(wrap);
      dragGhost = wrap;
      const offsetX = Math.max(0, (e.clientX - rect.left));
      const offsetY = Math.max(0, (e.clientY - rect.top));
      if (e.dataTransfer && e.dataTransfer.setDragImage) {
        e.dataTransfer.setDragImage(wrap, offsetX, offsetY);
      }
    } catch (_) {}
  });
  itemsBody.addEventListener('dragover', (e) => {
    if (!itemsBody.querySelector('.dragging')) return;
    e.preventDefault();
    if (e.dataTransfer) e.dataTransfer.dropEffect = 'move';
    const after = getDragAfterElement(itemsBody, e.clientY);
    // Drop-Marker als Overlay-Linie im Container
    if (!dropLine) {
      dropLine = document.createElement('div');
      dropLine.id = 'dropLine';
      dropLine.style.position = 'absolute';
      dropLine.style.left = '0';
      dropLine.style.right = 'auto';
      dropLine.style.height = '2px';
      dropLine.style.background = 'rgba(0,0,0,0.14)';
      dropLine.style.pointerEvents = 'none';
      container.appendChild(dropLine);
    }
    dropBeforeId = null;
    const cRect = container.getBoundingClientRect();
    const tableEl = container.querySelector('table');
    const tRect = tableEl ? tableEl.getBoundingClientRect() : cRect;
    // Linie horizontal exakt zur Tabelle ausrichten
    const left = (tRect.left - cRect.left) + container.scrollLeft;
    const width = tRect.width;
    dropLine.style.left = left + 'px';
    dropLine.style.width = width + 'px';
    if (after == null) {
      const last = itemsBody.querySelector('tr[data-row-id]:last-child');
      if (last) {
        const r = last.getBoundingClientRect();
        const top = (r.bottom - cRect.top) + container.scrollTop - 1;
        dropLine.style.top = top + 'px';
      }
    } else {
      dropBeforeId = parseInt(after.dataset.rowId, 10);
      const r = after.getBoundingClientRect();
      const top = (r.top - cRect.top) + container.scrollTop - 1;
      dropLine.style.top = top + 'px';
    }
  });
  function finalizeDrag() {
    const dragging = itemsBody.querySelector('.dragging');
    if (dragging) dragging.classList.remove('dragging', 'opacity-50');
    // Drop-Marker entfernen
    if (dropLine) { try { dropLine.remove(); } catch(_) {} dropLine = null; }
    // Ghost entfernen
    if (dragGhost) { try { dragGhost.remove(); } catch(_) {} dragGhost = null; }
    document.documentElement.classList.remove('dnd-active');
    // Zielreihenfolge berechnen (nicht während dragover verschoben)
    if (draggingId == null) return;
    const current = dragStartOrder.slice();
    const fromIdx = current.indexOf(draggingId);
    if (fromIdx === -1) return;
    current.splice(fromIdx, 1);
    let toIdx;
    if (dropBeforeId == null) {
      toIdx = current.length; // ans Ende
    } else {
      toIdx = current.indexOf(dropBeforeId);
      if (toIdx === -1) toIdx = current.length;
    }
    const newOrder = current.slice(0, toIdx).concat([draggingId], current.slice(toIdx));
    const same = dragStartOrder.length === newOrder.length && dragStartOrder.every((v,i)=>v===newOrder[i]);
    if (same) return;
    // Speichern auf dem Server
    const prev = dragStartOrder.slice();
    const next = newOrder.slice();
    const save = async () => {
      try {
        const resp = await fetch('', {
          method: 'POST',
          headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
          body: new URLSearchParams({ action: 'reorder_items', order: JSON.stringify(next) })
        });
        const data = await resp.json();
        if (!data || !data.ok) throw new Error('Server-Fehler');
        // Undo/Redo erfassen
        pushHistory(
          () => { applyOrder(prev); },
          () => { applyOrder(next); }
        );
        // DOM jetzt an neue Reihenfolge anpassen
        applyOrder(next);
      } catch (err) {
        // Rückgängig machen, wenn fehlgeschlagen
        applyOrder(prev);
        alert('Sortierung konnte nicht gespeichert werden.');
      }
    };
    save();
    // Reset
    draggingId = null;
    dropBeforeId = null;
  }
  itemsBody.addEventListener('drop', (e) => { e.preventDefault(); finalizeDrag(); dragFromHandle = false; });
  itemsBody.addEventListener('dragend', () => { finalizeDrag(); dragFromHandle = false; });

  // Browser-Default in Inputs unterdrücken (Caret/Drop-Markierung), capturing = true
  const suppress = (e) => {
    const t = e.target;
    if (t && (t.matches('input, textarea, select') || t.closest('input, textarea, select'))) {
      e.preventDefault();
      e.stopPropagation();
    }
  };
  itemsBody.addEventListener('dragover', suppress, true);
  itemsBody.addEventListener('dragenter', suppress, true);
  itemsBody.addEventListener('drop', suppress, true);
}
function markUnsaved() {
  const unsaved = document.getElementById('unsavedNotice');
  const tip = document.getElementById('tipMsg');
  if (unsaved) unsaved.classList.remove('hidden');
  if (tip) tip.classList.add('hidden');
}
function clearUnsaved() {
  const unsaved = document.getElementById('unsavedNotice');
  const tip = document.getElementById('tipMsg');
  if (unsaved) unsaved.classList.add('hidden');
  if (tip) tip.classList.remove('hidden');
}
function onEditEvent(e) {
  const inp = e.target;
  if (!inp) return;
  if (inp.matches('.anzahl')) {
    const invalid = /[^0-9]/.test(String(inp.value));
    setInvalid(inp, invalid);
    const tr = inp.closest('tr');
    if (tr) { recalcRow(tr); recalcTotals(); }
    markUnsaved();
  } else if (inp.matches('.preis')) {
    const tr = inp.closest('tr');
    if (tr) { recalcRow(tr); recalcTotals(); }
    markUnsaved();
  } else if (inp.matches('.addqty')) {
    const tr = inp.closest('tr');
    if (tr) { recalcRow(tr); recalcTotals(); }
    // kein markUnsaved(), Hinzufügen wird nicht gespeichert
  } else if (inp.closest('#itemsBody')) {
    // z.B. Artikel-Textfeld -> nur Unsaved markieren
    markUnsaved();
  }
}
if (itemsBody) {
  itemsBody.addEventListener('input', onEditEvent);
  itemsBody.addEventListener('change', onEditEvent);
  // Vorherigen Wert merken (für Undo) bei Fokus
  itemsBody.addEventListener('focusin', (e) => {
    const inp = e.target;
    if (!(inp instanceof HTMLInputElement)) return;
    if (!inp.matches('input[type="text"], input[type="number"]')) return;
    inp.dataset.prevValue = inp.value;
  });
  // Beim Verlassen/Ändern History-Eintrag erzeugen (wenn sich der Wert geändert hat)
  const commitIfChanged = (inp) => {
    if (!(inp instanceof HTMLInputElement)) return;
    if (!('prevValue' in inp.dataset)) return;
    const prev = inp.dataset.prevValue ?? '';
    const next = inp.value;
    if (prev === next) return;
    const tr = inp.closest('tr');
    const doRecalc = () => { if (tr) { recalcRow(tr); recalcTotals(); } };
    const setVal = (val) => { inp.value = val; doRecalc(); };
    pushHistory(
      () => { setVal(prev); if (inp.classList.contains('preis') || inp.classList.contains('anzahl') || inp.name?.startsWith('artikel[')) { markUnsaved(); } },
      () => { setVal(next); if (inp.classList.contains('preis') || inp.classList.contains('anzahl') || inp.name?.startsWith('artikel[')) { markUnsaved(); } }
    );
  };
  itemsBody.addEventListener('focusout', (e) => commitIfChanged(e.target));
  itemsBody.addEventListener('change',   (e) => commitIfChanged(e.target));
  itemsBody.addEventListener('focusout', (e) => {
    const inp = e.target;
    if (!inp) return;
    const tr = inp.closest('tr');
    if (inp.matches('.preis')) {
      inp.value = formatPriceValue(inp.value);
      if (tr) { recalcRow(tr); recalcTotals(); }
      markUnsaved();
    } else if (inp.matches('.anzahl')) {
      const digits = String(inp.value).replace(/\D+/g, '');
      inp.value = digits === '' ? '0' : String(parseInt(digits, 10));
      setInvalid(inp, false);
      if (tr) { recalcRow(tr); recalcTotals(); }
      markUnsaved();
    } else if (inp.matches('.addqty')) {
      // Nur beim Verlassen normalisieren und klammern (>= 0)
      const digits = String(inp.value).replace(/\D+/g, '');
      const raw = digits === '' ? '0' : String(parseInt(digits, 10));
      const clamped = Math.max(0, parseInt(raw, 10) || 0);
      inp.value = String(clamped);
      if (tr) { recalcRow(tr); recalcTotals(); }
    }
  });

  // Hinzufügen-Button: Anzahl erhöhen, addqty auf 0 setzen
  itemsBody.addEventListener('click', (e) => {
    const btnApply = e.target.closest('.btn-apply-addqty');
    if (!btnApply) return;
    const tr = btnApply.closest('tr');
    if (!tr) return;
    const anzahlInp = tr.querySelector('.anzahl');
    const addInp    = tr.querySelector('.addqty');
    let anzahl = parseInt((anzahlInp?.value ?? '0'), 10) || 0;
    let addqty = parseInt((addInp?.value ?? '0'), 10) || 0;
    const clampedAdd = clamp(addqty, 0, Number.MAX_SAFE_INTEGER);
    const prevAnzahl = anzahl;
    const prevAdd    = addqty;
    const nextAnzahl = clamp(anzahl + clampedAdd, 0, Number.MAX_SAFE_INTEGER);
    const nextAdd    = 0;
    const applyVals = (a, z) => {
      if (anzahlInp) anzahlInp.value = String(a);
      if (addInp)    addInp.value    = String(z);
      recalcRow(tr);
      recalcTotals();
    };
    // Anwenden
    applyVals(nextAnzahl, nextAdd);
    markUnsaved();
    // Undo/Redo erfassen
    pushHistory(
      () => { applyVals(prevAnzahl, prevAdd); markUnsaved(); },
      () => { applyVals(nextAnzahl, nextAdd); markUnsaved(); }
    );
  });

  // Löschen per Fetch mit sofortigem Entfernen der Zeile
  itemsBody.addEventListener('click', async (e) => {
    const btn = e.target.closest('.btn-delete');
    if (!btn) return;
    const tr = btn.closest('tr');
    const id = btn.dataset.id;
    if (!tr || !id) return;
    // Löschen ohne Bestätigungsdialog
    try {
      const resp = await fetch('', {
        method: 'POST',
        headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
        body: new URLSearchParams({ action: 'delete_item', id })
      });
      const data = await resp.json();
      if (data && data.ok) {
        // Für Undo: vorheriges HTML und Einfügeposition merken
        const parent = tr.parentElement;
        const nextSibling = tr.nextElementSibling;
        const rowHTML = tr.outerHTML;
        tr.remove();
        recalcTotals();
        pushHistory(
          () => {
            if (nextSibling && parent) {
              nextSibling.insertAdjacentHTML('beforebegin', rowHTML);
            } else if (parent) {
              parent.insertAdjacentHTML('beforeend', rowHTML);
            }
            recalcAll();
          },
          () => {
            // redo = wieder entfernen (ohne Server-Call)
            const r = parent?.querySelector(`tr[data-row-id="${CSS.escape(id)}"]`);
            r?.remove();
            recalcTotals();
          }
        );
      } else {
        alert('Löschen fehlgeschlagen.');
      }
    } catch (err) {
      alert('Netzwerkfehler beim Löschen.');
    }
  });
}

// Neues Produkt anlegen per Fetch und sofortige Anzeige
function makeRowHTML(id, artikel, anzahl, preis, addqty) {
  const esc = (s) => String(s).replaceAll('"', '&quot;');
  const priceStr = formatPriceValue(preis);
  return `
    <tr class="hover:bg-gray-50" data-row-id="${id}" draggable="true">
      <td class="handle px-2 py-3 text-center text-gray-400 cursor-grab select-none" title="Ziehen zum Sortieren">⋮⋮</td>
      <td class="px-4 py-3 text-sm">
        <input name="artikel[${id}]" type="text" value="${esc(artikel)}" class="w-full px-2 py-1 border rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500 focus:border-blue-500">
      </td>
      <td class="px-4 py-3 text-sm text-left">
        <input name="anzahl[${id}]" class="anzahl w-20 text-left px-2 py-1 border rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500 focus:border-blue-500" type="text" inputmode="numeric" pattern="[0-9]*" value="${anzahl}">
      </td>
      <td class="px-4 py-3 text-sm text-right">
        <div class="flex justify-end">
          <div class="relative w-28">
            <input name="preis[${id}]" class="preis w-full text-right pr-7 px-2 py-1 border rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500 focus:border-blue-500" type="text" value="${priceStr}">
            <span class="absolute right-2 top-1/2 -translate-y-1/2 text-gray-500 pointer-events-none">€</span>
          </div>
        </div>
      </td>
      <td class="px-4 py-3 text-sm text-right">
        <span class="gesamtEuro">0,00 €</span>
      </td>
      <td class="pl-4 pr-0 py-3 text-sm text-left">
        <div class="flex items-center justify-end gap-2 whitespace-nowrap">
          <input class="addqty w-20 text-left px-2 py-1 border rounded-md focus:outline-none focus:ring-2 focus:ring-blue-500 focus:border-blue-500" type="number" min="0" step="1" value="${addqty}">
          <button type="button" class="btn-apply-addqty hidden px-3 py-1 text-xs border rounded-full text-gray-700 border-gray-300 hover:bg-gray-50" title="Hinzufügen">Hinzufügen</button>
        </div>
      </td>
      <td class="pl-0 pr-4 py-3 text-sm text-right">
        <button type="button" class="btn-delete text-red-600 hover:text-red-700 hover:bg-red-50 px-3 py-1 rounded-full" data-id="${id}">Löschen</button>
      </td>
    </tr>`;
}

document.getElementById('addItem')?.addEventListener('click', async () => {
  const defaults = { artikel: 'Neues Produkt', anzahl: '0', preis: '0' };
  try {
    const resp = await fetch('', {
      method: 'POST',
      headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
      body: new URLSearchParams({ action: 'add_item', ...defaults })
    });
    const data = await resp.json();
    if (data && data.ok && data.id) {
      const id = data.id;
      const html = makeRowHTML(id, defaults.artikel, parseInt(defaults.anzahl, 10), parseFloat(defaults.preis), 0);
      itemsBody.insertAdjacentHTML('beforeend', html);
      recalcAll();
      const newly = itemsBody.querySelector(`tr[data-row-id="${id}"] input[name="artikel[${id}]"]`);
      if (newly) { newly.focus(); newly.select(); }
      // Undo/Redo erfassen: Undo = Zeile entfernen, Redo = Zeile wieder anfügen
      pushHistory(
        () => { itemsBody.querySelector(`tr[data-row-id="${id}"]`)?.remove(); recalcTotals(); },
        () => { itemsBody.insertAdjacentHTML('beforeend', html); recalcAll(); }
      );
    } else {
      alert('Anlegen fehlgeschlagen.');
    }
  } catch (err) {
    alert('Netzwerkfehler beim Anlegen.');
  }
});

// Hinweis ausblenden, wenn gespeichert wird
document.querySelector('form')?.addEventListener('submit', () => {
  clearUnsaved();
});

// Initial berechnen nach Page-Load
window.addEventListener('DOMContentLoaded', () => {
  recalcAll();
  updateUndoRedoButtons();
});
