// ============================================================================
//  app.js - Office.js PowerPoint Task Pane + Standalone Browser Controller
// ============================================================================
(function () {
  'use strict';

  const { THEMES, GAMES, generateDeck } = window.ClassroomGames;

  let isPowerPointHost = false;
  let state = {
    gameId: 'LOAITRU',
    themeId: 'vui_nhon',
    lang: 'vi',
    title: '',
    secretText: '',
    imageDataUrl: '',
    rows: []
  };

  const $ = (id) => document.getElementById(id);

  function showToast(msg, kind = '') {
    const el = $('toast');
    el.textContent = msg;
    el.className = 'toast ' + kind;
    clearTimeout(el._t);
    el._t = setTimeout(() => { el.className = 'toast hidden'; }, 3800);
  }

  function currentGame() {
    return GAMES.find((g) => g.id === state.gameId) || GAMES[0];
  }

  function loadSample(game) {
    state.title = game.sampleTitle || game.name;
    state.secretText = game.sampleSecret || '';
    state.rows = game.sampleRows.map((r) => r.slice());
  }

  function saveDraft() {
    try {
      const key = 'tcl_draft_' + state.gameId;
      localStorage.setItem(key, JSON.stringify({
        title: state.title,
        themeId: state.themeId,
        lang: state.lang,
        secretText: state.secretText,
        rows: state.rows
      }));
    } catch (_) {}
  }

  function loadDraftOrSample(game) {
    try {
      const raw = localStorage.getItem('tcl_draft_' + game.id);
      if (raw) {
        const d = JSON.parse(raw);
        if (Array.isArray(d.rows) && d.rows.length > 0) {
          state.title = d.title || game.sampleTitle;
          state.secretText = d.secretText || game.sampleSecret || '';
          state.rows = d.rows;
          return;
        }
      }
    } catch (_) {}
    loadSample(game);
  }

  function renderGames() {
    const grid = $('gameGrid');
    grid.innerHTML = '';
    GAMES.forEach((g) => {
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = 'game-card' + (g.id === state.gameId ? ' active' : '');
      btn.innerHTML = `<div class="g-head"><span>${g.icon}</span><span>${g.name}</span></div><div class="g-lvl">${g.level}</div>`;
      btn.onclick = () => {
        state.gameId = g.id;
        state.imageDataUrl = '';
        loadDraftOrSample(g);
        renderAll();
      };
      grid.appendChild(btn);
    });
    const g = currentGame();
    $('gameDesc').textContent = `${g.icon} ${g.name}: ${g.desc}`;
  }

  function renderThemes() {
    const wrap = $('themeGrid');
    wrap.innerHTML = '';
    Object.values(THEMES).forEach((t) => {
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = 'theme-chip' + (t.id === state.themeId ? ' active' : '');
      btn.innerHTML = `<span class="swatch" style="background:#${t.primary}"></span><span>${t.label}</span>`;
      btn.onclick = () => {
        state.themeId = t.id;
        saveDraft();
        renderThemes();
      };
      wrap.appendChild(btn);
    });
  }

  function renderExtraFields() {
    const g = currentGame();
    const sec = $('puzzleExtra');
    if (g.supportsImage) {
      sec.classList.remove('hidden');
      $('secretInput').value = state.secretText || '';
      const img = $('imgPreview');
      if (state.imageDataUrl) {
        img.src = state.imageDataUrl;
        img.classList.remove('hidden');
      } else {
        img.classList.add('hidden');
      }
    } else {
      sec.classList.add('hidden');
    }
  }

  function renderTable() {
    const g = currentGame();
    const thead = $('dataHead');
    const tbody = $('dataBody');

    thead.innerHTML = '<tr>' +
      g.columns.map((c) => `<th>${c}</th>`).join('') +
      '<th style="width:34px"></th></tr>';

    tbody.innerHTML = '';
    state.rows.forEach((row, ri) => {
      const tr = document.createElement('tr');
      g.columns.forEach((_, ci) => {
        const td = document.createElement('td');
        const inp = document.createElement('input');
        inp.type = 'text';
        inp.value = row[ci] || '';
        inp.oninput = (e) => {
          state.rows[ri][ci] = e.target.value;
          saveDraft();
        };
        td.appendChild(inp);
        tr.appendChild(td);
      });
      const tdDel = document.createElement('td');
      const delBtn = document.createElement('button');
      delBtn.type = 'button';
      delBtn.className = 'btn btn-danger';
      delBtn.textContent = '✕';
      delBtn.title = 'Xóa dòng';
      delBtn.onclick = () => {
        state.rows.splice(ri, 1);
        saveDraft();
        renderTable();
      };
      tdDel.appendChild(delBtn);
      tr.appendChild(tdDel);
      tbody.appendChild(tr);
    });
  }

  function renderAll() {
    renderGames();
    renderThemes();
    $('titleInput').value = state.title;
    $('langSelect').value = state.lang;
    renderExtraFields();
    renderTable();
  }

  function parsePastedText(txt) {
    const lines = txt.replace(/\r\n/g, '\n').replace(/\r/g, '\n').split('\n').filter((l) => l.trim() !== '');
    if (lines.length === 0) return [];
    const first = lines[0];
    const sep = first.includes('\t') ? '\t' : (first.includes(';') ? ';' : ',');
    const g = currentGame();
    return lines.map((line) => {
      const parts = line.split(sep).map((s) => s.trim().replace(/^"|"$/g, ''));
      while (parts.length < g.columns.length) parts.push('');
      return parts.slice(0, g.columns.length);
    });
  }

  function buildCurrentDeck() {
    return generateDeck({
      gameId: state.gameId,
      themeId: state.themeId,
      lang: state.lang,
      title: state.title,
      rows: state.rows,
      secretText: state.secretText,
      imageDataUrl: state.imageDataUrl
    });
  }

  async function insertIntoPowerPoint() {
    try {
      const deck = buildCurrentDeck();
      const b64 = deck.toBase64();
      showToast('Đang chèn slide vào PowerPoint...', '');
      await window.PowerPoint.run(async (context) => {
        context.presentation.insertSlidesFromBase64(b64);
        await context.sync();
      });
      showToast(`Đã chèn ${deck.slides.length} slide trò chơi thành công!`, 'ok');
    } catch (err) {
      console.error(err);
      showToast('Lỗi chèn slide: ' + (err.message || err), 'err');
    }
  }

  function downloadPptx() {
    try {
      const deck = buildCurrentDeck();
      const bytes = deck.toUint8Array();
      const blob = new Blob([bytes], {
        type: 'application/vnd.openxmlformats-officedocument.presentationml.presentation'
      });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      const safeName = (state.title || state.gameId).replace(/[\\/:*?"<>|]+/g, ' ').trim() || 'TroChoi';
      a.href = url;
      a.download = `${safeName}.pptx`;
      document.body.appendChild(a);
      a.click();
      a.remove();
      setTimeout(() => URL.revokeObjectURL(url), 1500);
      showToast(`Đã tải xuống ${safeName}.pptx (${deck.slides.length} slide)`, 'ok');
    } catch (err) {
      console.error(err);
      showToast('Lỗi tạo file: ' + (err.message || err), 'err');
    }
  }

  function wireEvents() {
    $('titleInput').oninput = (e) => { state.title = e.target.value; saveDraft(); };
    $('langSelect').onchange = (e) => { state.lang = e.target.value; saveDraft(); };
    $('secretInput').oninput = (e) => { state.secretText = e.target.value; saveDraft(); };

    $('imgInput').onchange = (e) => {
      const f = e.target.files && e.target.files[0];
      if (!f) return;
      const reader = new FileReader();
      reader.onload = () => {
        state.imageDataUrl = String(reader.result || '');
        renderExtraFields();
        showToast('Đã nạp ảnh bí ẩn!', 'ok');
      };
      reader.readAsDataURL(f);
    };

    $('btnAddRow').onclick = () => {
      const g = currentGame();
      state.rows.push(g.columns.map(() => ''));
      saveDraft();
      renderTable();
    };

    $('btnSample').onclick = () => {
      loadSample(currentGame());
      saveDraft();
      renderAll();
      showToast('Đã nạp dữ liệu mẫu', 'ok');
    };

    $('btnTogglePaste').onclick = () => {
      $('pasteBox').classList.toggle('hidden');
    };

    $('btnApplyPaste').onclick = () => {
      const parsed = parsePastedText($('pasteArea').value);
      if (parsed.length === 0) {
        showToast('Chưa có dữ liệu để nhập', 'err');
        return;
      }
      state.rows = parsed;
      saveDraft();
      renderTable();
      $('pasteArea').value = '';
      $('pasteBox').classList.add('hidden');
      showToast(`Đã nhập ${parsed.length} dòng từ bảng dán!`, 'ok');
    };

    $('btnInsert').onclick = insertIntoPowerPoint;
    $('btnDownload').onclick = downloadPptx;
  }

  function updateHostUI() {
    const badge = $('hostBadge');
    const btnIns = $('btnInsert');
    if (isPowerPointHost) {
      badge.textContent = 'PowerPoint 365';
      btnIns.classList.remove('hidden');
    } else {
      badge.textContent = 'Chế độ Web';
      btnIns.classList.add('hidden');
    }
  }

  function boot() {
    loadDraftOrSample(currentGame());
    wireEvents();
    renderAll();
    updateHostUI();
  }

  if (window.Office && typeof window.Office.onReady === 'function') {
    window.Office.onReady((info) => {
      isPowerPointHost = !!(info && info.host === window.Office.HostType.PowerPoint);
      boot();
    });
  } else {
    document.addEventListener('DOMContentLoaded', boot);
  }
})();
