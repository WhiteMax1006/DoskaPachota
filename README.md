<!DOCTYPE html>
<html lang="ru">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0, viewport-fit=cover">
<title>Доска почёта склада — Рейтинг персонала</title>
<script src="https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js"></script>
<style>
  :root {
    --bg: linear-gradient(135deg, #DCEBFF 0%, #EDE7FF 38%, #E0FAEF 72%, #FFF3E0 100%);
    --card: rgba(255, 255, 255, 0.92);
    --label: #1C1C1E;
    --secondary: #48484A;
    --muted: #8E8E93;
    --sep: rgba(88, 86, 214, 0.14);
    --blue: #007AFF;
    --indigo: #5856D6;
    --green: #34C759;
    --gold: #FFB800;
    --orange: #FF9500;
    --red: #FF3B30;
    --radius-lg: 22px;
    --radius-md: 16px;
    --radius-sm: 12px;
    --shadow: 0 10px 30px rgba(15, 23, 42, 0.06), 0 1px 3px rgba(88, 86, 214, 0.08);
  }

  * { box-sizing: border-box; margin: 0; padding: 0; -webkit-tap-highlight-color: transparent; }

  body {
    font-family: -apple-system, BlinkMacSystemFont, "SF Pro Display", "Segoe UI", Roboto, Helvetica, Arial, sans-serif;
    background: var(--bg);
    background-attachment: fixed;
    min-height: 100vh;
    color: var(--label);
    line-height: 1.42;
    padding-bottom: 64px;
  }

  .navbar {
    position: sticky;
    top: 0;
    z-index: 100;
    background: rgba(255, 255, 255, 0.78);
    backdrop-filter: saturate(180%) blur(22px);
    -webkit-backdrop-filter: saturate(180%) blur(22px);
    border-bottom: 1px solid var(--sep);
    padding: 12px 20px;
  }
  .nav-inner {
    max-width: 1260px;
    margin: 0 auto;
    display: flex;
    flex-wrap: wrap;
    align-items: center;
    justify-content: space-between;
    gap: 12px;
  }
  .brand {
    display: flex;
    align-items: center;
    gap: 10px;
  }
  .brand-icon {
    width: 38px;
    height: 38px;
    border-radius: 12px;
    background: linear-gradient(135deg, #007AFF, #5856D6);
    color: #fff;
    display: flex;
    align-items: center;
    justify-content: center;
    font-size: 20px;
    box-shadow: 0 4px 12px rgba(88, 86, 214, 0.3);
  }
  .brand h1 { font-size: 18px; font-weight: 800; letter-spacing: -0.02em; }
  .brand-sub { font-size: 11.5px; color: var(--secondary); font-weight: 600; }

  .period-tabs {
    display: flex;
    flex-wrap: wrap;
    gap: 4px;
    background: rgba(88, 86, 214, 0.09);
    padding: 4px;
    border-radius: 999px;
  }
  .p-tab {
    border: none;
    background: transparent;
    padding: 7px 14px;
    border-radius: 999px;
    font-size: 13px;
    font-weight: 700;
    color: var(--secondary);
    cursor: pointer;
    transition: all 0.2s cubic-bezier(0.34, 1.56, 0.64, 1);
    white-space: nowrap;
  }
  .p-tab:hover:not(.active) { color: var(--label); transform: translateY(-1px); }
  .p-tab.active {
    background: linear-gradient(135deg, #007AFF, #5856D6);
    color: #fff;
    box-shadow: 0 4px 12px rgba(88, 86, 214, 0.3);
  }

  .btn {
    display: inline-flex;
    align-items: center;
    justify-content: center;
    gap: 6px;
    padding: 8px 15px;
    border-radius: 999px;
    border: none;
    font-family: inherit;
    font-size: 13px;
    font-weight: 700;
    cursor: pointer;
    transition: transform 0.18s cubic-bezier(0.34, 1.56, 0.64, 1), box-shadow 0.18s ease, opacity 0.15s ease;
  }
  .btn:hover { transform: translateY(-1.5px); opacity: 0.94; }
  .btn:active { transform: scale(0.95); }
  .btn-primary { background: linear-gradient(135deg, #007AFF, #5856D6); color: #fff; box-shadow: 0 4px 14px rgba(88, 86, 214, 0.3); }
  .btn-secondary { background: rgba(88, 86, 214, 0.1); color: var(--label); }
  .btn-danger { background: rgba(255, 59, 48, 0.12); color: var(--red); }
  .btn-danger:hover { background: var(--red); color: #fff; }
  .btn-sm { padding: 6px 12px; font-size: 12px; }

  .container {
    max-width: 1260px;
    margin: 0 auto;
    padding: 20px 18px;
  }

  .sub-toolbar {
    display: flex;
    flex-wrap: wrap;
    align-items: center;
    justify-content: space-between;
    gap: 10px;
    margin-bottom: 18px;
  }
  .chip-row { display: flex; flex-wrap: wrap; gap: 6px; align-items: center; }
  .chip {
    padding: 6px 12px;
    border-radius: 999px;
    background: rgba(255, 255, 255, 0.88);
    border: 1px solid var(--sep);
    font-size: 12px;
    font-weight: 700;
    color: var(--label);
    cursor: pointer;
    transition: all 0.16s ease;
  }
  .chip.active {
    background: #1C1C1E;
    color: #fff;
    border-color: #1C1C1E;
  }

  .kpi-strip {
    display: grid;
    grid-template-columns: repeat(auto-fit, minmax(175px, 1fr));
    gap: 12px;
    margin-bottom: 20px;
  }
  .kpi-card {
    background: var(--card);
    border: 1px solid rgba(255, 255, 255, 0.9);
    border-radius: var(--radius-md);
    padding: 14px 16px;
    box-shadow: var(--shadow);
  }
  .kpi-lbl { font-size: 11px; font-weight: 700; color: var(--secondary); text-transform: uppercase; letter-spacing: 0.03em; }
  .kpi-val { font-size: 26px; font-weight: 800; margin-top: 3px; font-variant-numeric: tabular-nums; }

  .boards-grid {
    display: grid;
    grid-template-columns: 1fr 1fr;
    gap: 18px;
    margin-bottom: 22px;
  }
  @media (max-width: 920px) {
    .boards-grid { grid-template-columns: 1fr; }
  }

  .board {
    background: var(--card);
    border-radius: var(--radius-lg);
    padding: 18px;
    box-shadow: var(--shadow);
    border: 1.5px solid rgba(255, 255, 255, 0.92);
    backdrop-filter: blur(18px);
    -webkit-backdrop-filter: blur(18px);
    animation: fadeUp 0.32s ease;
  }
  .board.honor {
    background: linear-gradient(155deg, rgba(255, 251, 235, 0.95) 0%, rgba(236, 253, 245, 0.94) 55%, rgba(255, 255, 255, 0.96) 100%);
    border-top: 4px solid #34C759;
  }
  .board.attention {
    background: linear-gradient(155deg, rgba(254, 242, 242, 0.95) 0%, rgba(255, 247, 237, 0.94) 55%, rgba(255, 255, 255, 0.96) 100%);
    border-top: 4px solid #FF3B30;
  }
  .board-hdr {
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 8px;
    margin-bottom: 14px;
  }
  .board-title { font-size: 18px; font-weight: 800; letter-spacing: -0.02em; display: flex; align-items: center; gap: 8px; }
  .board-badge {
    font-size: 11px;
    font-weight: 800;
    padding: 4px 10px;
    border-radius: 999px;
    color: #fff;
  }
  .honor .board-badge { background: linear-gradient(135deg, #34C759, #059669); }
  .attention .board-badge { background: linear-gradient(135deg, #FF9500, #FF3B30); }

  .person-list { display: flex; flex-direction: column; gap: 10px; }
  .person-card {
    display: flex;
    align-items: center;
    gap: 14px;
    padding: 12px 14px;
    border-radius: 18px;
    background: rgba(255, 255, 255, 0.94);
    border: 1px solid rgba(0, 0, 0, 0.05);
    box-shadow: 0 4px 14px rgba(15, 23, 42, 0.04);
    transition: transform 0.24s cubic-bezier(0.34, 1.56, 0.64, 1), box-shadow 0.22s ease;
    animation: fadeUp 0.34s cubic-bezier(0.22, 1, 0.36, 1) both;
  }
  .person-card:hover {
    transform: translateY(-3px) scale(1.015);
    box-shadow: 0 12px 24px rgba(88, 86, 214, 0.14);
  }
  .person-card.gold { border: 2px solid #FFD700; box-shadow: 0 6px 20px rgba(255, 193, 7, 0.2); }
  .person-card.silver { border: 2px solid #C0C0C0; }
  .person-card.bronze { border: 2px solid #CD7F32; }
  .person-card.warn { border-left: 4px solid #FF3B30; }

  .avatar-wrap {
    position: relative;
    width: 64px;
    height: 64px;
    flex-shrink: 0;
  }
  .avatar {
    width: 64px;
    height: 64px;
    border-radius: 50%;
    object-fit: cover;
    border: 3px solid #fff;
    box-shadow: 0 4px 12px rgba(0, 0, 0, 0.12);
    background: linear-gradient(135deg, #007AFF, #5856D6);
    color: #fff;
    display: flex;
    align-items: center;
    justify-content: center;
    font-size: 20px;
    font-weight: 800;
  }
  .rank-pin {
    position: absolute;
    bottom: -4px;
    right: -4px;
    min-width: 24px;
    height: 24px;
    border-radius: 999px;
    display: flex;
    align-items: center;
    justify-content: center;
    font-size: 13px;
    font-weight: 800;
    background: #fff;
    box-shadow: 0 2px 8px rgba(0, 0, 0, 0.18);
    padding: 0 5px;
  }

  .p-info { flex: 1; min-width: 0; }
  .p-name { font-size: 15.5px; font-weight: 800; color: var(--label); white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }
  .p-meta { font-size: 12px; font-weight: 600; color: var(--secondary); margin-top: 2px; font-variant-numeric: tabular-nums; }
  .p-note { font-size: 11.5px; font-weight: 600; color: var(--indigo); margin-top: 3px; }
  .p-score {
    text-align: right;
    flex-shrink: 0;
  }
  .eff-pill {
    display: inline-block;
    padding: 5px 11px;
    border-radius: 999px;
    font-size: 13px;
    font-weight: 800;
    color: #fff;
    font-variant-numeric: tabular-nums;
  }
  .eff-green { background: #34C759; }
  .eff-yellow { background: #FFCC00; color: #1C1C1E; }
  .eff-orange { background: #FF9500; }
  .eff-red { background: #FF3B30; }
  .p-rate { font-size: 11px; font-weight: 700; color: var(--secondary); margin-top: 3px; }

  .section {
    background: var(--card);
    border-radius: var(--radius-lg);
    padding: 18px;
    box-shadow: var(--shadow);
    border: 1px solid rgba(255, 255, 255, 0.9);
  }
  .section-hdr {
    display: flex;
    align-items: center;
    justify-content: space-between;
    flex-wrap: wrap;
    gap: 10px;
    margin-bottom: 12px;
  }
  .section-title { font-size: 16.5px; font-weight: 800; }

  table { width: 100%; border-collapse: collapse; font-size: 13.5px; }
  th {
    text-align: left;
    font-size: 11.5px;
    font-weight: 700;
    color: var(--secondary);
    text-transform: uppercase;
    padding: 9px 8px;
    border-bottom: 1px solid var(--sep);
    white-space: nowrap;
  }
  td {
    padding: 9px 8px;
    border-bottom: 0.5px solid var(--sep);
    vertical-align: middle;
  }
  tr:last-child td { border-bottom: none; }
  tr:hover td { background: rgba(88, 86, 214, 0.04); }
  .num { text-align: right; font-variant-numeric: tabular-nums; }
  .center { text-align: center; }

  .tbl-user { display: flex; align-items: center; gap: 10px; }
  .tbl-avatar {
    width: 34px; height: 34px; border-radius: 50%; object-fit: cover;
    background: linear-gradient(135deg, #007AFF, #5856D6);
    color: #fff; font-size: 12px; font-weight: 800;
    display: inline-flex; align-items: center; justify-content: center;
    flex-shrink: 0;
  }

  /* Admin Modal */
  .modal-overlay {
    position: fixed;
    inset: 0;
    z-index: 9000;
    display: none;
    align-items: center;
    justify-content: center;
    padding: 16px;
    background: rgba(15, 23, 42, 0.55);
    backdrop-filter: blur(12px);
    -webkit-backdrop-filter: blur(12px);
  }
  .modal-overlay.open { display: flex; }
  .modal {
    width: 100%;
    max-width: 960px;
    max-height: 90vh;
    overflow-y: auto;
    background: #FFFFFF;
    border-radius: 24px;
    padding: 22px;
    box-shadow: 0 24px 60px rgba(15, 23, 42, 0.28);
    animation: fadeUp 0.25s ease;
  }
  .modal-hdr {
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 10px;
    padding-bottom: 12px;
    margin-bottom: 14px;
    border-bottom: 1px solid var(--sep);
  }
  .admin-tabs { display: flex; flex-wrap: wrap; gap: 6px; margin-bottom: 14px; }
  .a-tab {
    border: 1px solid var(--sep);
    background: #F8FAFC;
    padding: 7px 14px;
    border-radius: 999px;
    font-size: 12.5px;
    font-weight: 700;
    cursor: pointer;
  }
  .a-tab.active { background: var(--indigo); color: #fff; border-color: var(--indigo); }
  .a-pane { display: none; }
  .a-pane.active { display: block; }

  .form-grid {
    display: grid;
    grid-template-columns: repeat(auto-fit, minmax(180px, 1fr));
    gap: 10px;
    margin-bottom: 14px;
  }
  .fg { display: flex; flex-direction: column; gap: 4px; }
  .fg label { font-size: 11px; font-weight: 700; color: var(--secondary); text-transform: uppercase; }
  input, select {
    font-family: inherit;
    font-size: 13.5px;
    padding: 8px 11px;
    border-radius: 10px;
    border: 1px solid rgba(60, 60, 67, 0.18);
    background: #F8FAFC;
    width: 100%;
  }
  input:focus, select:focus { outline: none; border-color: var(--blue); background: #fff; }

  .photo-grid {
    display: grid;
    grid-template-columns: repeat(auto-fill, minmax(210px, 1fr));
    gap: 12px;
  }
  .photo-item {
    border: 1px solid var(--sep);
    border-radius: 14px;
    padding: 12px;
    background: #F8FAFC;
    display: flex;
    flex-direction: column;
    align-items: center;
    gap: 8px;
    text-align: center;
  }

  .toast {
    position: fixed;
    bottom: 22px;
    left: 50%;
    transform: translateX(-50%) translateY(16px);
    background: rgba(28, 28, 30, 0.94);
    color: #fff;
    padding: 10px 18px;
    border-radius: 999px;
    font-size: 13px;
    font-weight: 700;
    opacity: 0;
    pointer-events: none;
    transition: all 0.22s ease;
    z-index: 9999;
  }
  .toast.show { opacity: 1; transform: translateX(-50%) translateY(0); }

  @keyframes fadeUp {
    from { opacity: 0; transform: translateY(10px); }
    to { opacity: 1; transform: translateY(0); }
  }
</style>
</head>
<body>

<header class="navbar">
  <div class="nav-inner">
    <div class="brand">
      <div class="brand-icon">🏆</div>
      <div>
        <h1 id="siteTitle">Доска почёта склада</h1>
        <div class="brand-sub" id="siteSub">Рейтинг штатного персонала по данным KPI</div>
      </div>
    </div>

    <div class="period-tabs" id="periodTabs">
      <button class="p-tab" data-mode="day">День</button>
      <button class="p-tab" data-mode="week">Неделя</button>
      <button class="p-tab active" data-mode="month">Месяц</button>
      <button class="p-tab" data-mode="quarter">Квартал</button>
      <button class="p-tab" data-mode="year">Год</button>
    </div>

    <div style="display:flex; gap:8px; flex-wrap:wrap;">
      <button class="btn btn-secondary btn-sm" id="btnToggleSort">Сортировка: По эффективности</button>
      <button class="btn btn-primary btn-sm" id="btnOpenAdmin">⚙️ Управление</button>
    </div>
  </div>
</header>

<main class="container">
  <div class="sub-toolbar">
    <div class="chip-row" id="periodChips"></div>
    <div style="font-size:12.5px; font-weight:700; color:var(--secondary);" id="activeRangeLabel"></div>
  </div>

  <div class="kpi-strip">
    <div class="kpi-card">
      <div class="kpi-lbl">Сотрудников в рейтинге</div>
      <div class="kpi-val" id="statCount">0</div>
    </div>
    <div class="kpi-card">
      <div class="kpi-lbl">Всего операций</div>
      <div class="kpi-val" id="statOps">0</div>
    </div>
    <div class="kpi-card">
      <div class="kpi-lbl">Отработано часов</div>
      <div class="kpi-val" id="statHrs">0</div>
    </div>
    <div class="kpi-card">
      <div class="kpi-lbl">Средняя выработка</div>
      <div class="kpi-val" id="statRate">0.0</div>
    </div>
    <div class="kpi-card">
      <div class="kpi-lbl">Средняя эффективность</div>
      <div class="kpi-val" id="statEff">0.0%</div>
    </div>
  </div>

  <div class="boards-grid">
    <section class="board honor">
      <div class="board-hdr">
        <div class="board-title" id="honorTitle">🥇 Доска почёта (Лучшие)</div>
        <span class="board-badge" id="honorBadge">ТОП-5</span>
      </div>
      <div class="person-list" id="honorList"></div>
    </section>

    <section class="board attention">
      <div class="board-hdr">
        <div class="board-title" id="antiTitle">⚠️ Зона внимания (Худшие)</div>
        <span class="board-badge" id="antiBadge">ТОП-5</span>
      </div>
      <div class="person-list" id="antiList"></div>
    </section>
  </div>

  <section class="section">
    <div class="section-hdr">
      <div class="section-title">📊 Полный рейтинг сотрудников</div>
      <input type="text" id="searchInput" placeholder="Поиск по фамилии..." style="max-width:240px;">
    </div>
    <div style="overflow-x:auto;">
      <table>
        <thead>
          <tr>
            <th class="center" style="width:54px;">Место</th>
            <th>Сотрудник</th>
            <th class="num">Операций</th>
            <th class="num">Часов</th>
            <th class="num">В час</th>
            <th class="num">Норма</th>
            <th class="num">Эффективность</th>
          </tr>
        </thead>
        <tbody id="fullTableBody"></tbody>
      </table>
    </div>
  </section>
</main>

<!-- Admin Panel Modal (PIN: 2727) -->
<div class="modal-overlay" id="adminModal">
  <div class="modal">
    <div class="modal-hdr">
      <h2 style="font-size:18px; font-weight:800;">⚙️ Панель управления доской</h2>
      <button class="btn btn-secondary btn-sm" id="btnCloseAdmin">✕ Закрыть</button>
    </div>

    <div class="admin-tabs">
      <button class="a-tab active" data-apane="excel">📂 Загрузка Excel / CSV</button>
      <button class="a-tab" data-apane="edit">✏️ Ручная правка данных</button>
      <button class="a-tab" data-apane="photos">📸 Фото сотрудников</button>
      <button class="a-tab" data-apane="settings">🎛 Настройки доски</button>
    </div>

    <!-- Pane: Excel -->
    <div class="a-pane active" id="apane-excel">
      <div class="form-grid" style="align-items:end;">
        <div class="fg">
          <label>Тип загружаемого периода</label>
          <select id="impType">
            <option value="month">Месяц</option>
            <option value="week">Неделя</option>
            <option value="day">День</option>
          </select>
        </div>
        <div class="fg">
          <label>Название периода (необязательно, для 1 листа)</label>
          <input type="text" id="impName" placeholder="Например: Декабрь 26 или 25.12.2026">
        </div>
        <div class="fg">
          <label>Файл Excel / CSV</label>
          <label class="btn btn-primary" style="cursor:pointer;">
            📤 Выбрать файл
            <input type="file" id="excelFileInput" accept=".xlsx,.xls,.csv" style="display:none;">
          </label>
        </div>
      </div>
      <p style="font-size:12.5px; color:var(--secondary); margin-bottom:12px;">
        Поддерживается формат как из «KPI Кладовщики 2026.xlsx» (колонки: Сотрудник / Операции / Часы). Если в файле несколько листов, каждый лист импортируется как отдельный период.
      </p>
      <div style="display:flex; gap:8px; flex-wrap:wrap; margin-bottom:14px;">
        <button class="btn btn-secondary btn-sm" id="btnExportBackup">💾 Скачать резервную копию (JSON)</button>
        <label class="btn btn-secondary btn-sm" style="cursor:pointer;">
          📥 Загрузить резервную копию
          <input type="file" id="importBackupInput" accept=".json" style="display:none;">
        </label>
      </div>
      <div id="adminPeriodsList" style="display:flex; flex-direction:column; gap:6px;"></div>
    </div>

    <!-- Pane: Manual Edit -->
    <div class="a-pane" id="apane-edit">
      <div class="form-grid" style="align-items:end;">
        <div class="fg">
          <label>Период для редактирования</label>
          <select id="editPeriodSelect"></select>
        </div>
        <div class="fg">
          <label>Добавить нового сотрудника</label>
          <input type="text" id="addEmpName" placeholder="Фамилия И. О.">
        </div>
        <div class="fg" style="max-width:110px;">
          <label>Операций</label>
          <input type="number" id="addEmpOps" min="0" value="0">
        </div>
        <div class="fg" style="max-width:110px;">
          <label>Часов</label>
          <input type="number" id="addEmpHrs" min="0" step="0.5" value="0">
        </div>
        <div class="fg">
          <label>&nbsp;</label>
          <button class="btn btn-primary" id="btnAddEmpRow">+ Добавить</button>
        </div>
      </div>
      <div style="overflow-x:auto; max-height:380px;">
        <table>
          <thead>
            <tr>
              <th>Сотрудник</th>
              <th class="num" style="width:120px;">Операций</th>
              <th class="num" style="width:100px;">Часов</th>
              <th style="width:200px;">Подпись / комментарий</th>
              <th class="center" style="width:50px;"></th>
            </tr>
          </thead>
          <tbody id="editRowsBody"></tbody>
        </table>
      </div>
    </div>

    <!-- Pane: Photos -->
    <div class="a-pane" id="apane-photos">
      <p style="font-size:12.5px; color:var(--secondary); margin-bottom:12px;">
        Фото автоматически сжимаются и сохраняются в памяти браузера, чтобы доска работала мгновенно и без сервера.
      </p>
      <div class="photo-grid" id="photoGrid"></div>
    </div>

    <!-- Pane: Settings -->
    <div class="a-pane" id="apane-settings">
      <div class="form-grid">
        <div class="fg">
          <label>Название сайта</label>
          <input type="text" id="setSiteTitle">
        </div>
        <div class="fg">
          <label>Подзаголовок</label>
          <input type="text" id="setSiteSub">
        </div>
        <div class="fg">
          <label>Заголовок Доски почёта</label>
          <input type="text" id="setHonorTitle">
        </div>
        <div class="fg">
          <label>Заголовок Зоны внимания</label>
          <input type="text" id="setAntiTitle">
        </div>
        <div class="fg">
          <label>Норма операций в час</label>
          <input type="number" id="setNorm" min="1" step="1">
        </div>
        <div class="fg">
          <label>Сколько человек показывать в ТОП / Анти-ТОП</label>
          <input type="number" id="setTopCount" min="1" max="15" step="1">
        </div>
        <div class="fg">
          <label>Мин. часов для попадания в рейтинг</label>
          <input type="number" id="setMinHrs" min="0" step="1">
        </div>
      </div>
      <div style="display:flex; gap:10px; flex-wrap:wrap;">
        <button class="btn btn-primary" id="btnSaveSettings">Сохранить настройки</button>
        <button class="btn btn-danger" id="btnResetAll">Сбросить к исходным данным</button>
      </div>
    </div>
  </div>
</div>

<div class="toast" id="toast"></div>

<script>
const ADMIN_PIN = "2727";
const KEY_DATA = "cdek_honor_data_v1";
const KEY_PHOTOS = "cdek_honor_photos_v1";
const KEY_NOTES = "cdek_honor_notes_v1";
const KEY_SETTINGS = "cdek_honor_settings_v1";

const DEFAULT_SETTINGS = {
  siteTitle: "Доска почёта склада",
  siteSub: "Рейтинг штатного персонала по данным KPI",
  honorTitle: "🥇 Доска почёта (Лучшие)",
  antiTitle: "⚠️ Зона внимания (Худшие)",
  norm: 62,
  topCount: 5,
  minHrs: 0
};

const SEED_PERIODS = [{"id": "seed_7", "name": "Июль 26", "date": "2026-07-01", "rows": [{"name": "Рамазанов Э. Ф.", "ops": 17677.0, "hrs": 176.0}, {"name": "Азизов А. Я. Оглы", "ops": 14145.0, "hrs": 176.0}, {"name": "Балабанов С. В.", "ops": 14015.0, "hrs": 165.0}, {"name": "Смирнов В. М.", "ops": 13116.0, "hrs": 165.0}, {"name": "Лапин Е. Ю.", "ops": 12335.0, "hrs": 165.0}, {"name": "Кладовиков Д. Д.", "ops": 11746.0, "hrs": 132.0}, {"name": "Кокшарских А. В.", "ops": 11673.0, "hrs": 165.0}, {"name": "Тимошин Д. А.", "ops": 11350.0, "hrs": 165.0}, {"name": "Куцов А. И.", "ops": 11317.0, "hrs": 176.0}, {"name": "Преснецов Д. Н.", "ops": 10999.0, "hrs": 154.0}, {"name": "Тучинский В. Н.", "ops": 10612.0, "hrs": 176.0}, {"name": "Шабанов Е. Э. оглы", "ops": 10436.0, "hrs": 88.0}, {"name": "Климов А. Н.", "ops": 10400.0, "hrs": 165.0}, {"name": "Колбин Н. С.", "ops": 9890.0, "hrs": 110.0}, {"name": "Кортягов А. С.", "ops": 9852.0, "hrs": 88.0}, {"name": "Царёв С. М.", "ops": 9694.0, "hrs": 143.0}, {"name": "Садыгов А. И. Оглы", "ops": 9185.0, "hrs": 77.0}, {"name": "Гасанов Р. Д. Оглы", "ops": 9142.0, "hrs": 176.0}, {"name": "Минеев П. О.", "ops": 8756.0, "hrs": 110.0}, {"name": "Николаев Е. Ю.", "ops": 8095.0, "hrs": 143.0}, {"name": "Загорулько И. В.", "ops": 6222.0, "hrs": 88.0}, {"name": "Лобанов Н. Е.", "ops": 6217.0, "hrs": 99.0}, {"name": "Трифонов Д. В.", "ops": 5555.0, "hrs": 99.0}, {"name": "Сумкин Е. В.", "ops": 5397.0, "hrs": 77.0}, {"name": "Битков С. С.", "ops": 5233.0, "hrs": 77.0}, {"name": "Третьяков А. С.", "ops": 3390.0, "hrs": 44.0}, {"name": "Коробков В. С.", "ops": 2753.0, "hrs": 33.0}]}, {"id": "seed_8", "name": "Август 26", "date": "2026-08-01", "rows": [{"name": "Рамазанов Э. Ф.", "ops": 18706.0, "hrs": 165.0}, {"name": "Азизов А. Я. Оглы", "ops": 15496.0, "hrs": 165.0}, {"name": "Балабанов С. В.", "ops": 15451.0, "hrs": 176.0}, {"name": "Садыгов А. И. Оглы", "ops": 14780.0, "hrs": 176.0}, {"name": "Кокшарских А. В.", "ops": 14399.0, "hrs": 176.0}, {"name": "Царёв С. М.", "ops": 14155.0, "hrs": 176.0}, {"name": "Лобанов Н. Е.", "ops": 13731.0, "hrs": 165.0}, {"name": "Коробков В. С.", "ops": 13476.0, "hrs": 165.0}, {"name": "Николаев Е. Ю.", "ops": 13399.0, "hrs": 176.0}, {"name": "Тучинский В. Н.", "ops": 13340.0, "hrs": 154.0}, {"name": "Битков С. С.", "ops": 12668.0, "hrs": 176.0}, {"name": "Лапин Е. Ю.", "ops": 12221.0, "hrs": 176.0}, {"name": "Шабанов Е. Э. оглы", "ops": 11971.0, "hrs": 135.0}, {"name": "Сумкин Е. В.", "ops": 11940.0, "hrs": 165.0}, {"name": "Смирнов В. М.", "ops": 11473.0, "hrs": 88.0}, {"name": "Колбин Н. С.", "ops": 10880.0, "hrs": 132.0}, {"name": "Кортягов А. С.", "ops": 10151.0, "hrs": 77.0}, {"name": "Минеев П. О.", "ops": 9580.0, "hrs": 165.0}, {"name": "Преснецов Д. Н.", "ops": 8373.0, "hrs": 120.0}, {"name": "Климов А. Н.", "ops": 7061.0, "hrs": 88.0}, {"name": "Кладовиков Д. Д.", "ops": 6830.0, "hrs": 88.0}, {"name": "Тимошин Д. А.", "ops": 6486.0, "hrs": 88.0}, {"name": "Куцов А. И.", "ops": 5128.0, "hrs": 77.0}, {"name": "Батуев Д. А.", "ops": 3050.0, "hrs": 56.0}, {"name": "Аникин К. Н.", "ops": 2949.0, "hrs": 122.0}, {"name": "Гасанов Р. Д. Оглы", "ops": 1692.0, "hrs": 33.0}, {"name": "Трифонов Д. В.", "ops": 785.0, "hrs": 11.0}, {"name": "Загорулько И. В.", "ops": 750.0, "hrs": 11.0}]}, {"id": "seed_9", "name": "Сентябрь 26", "date": "2026-09-01", "rows": [{"name": "Рамазанов Э. Ф.", "ops": 18396.0, "hrs": 165.0}, {"name": "Смирнов В. М.", "ops": 14695.0, "hrs": 165.0}, {"name": "Азизов А. Я. Оглы", "ops": 14185.0, "hrs": 165.0}, {"name": "Колбин Н. С.", "ops": 14159.0, "hrs": 165.0}, {"name": "Тимошин Д. А.", "ops": 13784.0, "hrs": 165.0}, {"name": "Царёв С. М.", "ops": 12857.0, "hrs": 165.0}, {"name": "Николаев Е. Ю.", "ops": 12691.0, "hrs": 165.0}, {"name": "Лобанов Н. Е.", "ops": 12533.0, "hrs": 165.0}, {"name": "Битков С. С.", "ops": 12161.0, "hrs": 165.0}, {"name": "Сумкин Е. В.", "ops": 12142.0, "hrs": 165.0}, {"name": "Кладовиков Д. Д.", "ops": 11779.0, "hrs": 143.0}, {"name": "Загорулько И. В.", "ops": 10878.0, "hrs": 154.0}, {"name": "Кортягов А. С.", "ops": 10764.0, "hrs": 99.0}, {"name": "Климов А. Н.", "ops": 10697.0, "hrs": 165.0}, {"name": "Гасанов Р. Д. Оглы", "ops": 10590.0, "hrs": 165.0}, {"name": "Минеев П. О.", "ops": 10555.0, "hrs": 165.0}, {"name": "Куцов А. И.", "ops": 10309.0, "hrs": 165.0}, {"name": "Садыгов А. И. Оглы", "ops": 10000.0, "hrs": 77.0}, {"name": "Шабанов Е. Э. оглы", "ops": 9403.0, "hrs": 77.0}, {"name": "Коробков В. С.", "ops": 8066.0, "hrs": 81.0}, {"name": "Кокшарских А. В.", "ops": 6849.0, "hrs": 88.0}, {"name": "Балабанов С. В.", "ops": 6450.0, "hrs": 77.0}, {"name": "Тучинский В. Н.", "ops": 6149.0, "hrs": 88.0}, {"name": "Преснецов Д. Н.", "ops": 5587.0, "hrs": 77.0}, {"name": "Матвеев И. А.", "ops": 3348.0, "hrs": 44.0}, {"name": "Лапин Е. Ю.", "ops": 1874.0, "hrs": 11.0}]}, {"id": "seed_10", "name": "Октябрь 26", "date": "2026-10-01", "rows": [{"name": "Лобанов Н. Е.", "ops": 18789.0, "hrs": 176.0}, {"name": "Матвеев И. А.", "ops": 17112.0, "hrs": 176.0}, {"name": "Азизов А. Я. Оглы", "ops": 15564.0, "hrs": 176.0}, {"name": "Кортягов А. С.", "ops": 15538.0, "hrs": 176.0}, {"name": "Балабанов С. В.", "ops": 14774.0, "hrs": 165.0}, {"name": "Шабанов Е. Э. оглы", "ops": 13898.0, "hrs": 176.0}, {"name": "Садыгов А. И. Оглы", "ops": 13715.0, "hrs": 165.0}, {"name": "Тучинский В. Н.", "ops": 13676.0, "hrs": 176.0}, {"name": "Кокшарских А. В.", "ops": 13393.0, "hrs": 165.0}, {"name": "Смирнов В. М.", "ops": 13201.0, "hrs": 165.0}, {"name": "Преснецов Д. Н.", "ops": 12411.0, "hrs": 176.0}, {"name": "Сумкин Е. В.", "ops": 11941.0, "hrs": 165.0}, {"name": "Куцов А. И.", "ops": 11921.0, "hrs": 176.0}, {"name": "Битков С. С.", "ops": 11859.0, "hrs": 165.0}, {"name": "Тимошин Д. А.", "ops": 11421.0, "hrs": 165.0}, {"name": "Загорулько И. В.", "ops": 11335.0, "hrs": 165.0}, {"name": "Царёв С. М.", "ops": 11161.0, "hrs": 165.0}, {"name": "Рамазанов Э. Ф.", "ops": 11099.0, "hrs": 110.0}, {"name": "Гасанов Р. Д. Оглы", "ops": 10920.0, "hrs": 176.0}, {"name": "Кладовиков Д. Д.", "ops": 10643.0, "hrs": 143.0}, {"name": "Лапин Е. Ю.", "ops": 10577.0, "hrs": 165.0}, {"name": "Колбин Н. С.", "ops": 9135.0, "hrs": 110.0}, {"name": "Минеев П. О.", "ops": 8412.0, "hrs": 132.0}, {"name": "Климов А. Н.", "ops": 8046.0, "hrs": 165.0}, {"name": "Николаев Е. Ю.", "ops": 6140.0, "hrs": 77.0}, {"name": "Габдулин А. Е.", "ops": 4229.0, "hrs": 66.0}, {"name": "Трифонов Д. В.", "ops": 4203.0, "hrs": 77.0}]}, {"id": "seed_11", "name": "Ноябрь 26", "date": "2026-11-01", "rows": [{"name": "Климов А. Н.", "ops": 15328.0, "hrs": 176.0}, {"name": "Кокшарских А. В.", "ops": 14419.0, "hrs": 176.0}, {"name": "Садыгов А. И. Оглы", "ops": 14419.0, "hrs": 176.0}, {"name": "Балабанов С. В.", "ops": 14042.0, "hrs": 176.0}, {"name": "Азизов А. Я. Оглы", "ops": 13974.0, "hrs": 154.0}, {"name": "Царёв С. М.", "ops": 13926.0, "hrs": 176.0}, {"name": "Матвеев И. А.", "ops": 13658.0, "hrs": 154.0}, {"name": "Лобанов Н. Е.", "ops": 12896.0, "hrs": 154.0}, {"name": "Шабанов Е. Э. оглы", "ops": 12398.0, "hrs": 154.0}, {"name": "Загорулько И. В.", "ops": 12342.0, "hrs": 176.0}, {"name": "Смирнов В. М.", "ops": 12274.0, "hrs": 176.0}, {"name": "Лапин Е. Ю.", "ops": 12144.0, "hrs": 176.0}, {"name": "Битков С. С.", "ops": 12064.0, "hrs": 176.0}, {"name": "Николаев Е. Ю.", "ops": 11617.0, "hrs": 176.0}, {"name": "Габдулин А. Е.", "ops": 11605.0, "hrs": 154.0}, {"name": "Кортягов А. С.", "ops": 11496.0, "hrs": 132.0}, {"name": "Сумкин Е. В.", "ops": 11485.0, "hrs": 176.0}, {"name": "Минеев П. О.", "ops": 11335.0, "hrs": 154.0}, {"name": "Тимошин Д. А.", "ops": 11307.0, "hrs": 176.0}, {"name": "Тучинский В. Н.", "ops": 11118.0, "hrs": 154.0}, {"name": "Колбин Н. С.", "ops": 11021.0, "hrs": 154.0}, {"name": "Гасанов Р. Д. Оглы", "ops": 10994.0, "hrs": 154.0}, {"name": "Преснецов Д. Н.", "ops": 10965.0, "hrs": 154.0}, {"name": "Куцов А. И.", "ops": 10799.0, "hrs": 154.0}, {"name": "Шабуков Д. В.", "ops": 7596.0, "hrs": 110.0}, {"name": "Ломов А. А.", "ops": 5076.0, "hrs": 110.0}, {"name": "Кладовиков Д. Д.", "ops": 633.0, "hrs": 11.0}]}];

let periods = loadJSON(KEY_DATA, null);
if (!Array.isArray(periods) || !periods.length) {
  periods = JSON.parse(JSON.stringify(SEED_PERIODS));
  saveJSON(KEY_DATA, periods);
}
let photos = loadJSON(KEY_PHOTOS, {});
let notes = loadJSON(KEY_NOTES, {});
let settings = Object.assign({}, DEFAULT_SETTINGS, loadJSON(KEY_SETTINGS, {}));

let activeMode = "month"; // day | week | month | quarter | year
let activePeriodId = "LATEST";
let sortMode = "eff"; // eff | ops

function loadJSON(k, fb) {
  try { const v = localStorage.getItem(k); return v ? JSON.parse(v) : fb; } catch { return fb; }
}
function saveJSON(k, v) { localStorage.setItem(k, JSON.stringify(v)); }
function esc(s) {
  return String(s || "").replace(/&/g,"&amp;").replace(/</g,"&lt;").replace(/>/g,"&gt;").replace(/"/g,"&quot;");
}
function cleanName(s) {
  return String(s || "").trim().replace(/\s+\d{3,5}$/, "").trim();
}
function parseNum(v) {
  if (typeof v === "number") return isNaN(v) ? 0 : Math.max(0, v);
  const n = parseFloat(String(v || "").replace(/\s+/g, "").replace(",", "."));
  return isNaN(n) || n < 0 ? 0 : n;
}
function showToast(msg) {
  const t = document.getElementById("toast");
  t.textContent = msg;
  t.classList.add("show");
  clearTimeout(window.__tt);
  window.__tt = setTimeout(() => t.classList.remove("show"), 2200);
}
function getInitials(name) {
  const parts = String(name || "").trim().split(/\s+/).filter(Boolean);
  if (!parts.length) return "?";
  if (parts.length === 1) return parts[0].slice(0, 2).toUpperCase();
  return (parts[0][0] + parts[1][0]).toUpperCase();
}
function avatarHtml(name, cls = "avatar") {
  const src = photos[name];
  if (src) return `<img class="${cls}" src="${src}" alt="${esc(name)}">`;
  return `<div class="${cls}">${esc(getInitials(name))}</div>`;
}
function effClass(eff) {
  if (eff >= 100) return "eff-green";
  if (eff >= 95) return "eff-yellow";
  if (eff >= 90) return "eff-orange";
  return "eff-red";
}

function getPeriodsForView() {
  if (!periods.length) return [];
  if (activeMode === "year") return periods;
  if (activeMode === "quarter") return periods.slice(-3);
  if (activeMode === "day") {
    const days = periods.filter(p => p.type === "day");
    if (!days.length) return [periods[periods.length - 1]];
    if (activePeriodId !== "LATEST" && days.some(p => p.id === activePeriodId)) return days.filter(p => p.id === activePeriodId);
    return [days[days.length - 1]];
  }
  if (activeMode === "week") {
    const weeks = periods.filter(p => p.type === "week");
    if (!weeks.length) return [periods[periods.length - 1]];
    if (activePeriodId !== "LATEST" && weeks.some(p => p.id === activePeriodId)) return weeks.filter(p => p.id === activePeriodId);
    return [weeks[weeks.length - 1]];
  }
  // month
  const months = periods.filter(p => !p.type || p.type === "month");
  if (!months.length) return [periods[periods.length - 1]];
  if (activePeriodId !== "LATEST" && months.some(p => p.id === activePeriodId)) return months.filter(p => p.id === activePeriodId);
  return [months[months.length - 1]];
}

function aggregate(targetPeriods) {
  const map = new Map();
  targetPeriods.forEach(p => {
    (p.rows || []).forEach(r => {
      const name = cleanName(r.name);
      if (!name) return;
      if (!map.has(name)) map.set(name, { name, ops: 0, hrs: 0 });
      const it = map.get(name);
      it.ops += Number(r.ops) || 0;
      it.hrs += Number(r.hrs) || 0;
    });
  });
  const norm = Number(settings.norm) || 62;
  const minHrs = Number(settings.minHrs) || 0;
  let arr = Array.from(map.values())
    .filter(x => x.hrs >= minHrs && (x.ops > 0 || x.hrs > 0))
    .map(x => {
      const rate = x.hrs > 0 ? x.ops / x.hrs : 0;
      const eff = norm > 0 ? (rate / norm) * 100 : 0;
      return Object.assign(x, { rate, eff });
    });

  if (sortMode === "ops") arr.sort((a, b) => b.ops - a.ops || b.eff - a.eff);
  else arr.sort((a, b) => b.eff - a.eff || b.ops - a.ops);
  return arr;
}

function renderAll() {
  document.title = settings.siteTitle;
  document.getElementById("siteTitle").textContent = settings.siteTitle;
  document.getElementById("siteSub").textContent = settings.siteSub;
  document.getElementById("honorTitle").textContent = settings.honorTitle;
  document.getElementById("antiTitle").textContent = settings.antiTitle;
  document.getElementById("btnToggleSort").textContent = "Сортировка: " + (sortMode === "eff" ? "По эффективности" : "По операциям");

  const target = getPeriodsForView();
  const rows = aggregate(target);

  // Chips for month/week/day
  const chipsEl = document.getElementById("periodChips");
  if (activeMode === "month" || activeMode === "week" || activeMode === "day") {
    const pool = periods.filter(p => (p.type || "month") === activeMode);
    if (pool.length) {
      const curId = (activePeriodId !== "LATEST" && pool.some(p => p.id === activePeriodId)) ? activePeriodId : pool[pool.length - 1].id;
      chipsEl.innerHTML = pool.map(p =>
        `<div class="chip ${p.id === curId ? "active" : ""}" onclick="pickPeriod('${p.id}')">${esc(p.name)}</div>`
      ).join("");
    } else {
      chipsEl.innerHTML = `<span style="font-size:12px;color:var(--secondary);">Нет отдельных записей за ${activeMode === "day" ? "день" : "неделю"} — показан последний загруженный период.</span>`;
    }
  } else {
    chipsEl.innerHTML = "";
  }

  const labelEl = document.getElementById("activeRangeLabel");
  labelEl.textContent = target.length ? `Период: ${target.map(p => p.name).join(", ")}` : "Нет данных";

  // Stats
  const totOps = rows.reduce((s, r) => s + r.ops, 0);
  const totHrs = rows.reduce((s, r) => s + r.hrs, 0);
  const avgRate = totHrs > 0 ? totOps / totHrs : 0;
  const avgEff = settings.norm > 0 ? (avgRate / settings.norm) * 100 : 0;

  document.getElementById("statCount").textContent = rows.length;
  document.getElementById("statOps").textContent = Math.round(totOps).toLocaleString("ru-RU");
  document.getElementById("statHrs").textContent = Math.round(totHrs).toLocaleString("ru-RU");
  document.getElementById("statRate").textContent = avgRate.toFixed(1);
  document.getElementById("statEff").textContent = avgEff.toFixed(1) + "%";

  // Honor & Anti-Honor boards
  const topN = Math.max(1, Math.min(15, Number(settings.topCount) || 5));
  const best = rows.slice(0, topN);
  const worst = rows.length > topN ? rows.slice(-topN).reverse() : [...rows].reverse();

  document.getElementById("honorBadge").textContent = `ТОП-${best.length}`;
  document.getElementById("antiBadge").textContent = `ТОП-${worst.length}`;

  document.getElementById("honorList").innerHTML = best.length ? best.map((r, i) => {
    const medal = i === 0 ? "🥇" : (i === 1 ? "🥈" : (i === 2 ? "🥉" : `#${i + 1}`));
    const cls = i === 0 ? "gold" : (i === 1 ? "silver" : (i === 2 ? "bronze" : ""));
    const note = notes[r.name] ? `<div class="p-note">💬 ${esc(notes[r.name])}</div>` : "";
    return `
      <div class="person-card ${cls}" style="animation-delay:${i * 45}ms">
        <div class="avatar-wrap">
          ${avatarHtml(r.name)}
          <div class="rank-pin">${medal}</div>
        </div>
        <div class="p-info">
          <div class="p-name">${esc(r.name)}</div>
          <div class="p-meta">${Math.round(r.ops).toLocaleString("ru-RU")} опер. • ${Math.round(r.hrs)} ч</div>
          ${note}
        </div>
        <div class="p-score">
          <span class="eff-pill ${effClass(r.eff)}">${r.eff.toFixed(1)}%</span>
          <div class="p-rate">${r.rate.toFixed(1)}/ч</div>
        </div>
      </div>`;
  }).join("") : '<div style="color:var(--muted);padding:12px;">Нет данных</div>';

  document.getElementById("antiList").innerHTML = worst.length ? worst.map((r, i) => {
    const note = notes[r.name] ? `<div class="p-note" style="color:#B91C1C;">💬 ${esc(notes[r.name])}</div>` : "";
    return `
      <div class="person-card warn" style="animation-delay:${i * 45}ms">
        <div class="avatar-wrap">
          ${avatarHtml(r.name)}
          <div class="rank-pin">🔻</div>
        </div>
        <div class="p-info">
          <div class="p-name">${esc(r.name)}</div>
          <div class="p-meta">${Math.round(r.ops).toLocaleString("ru-RU")} опер. • ${Math.round(r.hrs)} ч</div>
          ${note}
        </div>
        <div class="p-score">
          <span class="eff-pill ${effClass(r.eff)}">${r.eff.toFixed(1)}%</span>
          <div class="p-rate">${r.rate.toFixed(1)}/ч</div>
        </div>
      </div>`;
  }).join("") : '<div style="color:var(--muted);padding:12px;">Нет данных</div>';

  // Full table
  const q = (document.getElementById("searchInput").value || "").toLowerCase().trim();
  const filtered = q ? rows.filter(r => r.name.toLowerCase().includes(q)) : rows;
  document.getElementById("fullTableBody").innerHTML = filtered.length ? filtered.map((r, i) => {
    const realRank = rows.findIndex(x => x.name === r.name) + 1;
    return `
      <tr>
        <td class="center"><strong>${realRank}</strong></td>
        <td>
          <div class="tbl-user">
            ${avatarHtml(r.name, "tbl-avatar")}
            <div>
              <strong>${esc(r.name)}</strong>
              ${notes[r.name] ? `<div style="font-size:11px;color:var(--indigo);">${esc(notes[r.name])}</div>` : ""}
            </div>
          </div>
        </td>
        <td class="num">${Math.round(r.ops).toLocaleString("ru-RU")}</td>
        <td class="num">${Math.round(r.hrs).toLocaleString("ru-RU")}</td>
        <td class="num">${r.rate.toFixed(1)}</td>
        <td class="num">${settings.norm}</td>
        <td class="num"><span class="eff-pill ${effClass(r.eff)}">${r.eff.toFixed(1)}%</span></td>
      </tr>`;
  }).join("") : '<tr><td colspan="7" class="center" style="color:var(--muted);padding:18px;">Ничего не найдено</td></tr>';
}

window.pickPeriod = function(id) {
  activePeriodId = id;
  renderAll();
};

document.querySelectorAll(".p-tab").forEach(btn => {
  btn.addEventListener("click", () => {
    document.querySelectorAll(".p-tab").forEach(b => b.classList.remove("active"));
    btn.classList.add("active");
    activeMode = btn.dataset.mode;
    activePeriodId = "LATEST";
    renderAll();
  });
});

document.getElementById("btnToggleSort").addEventListener("click", () => {
  sortMode = sortMode === "eff" ? "ops" : "eff";
  renderAll();
});

document.getElementById("searchInput").addEventListener("input", renderAll);

// Admin Modal & PIN 2727
const adminModal = document.getElementById("adminModal");
document.getElementById("btnOpenAdmin").addEventListener("click", () => {
  const pin = prompt("Введите пароль панели управления:");
  if (pin === null) return;
  if (String(pin).trim() !== ADMIN_PIN) {
    showToast("Неверный пароль");
    return;
  }
  renderAdmin();
  adminModal.classList.add("open");
});
document.getElementById("btnCloseAdmin").addEventListener("click", () => adminModal.classList.remove("open"));
adminModal.addEventListener("click", (e) => { if (e.target === adminModal) adminModal.classList.remove("open"); });

document.querySelectorAll(".a-tab").forEach(btn => {
  btn.addEventListener("click", () => {
    document.querySelectorAll(".a-tab").forEach(b => b.classList.remove("active"));
    document.querySelectorAll(".a-pane").forEach(p => p.classList.remove("active"));
    btn.classList.add("active");
    document.getElementById("apane-" + btn.dataset.apane).classList.add("active");
    if (btn.dataset.apane === "photos") renderPhotoGrid();
    if (btn.dataset.apane === "edit") renderEditPane();
  });
});

function renderAdmin() {
  document.getElementById("setSiteTitle").value = settings.siteTitle;
  document.getElementById("setSiteSub").value = settings.siteSub;
  document.getElementById("setHonorTitle").value = settings.honorTitle;
  document.getElementById("setAntiTitle").value = settings.antiTitle;
  document.getElementById("setNorm").value = settings.norm;
  document.getElementById("setTopCount").value = settings.topCount;
  document.getElementById("setMinHrs").value = settings.minHrs;

  const listEl = document.getElementById("adminPeriodsList");
  listEl.innerHTML = periods.map((p, idx) => `
    <div style="display:flex;align-items:center;justify-content:space-between;gap:10px;padding:8px 12px;border-radius:10px;background:#F8FAFC;border:1px solid var(--sep);">
      <div><strong>${esc(p.name)}</strong> <span style="font-size:11.5px;color:var(--secondary);">(${p.type || "month"} • ${(p.rows || []).length} сотр.)</span></div>
      <button class="btn btn-danger btn-sm" onclick="deletePeriod(${idx})">Удалить</button>
    </div>
  `).join("");

  renderEditPane();
  renderPhotoGrid();
}

window.deletePeriod = function(idx) {
  if (!confirm("Удалить этот период?")) return;
  periods.splice(idx, 1);
  saveJSON(KEY_DATA, periods);
  renderAdmin();
  renderAll();
  showToast("Период удалён");
};

function renderEditPane() {
  const sel = document.getElementById("editPeriodSelect");
  const cur = sel.value;
  sel.innerHTML = periods.map((p, i) => `<option value="${i}">${esc(p.name)} (${p.type || "month"})</option>`).join("");
  if (cur && periods[cur]) sel.value = cur;
  else if (periods.length) sel.value = String(periods.length - 1);
  renderEditRows();
}

document.getElementById("editPeriodSelect").addEventListener("change", renderEditRows);

function renderEditRows() {
  const idx = Number(document.getElementById("editPeriodSelect").value);
  const p = periods[idx];
  const body = document.getElementById("editRowsBody");
  if (!p) { body.innerHTML = ""; return; }
  body.innerHTML = (p.rows || []).map((r, ri) => `
    <tr>
      <td><input type="text" value="${esc(r.name)}" onchange="updateEmpField(${idx},${ri},'name',this.value)"></td>
      <td><input type="number" min="0" value="${r.ops}" onchange="updateEmpField(${idx},${ri},'ops',this.value)"></td>
      <td><input type="number" min="0" step="0.5" value="${r.hrs}" onchange="updateEmpField(${idx},${ri},'hrs',this.value)"></td>
      <td><input type="text" placeholder="Примечание..." value="${esc(notes[r.name] || "")}" onchange="updateEmpNote('${esc(r.name).replace(/'/g,"\'")}', this.value)"></td>
      <td class="center"><button class="btn btn-danger btn-sm" onclick="delEmpRow(${idx},${ri})">✕</button></td>
    </tr>
  `).join("");
}

window.updateEmpField = function(pi, ri, field, val) {
  if (!periods[pi] || !periods[pi].rows[ri]) return;
  periods[pi].rows[ri][field] = (field === "name") ? cleanName(val) : parseNum(val);
  saveJSON(KEY_DATA, periods);
  renderAll();
};
window.updateEmpNote = function(name, val) {
  if (val.trim()) notes[name] = val.trim();
  else delete notes[name];
  saveJSON(KEY_NOTES, notes);
  renderAll();
};
window.delEmpRow = function(pi, ri) {
  periods[pi].rows.splice(ri, 1);
  saveJSON(KEY_DATA, periods);
  renderEditRows();
  renderAll();
};

document.getElementById("btnAddEmpRow").addEventListener("click", () => {
  const pi = Number(document.getElementById("editPeriodSelect").value);
  const name = cleanName(document.getElementById("addEmpName").value);
  const ops = parseNum(document.getElementById("addEmpOps").value);
  const hrs = parseNum(document.getElementById("addEmpHrs").value);
  if (!name || !periods[pi]) return;
  periods[pi].rows.push({ name, ops, hrs });
  saveJSON(KEY_DATA, periods);
  document.getElementById("addEmpName").value = "";
  renderEditRows();
  renderAll();
  showToast("Сотрудник добавлен");
});

// Photos (compressed DataURL in localStorage)
function getAllEmployeeNames() {
  const set = new Set();
  periods.forEach(p => (p.rows || []).forEach(r => set.add(cleanName(r.name))));
  return Array.from(set).filter(Boolean).sort((a, b) => a.localeCompare(b, "ru"));
}

function renderPhotoGrid() {
  const grid = document.getElementById("photoGrid");
  const names = getAllEmployeeNames();
  grid.innerHTML = names.map(name => `
    <div class="photo-item">
      ${avatarHtml(name, "avatar")}
      <div style="font-size:13px;font-weight:700;">${esc(name)}</div>
      <div style="display:flex;gap:6px;">
        <label class="btn btn-secondary btn-sm" style="cursor:pointer;">
          Загрузить
          <input type="file" accept="image/*" style="display:none;" onchange="handlePhotoUpload(event, '${esc(name).replace(/'/g,"\'")}')">
        </label>
        ${photos[name] ? `<button class="btn btn-danger btn-sm" onclick="removePhoto('${esc(name).replace(/'/g,"\'")}')">✕</button>` : ""}
      </div>
    </div>
  `).join("");
}

window.handlePhotoUpload = function(e, name) {
  const file = e.target.files?.[0];
  if (!file) return;
  const reader = new FileReader();
  reader.onload = (ev) => {
    const img = new Image();
    img.onload = () => {
      const size = 180;
      const canvas = document.createElement("canvas");
      canvas.width = size; canvas.height = size;
      const ctx = canvas.getContext("2d");
      const minSide = Math.min(img.width, img.height);
      const sx = (img.width - minSide) / 2;
      const sy = (img.height - minSide) / 2;
      ctx.drawImage(img, sx, sy, minSide, minSide, 0, 0, size, size);
      photos[name] = canvas.toDataURL("image/jpeg", 0.78);
      saveJSON(KEY_PHOTOS, photos);
      renderPhotoGrid();
      renderAll();
      showToast("Фото сохранено: " + name);
    };
    img.src = ev.target.result;
  };
  reader.readAsDataURL(file);
};

window.removePhoto = function(name) {
  delete photos[name];
  saveJSON(KEY_PHOTOS, photos);
  renderPhotoGrid();
  renderAll();
  showToast("Фото удалено");
};

// Excel / CSV Import
function extractRows(ws) {
  const aoa = XLSX.utils.sheet_to_json(ws, { header: 1, defval: "" });
  if (!aoa || aoa.length < 2) return [];
  let hdrIdx = 0;
  for (let i = 0; i < Math.min(aoa.length, 10); i++) {
    const s = aoa[i].map(c => String(c || "").toLowerCase()).join(" ");
    if (s.includes("сотрудник") || s.includes("фио")) { hdrIdx = i; break; }
  }
  const hdr = aoa[hdrIdx].map(c => String(c || "").toLowerCase().trim());
  const cN = hdr.findIndex(h => h.includes("сотрудник") || h.includes("фио") || h.includes("имя"));
  const cO = hdr.findIndex(h => h.includes("операц") || h.includes("колич") || h.includes("мест") || h.includes("шт"));
  const cH = hdr.findIndex(h => h.includes("час") || h.includes("hour"));
  const idxN = cN >= 0 ? cN : 1;
  const idxO = cO >= 0 ? cO : 2;
  const idxH = cH >= 0 ? cH : 3;

  const map = new Map();
  for (let r = hdrIdx + 1; r < aoa.length; r++) {
    const row = aoa[r];
    if (!row || !row.length) continue;
    const raw = String(row[idxN] || "").trim();
    if (!raw || raw.toLowerCase() === "итого" || raw.toLowerCase().startsWith("итого ")) continue;
    const name = cleanName(raw);
    const ops = parseNum(row[idxO]);
    const hrs = parseNum(row[idxH]);
    if (!name || (ops === 0 && hrs === 0)) continue;
    if (!map.has(name)) map.set(name, { name, ops: 0, hrs: 0 });
    map.get(name).ops += ops;
    map.get(name).hrs += hrs;
  }
  return Array.from(map.values());
}

document.getElementById("excelFileInput").addEventListener("change", (e) => {
  const file = e.target.files?.[0];
  if (!file || !window.XLSX) return;
  const pType = document.getElementById("impType").value;
  const custom = document.getElementById("impName").value.trim();
  const reader = new FileReader();
  reader.onload = (ev) => {
    try {
      const wb = XLSX.read(new Uint8Array(ev.target.result), { type: "array" });
      const skip = /^(сводная|лист\d*|итого|summary)$/i;
      const sheets = wb.SheetNames.filter(n => !skip.test(n.trim()));
      const target = sheets.length ? sheets : [wb.SheetNames[0]];
      let count = 0;
      target.forEach((sh, i) => {
        const rows = extractRows(wb.Sheets[sh]);
        if (!rows.length) return;
        const pName = (target.length === 1 && custom) ? custom : sh;
        const ex = periods.findIndex(p => p.name.toLowerCase() === pName.toLowerCase());
        const obj = { id: ex >= 0 ? periods[ex].id : ("p_" + Date.now() + "_" + i), name: pName, type: pType, date: new Date().toISOString().slice(0, 10), rows };
        if (ex >= 0) periods[ex] = obj;
        else periods.push(obj);
        activeMode = pType;
        activePeriodId = obj.id;
        count++;
      });
      if (!count) { showToast("Не найдены данные сотрудников"); return; }
      saveJSON(KEY_DATA, periods);
      document.getElementById("impName").value = "";
      document.querySelectorAll(".p-tab").forEach(b => b.classList.toggle("active", b.dataset.mode === activeMode));
      renderAdmin();
      renderAll();
      showToast(`✓ Загружено периодов: ${count}`);
    } catch {
      showToast("Ошибка чтения Excel / CSV");
    }
  };
  reader.readAsArrayBuffer(file);
  e.target.value = "";
});

// Backup JSON
document.getElementById("btnExportBackup").addEventListener("click", () => {
  const payload = { periods, photos, notes, settings };
  const blob = new Blob([JSON.stringify(payload, null, 2)], { type: "application/json" });
  const a = document.createElement("a");
  a.href = URL.createObjectURL(blob);
  a.download = `doska_pocheta_backup_${new Date().toISOString().slice(0,10)}.json`;
  a.click();
  showToast("Резервная копия скачана");
});
document.getElementById("importBackupInput").addEventListener("change", (e) => {
  const file = e.target.files?.[0];
  if (!file) return;
  const reader = new FileReader();
  reader.onload = (ev) => {
    try {
      const data = JSON.parse(ev.target.result);
      if (Array.isArray(data.periods)) { periods = data.periods; saveJSON(KEY_DATA, periods); }
      if (data.photos) { photos = data.photos; saveJSON(KEY_PHOTOS, photos); }
      if (data.notes) { notes = data.notes; saveJSON(KEY_NOTES, notes); }
      if (data.settings) { settings = Object.assign({}, DEFAULT_SETTINGS, data.settings); saveJSON(KEY_SETTINGS, settings); }
      renderAdmin();
      renderAll();
      showToast("✓ Резервная копия восстановлена");
    } catch {
      showToast("Ошибка чтения JSON");
    }
  };
  reader.readAsText(file);
  e.target.value = "";
});

// Settings
document.getElementById("btnSaveSettings").addEventListener("click", () => {
  settings.siteTitle = document.getElementById("setSiteTitle").value.trim() || DEFAULT_SETTINGS.siteTitle;
  settings.siteSub = document.getElementById("setSiteSub").value.trim() || DEFAULT_SETTINGS.siteSub;
  settings.honorTitle = document.getElementById("setHonorTitle").value.trim() || DEFAULT_SETTINGS.honorTitle;
  settings.antiTitle = document.getElementById("setAntiTitle").value.trim() || DEFAULT_SETTINGS.antiTitle;
  settings.norm = Math.max(1, parseNum(document.getElementById("setNorm").value) || 62);
  settings.topCount = Math.max(1, Math.min(15, parseNum(document.getElementById("setTopCount").value) || 5));
  settings.minHrs = Math.max(0, parseNum(document.getElementById("setMinHrs").value) || 0);
  saveJSON(KEY_SETTINGS, settings);
  renderAll();
  showToast("Настройки сохранены");
});

document.getElementById("btnResetAll").addEventListener("click", () => {
  if (!confirm("Сбросить все периоды и настройки к исходным?")) return;
  periods = JSON.parse(JSON.stringify(SEED_PERIODS));
  settings = Object.assign({}, DEFAULT_SETTINGS);
  notes = {};
  saveJSON(KEY_DATA, periods);
  saveJSON(KEY_SETTINGS, settings);
  saveJSON(KEY_NOTES, notes);
  renderAdmin();
  renderAll();
  showToast("Данные сброшены");
});

renderAll();
</script>
</body>
</html>
