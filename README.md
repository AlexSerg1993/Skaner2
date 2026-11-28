<!DOCTYPE html>
<html lang="ru">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <title>Сканер → Excel (QR + NFC)</title>

  <!-- Плагины через CDN (jsDelivr) -->
  <script src="https://cdn.jsdelivr.net/npm/dayjs@1.11.13/dayjs.min.js"></script>
  <script src="https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js"></script>
  <script src="https://cdn.jsdelivr.net/npm/sweetalert2@11"></script>
  <script src="https://cdn.jsdelivr.net/npm/html5-qrcode@2.3.8/html5-qrcode.min.js"></script>

  <style>
    /* ===== CSS-переменные ===== */
    :root {
      --bg: #f4f6fb;
      --card: #ffffff;
      --text: #1f2937;
      --muted: #6b7280;
      --accent: #4f6ef7;
      --accent-dark: #3a53d8;
      --danger: #ef4444;
      --success: #22c55e;
      --border: #e5e7eb;
      --radius: 16px;
      --shadow: 0 2px 12px rgba(31, 41, 55, 0.08);
    }

    * { box-sizing: border-box; margin: 0; padding: 0; }

    body {
      font-family: "Segoe UI", Roboto, "Helvetica Neue", Arial, sans-serif;
      background: var(--bg);
      color: var(--text);
      -webkit-font-smoothing: antialiased;
    }

    .app {
      max-width: 960px;
      margin: 0 auto;
      padding: 16px;
      display: grid;
      gap: 16px;
    }

    .card {
      background: var(--card);
      border-radius: var(--radius);
      box-shadow: var(--shadow);
      padding: 20px;
    }

    .card__title {
      font-size: 1.05rem;
      font-weight: 600;
      margin-bottom: 12px;
    }

    /* ===== Шапка ===== */
    .header {
      display: flex;
      flex-wrap: wrap;
      align-items: center;
      justify-content: space-between;
      gap: 8px;
    }
    .header__title { font-size: 1.4rem; font-weight: 700; }
    .header__stats { color: var(--muted); font-size: 0.9rem; }

    /* ===== Переключатель режимов QR / NFC ===== */
    .mode-switch {
      display: flex;
      gap: 8px;
      margin-bottom: 14px;
    }
    .mode-switch__btn {
      flex: 1;
      padding: 10px;
      border: 1px solid var(--border);
      border-radius: 10px;
      background: transparent;
      font-size: 0.95rem;
      font-weight: 600;
      color: var(--muted);
      cursor: pointer;
      transition: background 0.2s, color 0.2s, border-color 0.2s;
    }
    .mode-switch__btn--active {
      background: rgba(79, 110, 247, 0.1);
      border-color: var(--accent);
      color: var(--accent-dark);
    }

    /* ===== Формы ===== */
    .field { display: grid; gap: 6px; margin-bottom: 12px; }
    .field__label { font-size: 0.85rem; color: var(--muted); }
    .field__hint { font-size: 0.75rem; color: var(--muted); }

    .input, .search {
      width: 100%;
      padding: 10px 12px;
      border: 1px solid var(--border);
      border-radius: 10px;
      font-size: 1rem;
      transition: border-color 0.2s;
    }
    .input:focus, .search:focus { outline: none; border-color: var(--accent); }

    /* ===== Кнопки ===== */
    .btn {
      display: inline-flex;
      align-items: center;
      justify-content: center;
      gap: 6px;
      padding: 11px 18px;
      border: none;
      border-radius: 10px;
      font-size: 0.95rem;
      font-weight: 600;
      cursor: pointer;
      transition: background 0.2s, transform 0.1s;
    }
    .btn:active { transform: scale(0.98); }
    .btn--primary { background: var(--accent); color: #fff; }
    .btn--primary:hover { background: var(--accent-dark); }
    .btn--danger { background: var(--danger); color: #fff; }
    .btn--danger:hover { filter: brightness(0.92); }
    .btn--ghost { background: transparent; color: var(--accent); border: 1px solid var(--accent); }
    .btn--ghost:hover { background: rgba(79, 110, 247, 0.08); }
    .btn--small { padding: 6px 10px; font-size: 0.8rem; border-radius: 8px; }

    .actions {
      display: flex;
      flex-wrap: wrap;
      gap: 10px;
      margin-top: 12px;
    }

    /* ===== Зона сканирования QR ===== */
    .scanner__viewport {
      display: none;
      margin-top: 12px;
      border-radius: 12px;
      overflow: hidden;
      border: 1px solid var(--border);
    }
    .scanner__viewport--active { display: block; }
    #qr-reader video { border-radius: 12px; }

    /* ===== Индикатор сканирования NFC ===== */
    .nfc-status {
      display: none;
      align-items: center;
      gap: 10px;
      margin-top: 12px;
      padding: 12px 16px;
      background: rgba(79, 110, 247, 0.08);
      border: 1px dashed var(--accent);
      border-radius: 10px;
      font-size: 0.9rem;
      color: var(--accent-dark);
    }
    .nfc-status--active { display: flex; }
    .nfc-status__pulse {
      width: 12px;
      height: 12px;
      border-radius: 50%;
      background: var(--accent);
      animation: pulse 1.2s ease-in-out infinite;
      flex-shrink: 0;
    }
    @keyframes pulse {
      0%, 100% { opacity: 1; transform: scale(1); }
      50% { opacity: 0.4; transform: scale(0.8); }
    }

    /* ===== Таблица ===== */
    .table-wrap { overflow-x: auto; border-radius: 10px; border: 1px solid var(--border); }

    .table { width: 100%; border-collapse: collapse; font-size: 0.9rem; }
    .table thead th {
      position: sticky; top: 0;
      background: var(--card);
      text-align: left;
      padding: 10px 12px;
      border-bottom: 2px solid var(--border);
      white-space: nowrap;
      cursor: pointer;
      user-select: none;
    }
    .table thead th:hover { color: var(--accent); }
    .table tbody td { padding: 10px 12px; border-bottom: 1px solid var(--border); }
    .table tbody tr:hover { background: rgba(79, 110, 247, 0.05); }
    .table__text { max-width: 260px; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
    .table__badge {
      display: inline-block;
      padding: 2px 8px;
      border-radius: 999px;
      font-size: 0.72rem;
      font-weight: 600;
    }
    .table__badge--qr { background: rgba(79, 110, 247, 0.12); color: var(--accent-dark); }
    .table__badge--nfc { background: rgba(34, 197, 94, 0.14); color: #15803d; }

    .empty { text-align: center; color: var(--muted); padding: 24px; }

    /* ===== Пагинация ===== */
    .pagination {
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 10px;
      margin-top: 12px;
      font-size: 0.85rem;
      color: var(--muted);
    }
    .pagination__controls { display: flex; gap: 6px; }

    @media (max-width: 600px) {
      .card { padding: 16px; }
      .table__text { max-width: 130px; }
    }
  </style>
</head>
<body>
  <div class="app">

    <!-- Шапка приложения -->
    <div class="card header">
      <div class="header__title">Сканер → Excel</div>
      <div class="header__stats" id="statsLine">Сканирований: 0</div>
    </div>

    <!-- Настройки: серийный номер телефона -->
    <div class="card">
      <div class="card__title">Серийный номер телефона</div>
      <div class="field">
        <label class="field__label" for="serialInput">Серийный номер устройства</label>
        <input class="input" id="serialInput" placeholder="Например: 35918309XXXXXX или SN-0001">
        <span class="field__hint">Вводится один раз при первом запуске и сохраняется в памяти браузера. Здесь его можно изменить в любой момент.</span>
      </div>
      <button class="btn btn--primary" id="saveSerialBtn">Сохранить серийный номер</button>
    </div>

    <!-- Сканер: два режима -->
    <div class="card">
      <div class="card__title">Сканирование</div>

      <!-- Переключатель режима -->
      <div class="mode-switch">
        <button class="mode-switch__btn mode-switch__btn--active" id="modeQrBtn">📷 QR-код</button>
        <button class="mode-switch__btn" id="modeNfcBtn">📶 NFC-метка</button>
      </div>

      <!-- Режим QR: камера -->
      <div id="qrModeBlock">
        <div class="actions" style="margin-top:0">
          <button class="btn btn--primary" id="startScanBtn">📷 Начать сканирование</button>
          <button class="btn btn--ghost" id="stopScanBtn" hidden>⏹ Остановить</button>
        </div>
        <!-- Контейнер видеопотока камеры -->
        <div class="scanner__viewport" id="scannerViewport">
          <div id="qr-reader"></div>
        </div>
      </div>

      <!-- Режим NFC -->
      <div id="nfcModeBlock" hidden>
        <div class="actions" style="margin-top:0">
          <button class="btn btn--primary" id="startNfcBtn">📶 Начать сканирование</button>
          <button class="btn btn--ghost" id="stopNfcBtn" hidden>⏹ Остановить</button>
        </div>
        <div class="nfc-status" id="nfcStatus">
          <span class="nfc-status__pulse"></span>
          <span>Поднесите телефон к NFC-метке… (телефон должен быть разблокирован)</span>
        </div>
        <span class="field__hint" style="display:block;margin-top:8px">
          Web NFC работает в Chrome/Edge на Android по HTTPS или localhost. На iPhone — только ручной ввод.
        </span>
      </div>

      <div class="field" style="margin-top:16px">
        <label class="field__label" for="manualInput">Ручной ввод (если сканер недоступен)</label>
        <input class="input" id="manualInput" placeholder="Содержимое QR-кода или метки">
      </div>
      <button class="btn btn--ghost" id="addManualBtn">Добавить вручную</button>
    </div>

    <!-- Журнал сканирований -->
    <div class="card">
      <div class="card__title">Журнал сканирований</div>

      <input class="search" id="searchInput" placeholder="Поиск по журналу…">

      <div class="table-wrap" style="margin-top:12px">
        <table class="table">
          <thead>
            <tr>
              <th data-sort="num">№</th>
              <th>Тип</th>
              <th data-sort="text">Значение</th>
              <th data-sort="date">Дата</th>
              <th data-sort="date">Время</th>
              <th>Серийный номер</th>
              <th></th>
            </tr>
          </thead>
          <tbody id="tableBody"></tbody>
        </table>
      </div>

      <div class="pagination">
        <span id="pageInfo">—</span>
        <div class="pagination__controls">
          <button class="btn btn--ghost btn--small" id="prevPageBtn">←</button>
          <button class="btn btn--ghost btn--small" id="nextPageBtn">→</button>
        </div>
      </div>

      <div class="actions">
        <button class="btn btn--primary" id="exportBtn">📥 Экспорт в Excel</button>
        <button class="btn btn--danger" id="clearBtn">🗑 Очистить журнал</button>
      </div>
    </div>

  </div>

  <script>
    'use strict';

    /* ============================================================
       Состояние приложения (localStorage)
       ============================================================ */
    const STORAGE_KEY = 'scannerRecords';
    const SERIAL_KEY = 'scannerSerial';
    const MODE_KEY = 'scannerMode'; // последний выбранный режим: 'qr' | 'nfc'
    const PAGE_SIZE = 10;

    let records = [];          // все записи сканирования
    let currentPage = 1;
    let searchQuery = '';
    let sortField = 'createdAt';
    let sortDir = 'desc';
    let currentMode = 'qr';    // активный режим сканирования

    // QR
    let scanner = null;        // экземпляр Html5Qrcode
    let isQrScanning = false;
    let lastScannedText = '';  // защита от повторного срабатывания одной метки
    let lastScannedAt = 0;

    // NFC
    let ndefReader = null;     // экземпляр NDEFReader
    let nfcAbort = null;       // AbortController для остановки сканирования
    let isNfcScanning = false;
    let lastTagId = '';
    let lastTagAt = 0;

    /* ============================================================
       Утилиты
       ============================================================ */
    // Единый шаблон логирования ошибок в консоль
    function logError(error, context) {
      console.error('Ошибка: ', {
        code: error.code || error.name || 'UNKNOWN',
        message: error.message,
        stack: error.stack,
        timestamp: new Date().toISOString(),
        context: context || '—'
      });
    }

    // Тост-уведомления на базе SweetAlert2
    const Toast = Swal.mixin({
      toast: true,
      position: 'top-end',
      showConfirmButton: false,
      timer: 2500,
      timerProgressBar: true
    });

    function showToast(icon, title) {
      Toast.fire({ icon: icon, title: title });
    }

    // Экранирование HTML, чтобы содержимое кода не «сломало» разметку
    function escapeHtml(str) {
      return String(str)
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;');
    }

    /* ============================================================
       Загрузка и сохранение состояния
       ============================================================ */
    function loadState() {
      try {
        records = JSON.parse(localStorage.getItem(STORAGE_KEY) || '[]');
      } catch (e) {
        records = [];
        logError(e, 'Чтение localStorage');
      }
      document.getElementById('serialInput').value = localStorage.getItem(SERIAL_KEY) || '';
      currentMode = localStorage.getItem(MODE_KEY) === 'nfc' ? 'nfc' : 'qr';
    }

    function saveState() {
      try {
        localStorage.setItem(STORAGE_KEY, JSON.stringify(records));
      } catch (e) {
        logError(e, 'Запись в localStorage');
        showToast('error', 'Не удалось сохранить данные');
      }
    }

    function getSavedSerial() {
      return localStorage.getItem(SERIAL_KEY) || '';
    }

    /* ============================================================
       Серийный номер: валидация, сохранение, запрос при запуске
       ============================================================ */
    function validateSerial(value) {
      const v = value.trim();
      if (!v) return { ok: false, message: 'Введите серийный номер' };
      if (v.length < 4) {
        return { ok: false, message: 'Слишком короткий номер (минимум 4 символа)' };
      }
      if (v.length > 64) {
        return { ok: false, message: 'Слишком длинный номер (максимум 64 символа)' };
      }
      return { ok: true, value: v };
    }

    function saveSerial(value) {
      localStorage.setItem(SERIAL_KEY, value);
      document.getElementById('serialInput').value = value;
      showToast('success', 'Серийный номер сохранён: ' + value);
    }

    document.getElementById('saveSerialBtn').addEventListener('click', function () {
      const result = validateSerial(document.getElementById('serialInput').value);
      if (!result.ok) {
        showToast('warning', result.message);
        return;
      }
      saveSerial(result.value);
    });

    // Модальное окно при запуске: показывается, только если номер ещё не сохранён.
    // Отменить его нельзя — без номера приложение работать не будет.
    function askSerialOnStart() {
      if (getSavedSerial()) return; // уже сохранён — не спрашиваем
      Swal.fire({
        title: 'Серийный номер телефона',
        input: 'text',
        inputPlaceholder: 'Например: SN-0001',
        text: 'Введите серийный номер этого устройства. Он будет автоматически подставляться в каждую запись сканирования.',
        icon: 'info',
        allowOutsideClick: false,
        allowEscapeKey: false,
        confirmButtonText: 'Сохранить',
        inputValidator: function (value) {
          const res = validateSerial(value || '');
          return res.ok ? null : res.message;
        }
      }).then(function (res) {
        if (res.isConfirmed && res.value) {
          saveSerial(res.value.trim());
        } else {
          // На всякий случай (например, если окно закрыто системно) — спросим ещё раз
          askSerialOnStart();
        }
      });
    }

    /* ============================================================
       Переключение режимов QR / NFC
       ============================================================ */
    function setMode(mode) {
      // Перед сменой режима останавливаем активное сканирование
      if (isQrScanning) stopScan();
      if (isNfcScanning) stopNfcScan();

      currentMode = mode;
      localStorage.setItem(MODE_KEY, mode);

      document.getElementById('modeQrBtn').classList.toggle('mode-switch__btn--active', mode === 'qr');
      document.getElementById('modeNfcBtn').classList.toggle('mode-switch__btn--active', mode === 'nfc');
      document.getElementById('qrModeBlock').hidden = (mode !== 'qr');
      document.getElementById('nfcModeBlock').hidden = (mode !== 'nfc');
    }

    document.getElementById('modeQrBtn').addEventListener('click', function () { setMode('qr'); });
    document.getElementById('modeNfcBtn').addEventListener('click', function () { setMode('nfc'); });

    /* ============================================================
       Добавление записи сканирования
       ============================================================ */
    function addRecord(type, value, extra, source) {
      const serial = getSavedSerial();
      if (!serial) {
        askSerialOnStart();
        return;
      }

      // Проверка на дубликат по значению
      const isDuplicate = records.some(r => r.text === value);
      const doInsert = function () {
        const now = dayjs();
        records.push({
          id: Date.now() + '-' + Math.random().toString(36).slice(2, 7),
          type: type,                 // 'qr' | 'nfc'
          text: value,                // QR-содержимое или ID метки NFC
          extra: extra || '',         // для NFC: содержимое NDEF-записи
          createdAt: now.toISOString(), // полная отметка даты и времени
          serial: serial,
          source: source              // 'camera' | 'nfc' | 'manual'
        });
        saveState();
        currentPage = 1;
        renderAll();
        showToast('success', 'Записано: ' + (value.length > 24 ? value.slice(0, 24) + '…' : value));
      };

      if (isDuplicate) {
        Swal.fire({
          title: 'Такой код уже сканировался',
          text: 'Добавить запись ещё раз?',
          icon: 'question',
          showCancelButton: true,
          confirmButtonText: 'Добавить',
          cancelButtonText: 'Отмена'
        }).then(res => { if (res.isConfirmed) doInsert(); });
      } else {
        doInsert();
      }
    }

    /* ============================================================
       Режим QR: камера, запуск и остановка сканирования
       ============================================================ */
    function onScanSuccess(decodedText) {
      // Антидребезг: один и тот же код не пишем чаще, чем раз в 3 секунды
      const now = Date.now();
      if (decodedText === lastScannedText && now - lastScannedAt < 3000) return;
      lastScannedText = decodedText;
      lastScannedAt = now;
      addRecord('qr', decodedText, '', 'camera');
    }

    async function startScan() {
      if (!getSavedSerial()) {
        askSerialOnStart();
        return;
      }
      if (isQrScanning) return;

      // Предварительная проверка поддержки getUserMedia.
      // Если его нет — почти наверняка страница открыта не по HTTPS/localhost
      if (!navigator.mediaDevices || !navigator.mediaDevices.getUserMedia) {
        Swal.fire({
          icon: 'error',
          title: 'Камера недоступна',
          text: 'Страница открыта не по HTTPS/localhost либо браузер слишком старый. Запусти локальный сервер (например, python -m http.server 8080) и открой файл через http://localhost:8080.',
          confirmButtonText: 'Понятно'
        });
        return;
      }

      // Посмотрим, что браузер вообще видит из камер
      let devicesInfo = 'нет данных';
      try {
        const devices = await navigator.mediaDevices.enumerateDevices();
        const cams = devices.filter(d => d.kind === 'videoinput');
        devicesInfo = 'найдено камер: ' + cams.length +
          (cams[0] && cams[0].label ? ' («' + cams[0].label + '»)' : ' (названия скрыты до выдачи разрешения)');
      } catch (e) {
        logError(e, 'Перечисление устройств');
      }

      const setUiActive = function () {
        document.getElementById('scannerViewport').classList.add('scanner__viewport--active');
        document.getElementById('startScanBtn').hidden = true;
        document.getElementById('stopScanBtn').hidden = false;
      };
      const setUiIdle = function () {
        document.getElementById('scannerViewport').classList.remove('scanner__viewport--active');
        document.getElementById('startScanBtn').hidden = false;
        document.getElementById('stopScanBtn').hidden = true;
      };

      // Окно ошибки с полной информацией и кнопкой копирования
      const showCameraError = function (error) {
        logError(error, 'Запуск камеры');
        Swal.fire({
          icon: 'error',
          title: 'Проблема с камерой',
          html:
            '<div style="text-align:left;font-size:0.85rem;word-break:break-word">' +
            '<b>Имя ошибки:</b> ' + (error.name || '—') + '<br>' +
            '<b>Сообщение:</b> ' + (error.message || '—') + '<br>' +
            '<b>Устройства:</b> ' + devicesInfo +
            '</div>',
          confirmButtonText: 'Скопировать в буфер',
          showCancelButton: true,
          cancelButtonText: 'Закрыть'
        }).then(function (res) {
          if (res.isConfirmed) {
            const text = 'Ошибка камеры: ' + (error.name || '—') + ' | ' + (error.message || '—') + ' | ' + devicesInfo;
            if (navigator.clipboard && navigator.clipboard.writeText) {
              navigator.clipboard.writeText(text).then(
                function () { showToast('success', 'Скопировано в буфер'); },
                function () { showToast('info', 'Скопируйте текст вручную'); }
              );
            }
          }
        });
      };

      // Попытка 1: стандартный запуск html5-qrcode (задняя камера)
      try {
        scanner = new Html5Qrcode('qr-reader');
        isQrScanning = true;
        setUiActive();
        await scanner.start(
          { facingMode: 'environment' },
          { fps: 10, qrbox: { width: 250, height: 250 } },
          onScanSuccess,
          undefined
        );
        return; // успешно — выходим
      } catch (error) {
        isQrScanning = false;
        setUiIdle();
        logError(error, 'Запуск камеры (попытка 1)');
        // Если это явный отказ в доступе — сразу показываем причину, без второй попытки
        if (error.name === 'NotAllowedError') {
          showCameraError(error);
          return;
        }
      }

      // Попытка 2: сначала напрямую запрашиваем камеру через getUserMedia,
      // затем передаём конкретный deviceId в html5-qrcode
      try {
        const stream = await navigator.mediaDevices.getUserMedia({ video: true });
        stream.getTracks().forEach(t => t.stop()); // поток тут не нужен, только проверка доступа

        const devices = await navigator.mediaDevices.enumerateDevices();
        const cams = devices.filter(d => d.kind === 'videoinput');
        if (!cams.length) {
          showCameraError({ name: 'NotFoundError', message: 'Камеры не найдены в списке устройств' });
          return;
        }

        scanner = new Html5Qrcode('qr-reader');
        isQrScanning = true;
        setUiActive();
        await scanner.start(
          cams[cams.length - 1].deviceId, // последняя камера обычно задняя
          { fps: 10, qrbox: { width: 250, height: 250 } },
          onScanSuccess,
          undefined
        );
      } catch (error) {
        isQrScanning = false;
        setUiIdle();
        showCameraError(error);
      }
    }

    async function stopScan() {
      if (!isQrScanning || !scanner) return;
      try {
        await scanner.stop();
        scanner.clear();
      } catch (error) {
        logError(error, 'Остановка камеры');
      }
      isQrScanning = false;
      scanner = null;
      document.getElementById('scannerViewport').classList.remove('scanner__viewport--active');
      document.getElementById('startScanBtn').hidden = false;
      document.getElementById('stopScanBtn').hidden = true;
    }

    document.getElementById('startScanBtn').addEventListener('click', startScan);
    document.getElementById('stopScanBtn').addEventListener('click', stopScan);

    /* ============================================================
       Режим NFC: запуск и остановка сканирования (Web NFC / NDEFReader)
       ============================================================ */
    async function startNfcScan() {
      if (!getSavedSerial()) {
        askSerialOnStart();
        return;
      }
      if (isNfcScanning) return;

      // Проверка поддержки Web NFC
      if (!('NDEFReader' in window)) {
        Swal.fire({
          icon: 'error',
          title: 'NFC недоступен',
          html:
            '<div style="text-align:left;font-size:0.9rem">' +
            'Web NFC поддерживается только <b>Chrome/Edge на Android</b> и работает только по <b>HTTPS или localhost</b>.<br><br>' +
            'На iPhone и на компьютерах без NFC-ридера эта функция недоступна — используйте ручной ввод ниже или режим QR.' +
            '</div>',
          confirmButtonText: 'Понятно'
        });
        return;
      }

      try {
        ndefReader = new NDEFReader();
        nfcAbort = new AbortController();
        isNfcScanning = true;
        document.getElementById('nfcStatus').classList.add('nfc-status--active');
        document.getElementById('startNfcBtn').hidden = true;
        document.getElementById('stopNfcBtn').hidden = false;

        await ndefReader.scan({ signal: nfcAbort.signal });

        // Событие чтения метки
        ndefReader.addEventListener('reading', function (event) {
          // Извлекаем текстовые NDEF-записи, если они есть
          let content = '';
          if (event.message && event.message.records) {
            const texts = [];
            for (const record of event.message.records) {
              if (record.recordType === 'text') {
                const decoder = new TextDecoder(record.encoding || 'utf-8');
                texts.push(decoder.decode(record.data));
              } else if (record.recordType === 'url') {
                texts.push(record.data ? new TextDecoder().decode(record.data) : '');
              } else if (record.recordType === 'mime' || record.recordType === 'unknown') {
                // Пытаемся прочитать как текст на всякий случай
                try {
                  texts.push(new TextDecoder().decode(record.data));
                } catch (e) { /* бинарные данные пропускаем */ }
              }
            }
            content = texts.filter(Boolean).join(' | ');
          }

          // ID метки — серийник чипа NFC, читается даже у «пустых» меток
          const tagId = event.serialNumber || '';

          // Антидребезг: одна и та же метка не чаще, чем раз в 3 секунды
          const now = Date.now();
          if (tagId === lastTagId && now - lastTagAt < 3000) return;
          lastTagId = tagId;
          lastTagAt = now;

          addRecord('nfc', tagId || content || 'метка без ID', content, 'nfc');
        });

        // Событие ошибки чтения (метка неподдерживаемого типа и т. п.)
        ndefReader.addEventListener('readingerror', function () {
          showToast('error', 'Не удалось прочитать метку. Попробуйте поднести её ещё раз');
        });

        showToast('success', 'Сканирование NFC запущено — подносите метки');
      } catch (error) {
        isNfcScanning = false;
        nfcAbort = null;
        document.getElementById('nfcStatus').classList.remove('nfc-status--active');
        document.getElementById('startNfcBtn').hidden = false;
        document.getElementById('stopNfcBtn').hidden = true;
        logError(error, 'Запуск NFC');

        let hint;
        switch (error.name) {
          case 'NotAllowedError':
            hint = 'Доступ к NFC запрещён. Разреши NFC для этого сайта в настройках браузера и перезагрузи страницу.';
            break;
          case 'NotSupportedError':
            hint = 'Web NFC не поддерживается этим браузером или устройством. Нужен Chrome/Edge на Android по HTTPS.';
            break;
          case 'NotReadableError':
            hint = 'NFC-модуль занят другим приложением (например, Google Pay). Закрой его и попробуйте снова.';
            break;
          case 'AbortError':
            return; // пользователь нажал «Остановить» — это не ошибка
          default:
            hint = 'Не удалось запустить NFC: ' + (error.message || 'неизвестная ошибка');
        }
        Swal.fire({
          icon: 'error',
          title: 'Проблема с NFC',
          text: hint,
          confirmButtonText: 'Понятно'
        });
      }
    }

    async function stopNfcScan() {
      if (!isNfcScanning) return;
      try {
        if (nfcAbort) nfcAbort.abort();
      } catch (error) {
        logError(error, 'Остановка NFC');
      }
      isNfcScanning = false;
      ndefReader = null;
      nfcAbort = null;
      document.getElementById('nfcStatus').classList.remove('nfc-status--active');
      document.getElementById('startNfcBtn').hidden = false;
      document.getElementById('stopNfcBtn').hidden = true;
      showToast('info', 'Сканирование NFC остановлено');
    }

    document.getElementById('startNfcBtn').addEventListener('click', startNfcScan);
    document.getElementById('stopNfcBtn').addEventListener('click', stopNfcScan);

    // Ручной ввод
    document.getElementById('addManualBtn').addEventListener('click', function () {
      const input = document.getElementById('manualInput');
      const text = input.value.trim();
      if (!text) {
        showToast('warning', 'Введите содержимое QR-кода или метки');
        return;
      }
      addRecord(currentMode === 'nfc' ? 'nfc' : 'qr', text, '', 'manual');
      input.value = '';
    });

    /* ============================================================
       Таблица: поиск, сортировка, пагинация
       ============================================================ */
    function getFilteredRecords() {
      let list = records.slice();
      if (searchQuery) {
        const q = searchQuery.toLowerCase();
        list = list.filter(r =>
          (r.text || '').toLowerCase().includes(q) ||
          (r.extra || '').toLowerCase().includes(q) ||
          (r.serial || '').toLowerCase().includes(q)
        );
      }
      list.sort((a, b) => {
        let cmp = 0;
        if (sortField === 'createdAt') {
          cmp = new Date(a.createdAt) - new Date(b.createdAt);
        } else if (sortField === 'text') {
          cmp = (a.text || '').localeCompare(b.text || '', 'ru');
        }
        return sortDir === 'asc' ? cmp : -cmp;
      });
      return list;
    }

    function renderTable() {
      const list = getFilteredRecords();
      const totalPages = Math.max(1, Math.ceil(list.length / PAGE_SIZE));
      if (currentPage > totalPages) currentPage = totalPages;

      const startIdx = (currentPage - 1) * PAGE_SIZE;
      const pageItems = list.slice(startIdx, startIdx + PAGE_SIZE);
      const tbody = document.getElementById('tableBody');

      if (!pageItems.length) {
        tbody.innerHTML = '<tr><td colspan="7" class="empty">Записей пока нет — отсканируйте первый QR-код или NFC-метку</td></tr>';
      } else {
        tbody.innerHTML = pageItems.map(function (r) {
          const globalIdx = records.indexOf(r) + 1;
          const badge = r.type === 'nfc'
            ? '<span class="table__badge table__badge--nfc">NFC</span>'
            : '<span class="table__badge table__badge--qr">QR</span>';
          const valueTitle = r.type === 'nfc'
            ? 'ID метки: ' + (r.text || '—') + (r.extra ? ' | Содержимое: ' + r.extra : '')
            : r.text;
          return '<tr>' +
            '<td>' + globalIdx + '</td>' +
            '<td>' + badge + '</td>' +
            '<td class="table__text" title="' + escapeHtml(valueTitle) + '">' + escapeHtml(r.text) +
              (r.extra ? '<br><span style="color:var(--muted);font-size:0.78rem">' + escapeHtml(r.extra) + '</span>' : '') +
            '</td>' +
            '<td>' + dayjs(r.createdAt).format('DD.MM.YYYY') + '</td>' +
            '<td>' + dayjs(r.createdAt).format('HH:mm:ss') + '</td>' +
            '<td>' + escapeHtml(r.serial) + '</td>' +
            '<td><button class="btn btn--danger btn--small" data-delete="' + r.id + '">✕</button></td>' +
          '</tr>';
        }).join('');
      }

      document.getElementById('pageInfo').textContent =
        'Страница ' + currentPage + ' из ' + totalPages + ' · всего: ' + list.length;
    }

    function renderStats() {
      document.getElementById('statsLine').textContent = 'Сканирований: ' + records.length;
    }

    function renderAll() {
      renderStats();
      renderTable();
    }

    // Поиск
    document.getElementById('searchInput').addEventListener('input', function (e) {
      searchQuery = e.target.value.trim();
      currentPage = 1;
      renderTable();
    });

    // Сортировка по клику на заголовок
    document.querySelectorAll('.table thead th[data-sort]').forEach(function (th) {
      th.addEventListener('click', function () {
        const field = th.dataset.sort;
        if (sortField === field) {
          sortDir = sortDir === 'asc' ? 'desc' : 'asc';
        } else {
          sortField = field;
          sortDir = 'desc';
        }
        renderTable();
      });
    });

    // Пагинация
    document.getElementById('prevPageBtn').addEventListener('click', function () {
      if (currentPage > 1) { currentPage--; renderTable(); }
    });
    document.getElementById('nextPageBtn').addEventListener('click', function () {
      const totalPages = Math.max(1, Math.ceil(getFilteredRecords().length / PAGE_SIZE));
      if (currentPage < totalPages) { currentPage++; renderTable(); }
    });

    // Удаление одной записи (делегирование событий)
    document.getElementById('tableBody').addEventListener('click', function (e) {
      const btn = e.target.closest('[data-delete]');
      if (!btn) return;
      const id = btn.dataset.delete;
      records = records.filter(r => r.id !== id);
      saveState();
      renderAll();
      showToast('success', 'Запись удалена');
    });

    /* ============================================================
       Экспорт в Excel (SheetJS) с автоподбором ширины колонок
       ============================================================ */
    document.getElementById('exportBtn').addEventListener('click', function () {
      if (!records.length) {
        showToast('warning', 'Журнал пуст — нечего экспортировать');
        return;
      }
      try {
        const rows = records.map(function (r, idx) {
          return [
            idx + 1,
            r.type === 'nfc' ? 'NFC' : 'QR',
            r.text,
            r.extra || '',
            dayjs(r.createdAt).format('DD.MM.YYYY'),
            dayjs(r.createdAt).format('HH:mm:ss'),
            r.serial
          ];
        });

        const header = ['№', 'Тип', 'QR-код / ID метки', 'Содержимое NDEF', 'Дата сканирования', 'Время сканирования', 'Серийный номер телефона'];
        const ws = XLSX.utils.aoa_to_sheet([header, ...rows]);

        // Автоподбор ширины колонок по самой длинной строке в каждой
        const allRows = [header, ...rows];
        ws['!cols'] = header.map(function (_, colIdx) {
          const maxLen = Math.max(...allRows.map(row => String(row[colIdx] || '').length));
          return { wch: Math.min(Math.max(maxLen + 2, 8), 60) };
        });

        const wb = XLSX.utils.book_new();
        XLSX.utils.book_append_sheet(wb, ws, 'Сканирования');

        const fileName = 'scans_' + dayjs().format('YYYY-MM-DD_HH-mm') + '.xlsx';
        XLSX.writeFile(wb, fileName);
        showToast('success', 'Файл сохранён: ' + fileName);
      } catch (error) {
        logError(error, 'Экспорт в Excel');
        showToast('error', 'Ошибка экспорта в Excel');
      }
    });

    // Очистка журнала с подтверждением
    document.getElementById('clearBtn').addEventListener('click', function () {
      if (!records.length) {
        showToast('info', 'Журнал уже пуст');
        return;
      }
      Swal.fire({
        title: 'Очистить весь журнал?',
        text: 'Все записи будут удалены безвозвратно.',
        icon: 'warning',
        showCancelButton: true,
        confirmButtonText: 'Очистить',
        cancelButtonText: 'Отмена',
        confirmButtonColor: '#ef4444'
      }).then(function (res) {
        if (res.isConfirmed) {
          records = [];
          currentPage = 1;
          saveState();
          renderAll();
          showToast('success', 'Журнал очищен');
        }
      });
    });

    /* ============================================================
       Инициализация
       ============================================================ */
    loadState();
    setMode(currentMode); // восстановим последний выбранный режим
    renderAll();
    askSerialOnStart(); // при первом запуске попросит номер один раз
  </script>
</body>
</html>
