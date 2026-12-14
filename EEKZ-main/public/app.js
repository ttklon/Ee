(() => {
  'use strict';

  const MiB = 1024 * 1024;
  const FINGERPRINT_SAMPLE_BYTES = 1024 * 1024;
  const MAX_RETRIES = 6;
  const elements = {
    serverState: document.querySelector('#serverState'),
    serverStateText: document.querySelector('#serverStateText'),
    capacityText: document.querySelector('#capacityText'),
    dropZone: document.querySelector('#dropZone'),
    fileInput: document.querySelector('#fileInput'),
    dropTitle: document.querySelector('#dropTitle'),
    fileSelected: document.querySelector('#fileSelected'),
    chunkSize: document.querySelector('#chunkSize'),
    parallelism: document.querySelector('#parallelism'),
    autoExtract: document.querySelector('#autoExtract'),
    startButton: document.querySelector('#startButton'),
    startButtonText: document.querySelector('#startButtonText'),
    pauseButton: document.querySelector('#pauseButton'),
    restartButton: document.querySelector('#restartButton'),
    resumeNote: document.querySelector('#resumeNote'),
    resumeText: document.querySelector('#resumeText'),
    progressPanel: document.querySelector('#progressPanel'),
    progressLabel: document.querySelector('#progressLabel'),
    progressDetail: document.querySelector('#progressDetail'),
    progressPercent: document.querySelector('#progressPercent'),
    progressBar: document.querySelector('#progressBar'),
    progressFill: document.querySelector('#progressFill'),
    bytesStat: document.querySelector('#bytesStat'),
    speedStat: document.querySelector('#speedStat'),
    chunksStat: document.querySelector('#chunksStat'),
    transferResult: document.querySelector('#transferResult'),
  };

  const state = {
    health: null,
    file: null,
    fingerprint: null,
    storageKey: null,
    session: null,
    serverStatus: null,
    completed: new Set(),
    liveBytes: new Map(),
    uploading: false,
    restartRequired: false,
    paused: false,
    pauseWaiters: [],
    extractRequestSent: false,
    saveTimer: null,
    lastSpeedAt: performance.now(),
    lastSpeedBytes: 0,
    speed: 0,
  };

  function formatBytes(input) {
    const bytes = Math.max(0, Number(input) || 0);
    if (bytes < 1024) return `${Math.round(bytes)} Б`;
    const units = ['КБ', 'МБ', 'ГБ', 'ТБ', 'ПБ'];
    let value = bytes / 1024;
    let unit = 0;
    while (value >= 1024 && unit < units.length - 1) {
      value /= 1024;
      unit += 1;
    }
    const digits = value >= 100 ? 0 : value >= 10 ? 1 : 2;
    return `${value.toFixed(digits)} ${units[unit]}`;
  }

  function formatRate(bytesPerSecond) {
    if (!Number.isFinite(bytesPerSecond) || bytesPerSecond < 1) return '—';
    return `${formatBytes(bytesPerSecond)}/с`;
  }

  function shortHash(value) {
    return value ? `${value.slice(0, 12)}…${value.slice(-8)}` : '—';
  }

  async function sha256Bytes(value) {
    const buffer = value instanceof ArrayBuffer ? value : value.buffer.slice(value.byteOffset, value.byteOffset + value.byteLength);
    const digest = await crypto.subtle.digest('SHA-256', buffer);
    return Array.from(new Uint8Array(digest), (byte) => byte.toString(16).padStart(2, '0')).join('');
  }

  async function sha256Blob(blob) {
    return sha256Bytes(await blob.arrayBuffer());
  }

  async function fingerprintFile(file) {
    const first = new Uint8Array(await file.slice(0, Math.min(FINGERPRINT_SAMPLE_BYTES, file.size)).arrayBuffer());
    const lastStart = Math.max(first.length, file.size - FINGERPRINT_SAMPLE_BYTES);
    const last = file.size > first.length
      ? new Uint8Array(await file.slice(lastStart, file.size).arrayBuffer())
      : new Uint8Array();
    const metadata = new TextEncoder().encode(`${file.name}\u0000${file.size}\u0000${file.lastModified}\u0000`);
    const sample = new Uint8Array(metadata.length + first.length + last.length);
    sample.set(metadata, 0);
    sample.set(first, metadata.length);
    sample.set(last, metadata.length + first.length);
    return sha256Bytes(sample);
  }

  function setServerState(online, text) {
    elements.serverState.classList.toggle('offline', !online);
    elements.serverStateText.textContent = text;
  }

  async function refreshHealth() {
    try {
      state.health = await api('/api/health');
      setServerState(true, 'Сервер готов');
      elements.capacityText.textContent = `Свободно ${formatBytes(state.health.freeBytes)}`;
      updateButton();
    } catch (error) {
      setServerState(false, 'Сервер недоступен');
      elements.capacityText.textContent = 'Нет связи с сервером';
      console.warn(error);
    }
  }

  async function api(url, options = {}) {
    const response = await fetch(url, { cache: 'no-store', ...options });
    let payload = {};
    try {
      payload = await response.json();
    } catch {
      payload = {};
    }
    if (!response.ok) {
      const error = new Error(payload.error || `Ошибка запроса (${response.status}).`);
      error.status = response.status;
      error.retryable = Boolean(payload.retryable);
      error.payload = payload;
      throw error;
    }
    return payload;
  }

  function storageRecord() {
    if (!state.session || !state.storageKey) return;
    const value = {
      id: state.session.id,
      fingerprint: state.fingerprint,
      name: state.file?.name || state.serverStatus?.name || '',
      size: state.file?.size ?? state.serverStatus?.size ?? 0,
      chunkSize: state.session.chunkSize,
      hashes: state.session.hashes,
      parallelism: Number(elements.parallelism.value) || 6,
      autoExtract: elements.autoExtract.checked,
    };
    try {
      localStorage.setItem(state.storageKey, JSON.stringify(value));
    } catch {
      // Server-side chunk manifests remain authoritative; local storage only speeds up resume.
    }
  }

  function queueStorageSave() {
    if (state.saveTimer) clearTimeout(state.saveTimer);
    state.saveTimer = setTimeout(() => {
      state.saveTimer = null;
      storageRecord();
    }, 700);
  }

  function setResult(lines, isError = false) {
    elements.transferResult.hidden = false;
    elements.transferResult.classList.toggle('error', isError);
    elements.transferResult.textContent = Array.isArray(lines) ? lines.join('\n') : String(lines);
  }

  function clearResult() {
    elements.transferResult.hidden = true;
    elements.transferResult.classList.remove('error');
    elements.transferResult.textContent = '';
  }

  function setProgress(percent, label, detail, options = {}) {
    elements.progressPanel.hidden = false;
    elements.progressPanel.classList.toggle('active', Boolean(options.active));
    elements.progressLabel.textContent = label;
    elements.progressDetail.textContent = detail;
    if (percent === null || !Number.isFinite(percent)) {
      elements.progressPercent.textContent = '…';
      elements.progressBar.setAttribute('aria-valuenow', '0');
      elements.progressFill.style.width = options.active ? '26%' : '0%';
    } else {
      const safePercent = Math.max(0, Math.min(100, percent));
      elements.progressPercent.textContent = `${Math.floor(safePercent)}%`;
      elements.progressBar.setAttribute('aria-valuenow', String(Math.floor(safePercent)));
      elements.progressFill.style.width = `${safePercent}%`;
    }
  }

  function estimateProgress(totalSize, completed, liveBytes, totalChunks) {
    let durableBytes = 0;
    for (const index of completed) {
      if (index >= 0 && state.session) {
        durableBytes += Math.min(state.session.chunkSize, totalSize - index * state.session.chunkSize);
      }
    }
    let activeBytes = 0;
    for (const value of liveBytes.values()) activeBytes += value;
    const currentBytes = Math.min(totalSize, durableBytes + activeBytes);
    const percent = totalSize === 0 ? 100 : (currentBytes / totalSize) * 100;
    return { currentBytes, durableBytes, percent, chunksDone: completed.size, totalChunks };
  }

  function renderLiveProgress() {
    if (!state.file || !state.session) return;
    const totalChunks = Math.ceil(state.file.size / state.session.chunkSize);
    const stats = estimateProgress(state.file.size, state.completed, state.liveBytes, totalChunks);
    const now = performance.now();
    const elapsed = (now - state.lastSpeedAt) / 1000;
    if (elapsed > 0.3) {
      const delta = stats.currentBytes - state.lastSpeedBytes;
      state.speed = delta >= 0 ? delta / elapsed : 0;
      state.lastSpeedAt = now;
      state.lastSpeedBytes = stats.currentBytes;
    }
    const label = state.paused ? 'Пауза после текущих частей' : 'Загрузка частей';
    const detail = `${state.file.name} · SHA‑256 проверяется на сервере`;
    setProgress(stats.percent, label, detail, { active: state.uploading && !state.paused });
    elements.bytesStat.textContent = `${formatBytes(stats.durableBytes)} подтверждено · ${formatBytes(state.file.size)} всего`;
    elements.speedStat.textContent = formatRate(state.speed);
    elements.chunksStat.textContent = `${stats.chunksDone} / ${totalChunks} частей`;
  }

  function renderServerStatus(status) {
    state.serverStatus = status;
    if (!status || !state.session) return;
    const totalChunks = Number(status.totalChunks) || 0;
    const currentBytes = Number(status.receivedBytes) || 0;
    const percent = status.size === 0 ? 100 : (currentBytes / status.size) * 100;
    elements.bytesStat.textContent = `${formatBytes(currentBytes)} подтверждено · ${formatBytes(status.size)} всего`;
    elements.speedStat.textContent = status.verification ? 'Проверка SHA‑256' : '—';
    elements.chunksStat.textContent = `${(status.uploadedChunks || []).length} / ${totalChunks} частей`;

    if (status.state === 'uploading') {
      const detail = status.error || `${status.name} · можно продолжить с сохранённого места`;
      setProgress(percent, status.error ? 'Нужен повтор' : 'Передача сохранена на сервере', detail, { active: false });
    } else if (status.state === 'verifying') {
      const verification = status.verification || { bytesRead: 0, totalBytes: status.size };
      const verifiedPercent = verification.totalBytes ? (verification.bytesRead / verification.totalBytes) * 100 : 100;
      setProgress(verifiedPercent, 'Проверяем собранный файл', 'Сервер сверяет содержимое после получения всех частей.', { active: true });
      elements.speedStat.textContent = `${formatBytes(verification.bytesRead)} проверено`;
    } else if (status.state === 'extracting') {
      renderExtractionProgress(status);
    } else if (status.state === 'extracted') {
      setProgress(100, 'Архив загружен и распакован', 'Проверка SHA‑256 и распаковка завершены.', { active: false });
      showSuccess(status);
    } else if (status.state === 'complete') {
      if (status.extraction?.status === 'extracting') renderExtractionProgress(status);
      else {
        setProgress(100, 'Файл полностью получен', 'Контрольная сумма SHA‑256 подтверждена.', { active: false });
        if (status.extraction?.status === 'error') {
          showExtractionError(status);
        } else if (status.extraction?.status === 'unsupported') {
          showUnsupported(status);
        } else if (status.extraction?.status === 'interrupted') {
          showExtractionError(status);
        } else {
          showSuccess(status);
        }
      }
    } else if (status.state === 'error') {
      setProgress(0, 'Передачу нужно начать заново', status.error || 'Не удалось восстановить временный файл.', { active: false });
      setResult(status.error || 'Сервер не смог восстановить эту передачу.', true);
    }
  }

  function renderExtractionProgress(status) {
    const extraction = status.extraction || {};
    const bytes = Number(extraction.bytesDone) || 0;
    const total = Number(extraction.totalBytes);
    const hasTotal = Number.isFinite(total) && total > 0;
    const percent = hasTotal ? (bytes / total) * 100 : null;
    const detail = hasTotal
      ? `${formatBytes(bytes)} из ${formatBytes(total)} распаковано`
      : `${Number(extraction.filesDone) || 0} файлов · ${formatBytes(bytes)} распаковано`;
    setProgress(percent, 'Распаковываем архив безопасно', detail, { active: true });
    elements.bytesStat.textContent = `Архив: ${formatBytes(status.size)}`;
    elements.speedStat.textContent = 'Распаковка';
    elements.chunksStat.textContent = `${Number(extraction.filesDone) || 0} файлов`;
  }

  function showSuccess(status) {
    const lines = [
      `Готово. Исходный архив: ${status.archivePath || 'data/uploads/received/'}`,
      `SHA‑256: ${status.sha256 || 'проверен по частям'}`,
    ];
    if (status.extractionPath) lines.push(`Распаковано в: ${status.extractionPath}`);
    else if (status.extraction?.status === 'complete') lines.push('Распаковка завершена.');
    setResult(lines, false);
  }

  function showUnsupported(status) {
    setResult([
      `Архив сохранён: ${status.archivePath || 'data/uploads/received/'}`,
      status.extraction?.message || 'Автоматическая распаковка поддерживает ZIP и TAR-семейство. Этот формат сохранён без распаковки.',
      `SHA‑256: ${status.sha256 || 'проверен'}`,
    ], false);
  }

  function showExtractionError(status) {
    setResult([
      `Архив сохранён: ${status.archivePath || 'data/uploads/received/'}`,
      `Не удалось распаковать: ${status.extraction?.message || 'неизвестная ошибка'}`,
      'Исходник не изменён. Можно повторить распаковку после освобождения места или сообщить об ошибке.',
    ], true);
  }

  function updateButton() {
    const ready = Boolean(state.file) && !state.uploading && Boolean(state.health) && !state.restartRequired;
    elements.startButton.disabled = !ready;
    if (state.uploading) {
      elements.startButtonText.textContent = 'Передача выполняется';
    } else if (state.serverStatus?.state === 'complete' || state.serverStatus?.state === 'extracted') {
      elements.startButtonText.textContent = state.serverStatus.state === 'extracted' ? 'Открыть результат' : 'Проверить / распаковать';
    } else if (state.session) {
      elements.startButtonText.textContent = 'Продолжить передачу';
    } else {
      elements.startButtonText.textContent = 'Начать загрузку';
    }
  }

  function showResumeNote(text) {
    elements.resumeNote.hidden = !text;
    if (text) elements.resumeText.textContent = text;
  }

  function resetSessionView() {
    state.session = null;
    state.serverStatus = null;
    state.restartRequired = false;
    elements.restartButton.hidden = true;
    state.completed = new Set();
    state.liveBytes = new Map();
    state.extractRequestSent = false;
    elements.resumeNote.hidden = true;
    elements.progressPanel.hidden = true;
    elements.chunkSize.disabled = false;
    clearResult();
    updateButton();
  }

  async function loadFile(file) {
    if (!file || state.uploading) return;
    state.file = file;
    state.fingerprint = null;
    resetSessionView();
    elements.dropTitle.textContent = 'Файл выбран';
    elements.fileSelected.hidden = false;
    elements.fileSelected.textContent = `${file.name} · ${formatBytes(file.size)}`;
    clearResult();
    setProgress(0, 'Готовим передачу', 'Считаем короткий отпечаток для безопасного возобновления.', { active: true });
    elements.bytesStat.textContent = `${formatBytes(0)} · ${formatBytes(file.size)} всего`;
    elements.speedStat.textContent = '—';
    elements.chunksStat.textContent = 'Ожидание';
    updateButton();

    try {
      state.fingerprint = await fingerprintFile(file);
      state.storageKey = `eekz-upload-${state.fingerprint}`;
      const raw = localStorage.getItem(state.storageKey);
      if (!raw) {
        setProgress(0, 'Готово к загрузке', 'Файл разобьётся на части, которые можно повторно отправить при обрыве.', { active: false });
        updateButton();
        return;
      }
      let saved;
      try { saved = JSON.parse(raw); } catch { saved = null; }
      if (!saved?.id) {
        localStorage.removeItem(state.storageKey);
        return;
      }
      const status = await api(`/api/uploads/${encodeURIComponent(saved.id)}`);
      if (status.fingerprint !== state.fingerprint || status.size !== file.size) {
        localStorage.removeItem(state.storageKey);
        setProgress(0, 'Готово к загрузке', 'Файл отличается от сохранённой передачи; начнём новую.', { active: false });
        updateButton();
        return;
      }
      if (status.state === 'error') {
        localStorage.removeItem(state.storageKey);
        setProgress(0, 'Готово к новой передаче', status.error || 'Старая передача недоступна.', { active: false });
        updateButton();
        return;
      }
      state.session = {
        id: saved.id,
        fingerprint: state.fingerprint,
        chunkSize: status.chunkSize,
        hashes: saved.hashes && typeof saved.hashes === 'object' ? saved.hashes : {},
      };
      state.serverStatus = status;
      state.completed = new Set((status.uploadedChunks || []).map(Number));
      elements.chunkSize.value = String(status.chunkSize);
      elements.chunkSize.disabled = true;
      if (saved.parallelism) elements.parallelism.value = String(saved.parallelism);
      if (typeof saved.autoExtract === 'boolean') elements.autoExtract.checked = saved.autoExtract;
      renderServerStatus(status);
      const sent = (status.uploadedChunks || []).length;
      if (status.state === 'uploading' || status.state === 'verifying') {
        showResumeNote(`Найдена передача: ${sent} из ${status.totalChunks} частей уже подтверждено сервером.`);
      } else if (status.state === 'extracting') {
        showResumeNote('Загрузка завершена; сервер продолжает распаковку.');
      } else {
        showResumeNote('Файл уже получен. Результат и контрольная сумма доступны ниже.');
      }
      queueStorageSave();
      updateButton();
    } catch (error) {
      if (error.status === 404) {
        if (state.storageKey) localStorage.removeItem(state.storageKey);
        setProgress(0, 'Готово к новой передаче', 'Сохранённая сессия уже недоступна; файл можно отправить заново.', { active: false });
      } else {
        setProgress(0, 'Не удалось проверить сессию', error.message, { active: false });
      }
      updateButton();
    }
  }

  function waitIfPaused() {
    if (!state.paused) return Promise.resolve();
    return new Promise((resolve) => state.pauseWaiters.push(resolve));
  }

  function resumeWorkers() {
    state.paused = false;
    for (const resolve of state.pauseWaiters.splice(0)) resolve();
    elements.pauseButton.textContent = 'Пауза';
    renderLiveProgress();
  }

  function pauseWorkers() {
    state.paused = true;
    elements.pauseButton.textContent = 'Продолжить';
    elements.progressLabel.textContent = 'Приостанавливаем после текущих частей';
    elements.progressPanel.classList.remove('active');
    renderLiveProgress();
  }

  function sendChunk(index, blob, digest, expectedBytes) {
    return new Promise((resolve, reject) => {
      const request = new XMLHttpRequest();
      request.open('PUT', `/api/uploads/${encodeURIComponent(state.session.id)}/chunks/${index}`);
      request.setRequestHeader('Content-Type', 'application/octet-stream');
      request.setRequestHeader('X-Chunk-SHA256', digest);
      request.timeout = 8 * 60 * 1000;
      request.upload.onprogress = (event) => {
        const loaded = Math.min(expectedBytes, event.loaded || 0);
        state.liveBytes.set(index, loaded);
        renderLiveProgress();
      };
      request.onload = () => {
        state.liveBytes.delete(index);
        renderLiveProgress();
        let payload = {};
        try { payload = JSON.parse(request.responseText); } catch { payload = {}; }
        if (request.status >= 200 && request.status < 300) {
          resolve(payload);
          return;
        }
        const error = new Error(payload.error || `Часть ${index + 1}: сервер ответил ${request.status}.`);
        error.status = request.status;
        error.retryable = Boolean(payload.retryable);
        reject(error);
      };
      request.onerror = () => {
        state.liveBytes.delete(index);
        renderLiveProgress();
        const error = new Error('Сетевой обрыв во время отправки части.');
        error.retryable = true;
        reject(error);
      };
      request.ontimeout = () => {
        state.liveBytes.delete(index);
        renderLiveProgress();
        const error = new Error('Истекло время ожидания части; попробуем отправить её снова.');
        error.retryable = true;
        reject(error);
      };
      request.onabort = () => {
        state.liveBytes.delete(index);
        renderLiveProgress();
        const error = new Error('Отправка части была прервана.');
        error.retryable = true;
        reject(error);
      };
      request.send(blob);
    });
  }

  async function uploadOneChunk(index) {
    const start = index * state.session.chunkSize;
    const end = Math.min(state.file.size, start + state.session.chunkSize);
    const blob = state.file.slice(start, end);
    const expectedBytes = end - start;
    let digest = state.session.hashes[String(index)];
    if (!digest) {
      digest = await sha256Blob(blob);
      state.session.hashes[String(index)] = digest;
      queueStorageSave();
    }

    for (let attempt = 0; attempt < MAX_RETRIES; attempt += 1) {
      await waitIfPaused();
      try {
        await sendChunk(index, blob, digest, expectedBytes);
        state.completed.add(index);
        state.liveBytes.delete(index);
        queueStorageSave();
        renderLiveProgress();
        return;
      } catch (error) {
        state.liveBytes.delete(index);
        renderLiveProgress();
        const retryable = error.retryable || error.status === 408 || error.status === 409 || error.status === 429 || error.status >= 500;
        if (!retryable || attempt === MAX_RETRIES - 1) {
          if (error.status === 413) {
            error.message = 'Сервер или прокси отклонил размер части (413). Сбросьте сессию, выберите меньший размер и начните заново.';
          }
          throw error;
        }
        const delay = Math.min(20_000, 700 * (2 ** attempt)) + Math.floor(Math.random() * 400);
        elements.progressDetail.textContent = `Повтор части ${index + 1} через ${Math.ceil(delay / 1000)} с. (${error.message})`;
        await new Promise((resolve) => setTimeout(resolve, delay));
      }
    }
  }

  async function verifyResumedChunks(status) {
    const hashes = status.chunkHashes || {};
    const indexes = Object.keys(hashes).map(Number).sort((a, b) => a - b);
    for (let i = 0; i < indexes.length; i += 1) {
      const index = indexes[i];
      const serverHash = hashes[String(index)];
      const localHash = state.session.hashes[String(index)];
      if (localHash && localHash !== serverHash) {
        throw new Error(`Часть ${index + 1} в сохранённой сессии не совпадает. Выберите исходный файл без изменений.`);
      }
      if (!localHash) {
        const start = index * state.session.chunkSize;
        const end = Math.min(state.file.size, start + state.session.chunkSize);
        const currentHash = await sha256Blob(state.file.slice(start, end));
        if (currentHash !== serverHash) {
          throw new Error(`Выбранный файл отличается от уже загруженной части ${index + 1}. Ничего не перезаписано.`);
        }
        state.session.hashes[String(index)] = currentHash;
      }
      state.completed.add(index);
      if (i % 24 === 0 || i === indexes.length - 1) {
        const percent = indexes.length ? ((i + 1) / indexes.length) * 100 : 100;
        setProgress(percent, 'Сверяем сохранённые части', `Проверено ${i + 1} из ${indexes.length} частей.`, { active: true });
      }
    }
    queueStorageSave();
  }

  async function runChunkWorkers() {
    const totalChunks = Math.ceil(state.file.size / state.session.chunkSize);
    const pending = [];
    for (let index = 0; index < totalChunks; index += 1) {
      if (!state.completed.has(index)) pending.push(index);
    }
    let next = 0;
    let failure = null;
    const worker = async () => {
      while (!failure) {
        await waitIfPaused();
        const slot = next;
        next += 1;
        if (slot >= pending.length) return;
        try {
          await uploadOneChunk(pending[slot]);
        } catch (error) {
          failure = error;
          return;
        }
      }
    };
    const concurrency = Math.max(1, Math.min(8, Number(elements.parallelism.value) || 6));
    await Promise.all(Array.from({ length: concurrency }, () => worker()));
    if (failure) throw failure;
    await waitIfPaused();
  }

  async function ensureSession() {
    if (state.session) return state.session;
    const selectedChunkSize = Number(elements.chunkSize.value);
    const created = await api('/api/uploads', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        name: state.file.name,
        size: state.file.size,
        chunkSize: selectedChunkSize,
        fingerprint: state.fingerprint,
      }),
    });
    state.session = {
      id: created.uploadId,
      fingerprint: state.fingerprint,
      chunkSize: created.chunkSize,
      hashes: {},
    };
    state.serverStatus = created;
    state.storageKey ||= `eekz-upload-${state.fingerprint}`;
    elements.chunkSize.disabled = true;
    storageRecord();
    return state.session;
  }

  async function pollToCompletion(autoExtract) {
    while (true) {
      const status = await api(`/api/uploads/${encodeURIComponent(state.session.id)}`);
      renderServerStatus(status);
      if (status.state === 'error') throw new Error(status.error || 'Сервер не смог завершить приём.');
      if (status.state === 'uploading') {
        if (status.error) throw new Error(status.error);
        throw new Error('Сервер не подтвердил завершение. Нажмите продолжить, чтобы повторить проверку.');
      }
      if (status.state === 'complete' && autoExtract && !state.extractRequestSent && !['unsupported', 'complete'].includes(status.extraction?.status)) {
        await api(`/api/uploads/${encodeURIComponent(state.session.id)}/extract`, {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: '{}',
        });
        state.extractRequestSent = true;
        continue;
      }
      const extracting = status.state === 'extracting' || status.extraction?.status === 'extracting';
      const verifying = status.state === 'verifying';
      if (!extracting && !verifying) return status;
      await new Promise((resolve) => setTimeout(resolve, 1100));
    }
  }

  async function startOrResume() {
    if (!state.file || state.uploading) return;
    state.uploading = true;
    state.paused = false;
    state.extractRequestSent = false;
    elements.pauseButton.hidden = false;
    elements.pauseButton.disabled = false;
    elements.pauseButton.textContent = 'Пауза';
    elements.fileInput.disabled = true;
    elements.chunkSize.disabled = Boolean(state.session);
    elements.parallelism.disabled = false;
    elements.autoExtract.disabled = false;
    clearResult();
    updateButton();
    state.lastSpeedAt = performance.now();
    state.lastSpeedBytes = 0;
    state.speed = 0;

    try {
      await ensureSession();
      let status = await api(`/api/uploads/${encodeURIComponent(state.session.id)}`);
      renderServerStatus(status);

      if (status.state === 'complete' || status.state === 'extracted' || status.state === 'extracting' || status.state === 'verifying') {
        if (status.state === 'verifying' || status.state === 'extracting') {
          status = await pollToCompletion(elements.autoExtract.checked);
        } else if (status.state === 'complete' && elements.autoExtract.checked && !['complete', 'unsupported'].includes(status.extraction?.status)) {
          await api(`/api/uploads/${encodeURIComponent(state.session.id)}/extract`, {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: '{}',
          });
          state.extractRequestSent = true;
          status = await pollToCompletion(true);
        }
        renderServerStatus(status);
        if (status.state === 'extracted' || status.state === 'complete') showSuccess(status);
        return;
      }

      if (status.state !== 'uploading') throw new Error(status.error || `Неожиданный статус передачи: ${status.state}.`);
      await verifyResumedChunks(status);
      renderLiveProgress();
      await runChunkWorkers();
      state.paused = false;
      elements.progressLabel.textContent = 'Все части подтверждены';
      elements.progressDetail.textContent = 'Запускаем финальную SHA‑256-проверку на сервере…';
      elements.progressPanel.classList.add('active');
      const autoExtract = elements.autoExtract.checked;
      await api(`/api/uploads/${encodeURIComponent(state.session.id)}/complete`, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ extract: autoExtract }),
      });
      state.extractRequestSent = autoExtract;
      status = await pollToCompletion(autoExtract);
      renderServerStatus(status);
      if (status.state === 'extracted' || status.state === 'complete') showSuccess(status);
      queueStorageSave();
    } catch (error) {
      const message = error.message || 'Не удалось завершить передачу.';
      setProgress(null, 'Передача приостановлена', message, { active: false });
      setResult([message, 'Подтверждённые части сохранены на сервере — нажмите «Продолжить передачу», чтобы возобновить.'], true);
      if (error.status === 413 && state.session) {
        state.restartRequired = true;
        elements.restartButton.hidden = false;
      }
      console.error(error);
    } finally {
      state.uploading = false;
      state.paused = false;
      state.liveBytes.clear();
      elements.pauseButton.hidden = true;
      elements.fileInput.disabled = false;
      elements.chunkSize.disabled = Boolean(state.session);
      elements.parallelism.disabled = false;
      elements.autoExtract.disabled = false;
      updateButton();
      if (state.serverStatus) renderServerStatus(state.serverStatus);
      if (state.saveTimer) {
        clearTimeout(state.saveTimer);
        state.saveTimer = null;
        storageRecord();
      }
    }
  }

  async function discardFailedSession() {
    if (!state.session || state.uploading) return;
    elements.restartButton.disabled = true;
    try {
      await api(`/api/uploads/${encodeURIComponent(state.session.id)}`, { method: 'DELETE' });
      if (state.storageKey) localStorage.removeItem(state.storageKey);
      state.session = null;
      state.serverStatus = null;
      state.completed = new Set();
      state.liveBytes = new Map();
      state.restartRequired = false;
      state.extractRequestSent = false;
      state.storageKey = state.fingerprint ? `eekz-upload-${state.fingerprint}` : null;
      elements.chunkSize.disabled = false;
      elements.restartButton.hidden = true;
      showResumeNote('');
      clearResult();
      setProgress(0, 'Выберите меньший размер части', 'Старая сессия удалена. Затем начните новую передачу.', { active: false });
      elements.bytesStat.textContent = `${formatBytes(0)} · ${formatBytes(state.file?.size || 0)} всего`;
      elements.speedStat.textContent = '—';
      elements.chunksStat.textContent = 'Ожидание';
      updateButton();
    } catch (error) {
      setResult([error.message, 'Дождитесь завершения текущей части и попробуйте сбросить сессию ещё раз.'], true);
    } finally {
      elements.restartButton.disabled = false;
    }
  }

  function onPauseClick() {
    if (!state.uploading) return;
    if (state.paused) resumeWorkers();
    else pauseWorkers();
  }

  elements.fileInput.addEventListener('change', (event) => {
    const [file] = event.target.files || [];
    if (file) void loadFile(file);
  });

  elements.dropZone.addEventListener('dragover', (event) => {
    event.preventDefault();
    elements.dropZone.classList.add('dragging');
  });
  elements.dropZone.addEventListener('dragleave', (event) => {
    if (!elements.dropZone.contains(event.relatedTarget)) elements.dropZone.classList.remove('dragging');
  });
  elements.dropZone.addEventListener('drop', (event) => {
    event.preventDefault();
    elements.dropZone.classList.remove('dragging');
    const [file] = event.dataTransfer?.files || [];
    if (file) {
      elements.fileInput.value = '';
      void loadFile(file);
    }
  });
  elements.startButton.addEventListener('click', () => void startOrResume());
  elements.pauseButton.addEventListener('click', onPauseClick);
  elements.restartButton.addEventListener('click', () => void discardFailedSession());
  elements.parallelism.addEventListener('change', queueStorageSave);
  elements.autoExtract.addEventListener('change', queueStorageSave);
  elements.chunkSize.addEventListener('change', updateButton);

  window.addEventListener('beforeunload', (event) => {
    if (state.uploading) {
      event.preventDefault();
      event.returnValue = '';
    }
  });

  void refreshHealth();
  setInterval(() => {
    if (!state.uploading) void refreshHealth();
  }, 30_000);
})();
