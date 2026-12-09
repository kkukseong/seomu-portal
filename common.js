// 서무업무 지원 포털 공통 유틸리티 (100% 브라우저 로컬 처리)
(function (global) {
  'use strict';

  global.hasUnsavedPortalData = false;

  global.addEventListener('beforeunload', function (e) {
    if (!global.hasUnsavedPortalData) return;
    e.preventDefault();
    e.returnValue = '';
  });

  const $ = (id) => document.getElementById(id);

  function setElDisplay(id, show, displayType = 'block') {
    const el = typeof id === 'string' ? $(id) : id;
    if (el) el.style.display = show ? displayType : 'none';
  }

  function escapeHtml(str) {
    return String(str ?? '').replace(/[&<>"']/g, (ch) => ({
      '&': '&amp;',
      '<': '&lt;',
      '>': '&gt;',
      '"': '&quot;',
      "'": '&#39;'
    }[ch]));
  }

  function triggerBlobDownload(blob, filename) {
    if (!blob || !filename) return;
    const url = URL.createObjectURL(blob);
    const link = document.createElement('a');
    link.href = url;
    link.download = filename;
    link.style.display = 'none';
    document.body.appendChild(link);
    link.click();
    setTimeout(() => {
      document.body.removeChild(link);
      URL.revokeObjectURL(url);
    }, 250);
  }

  async function copyTextToClipboard(text, btnEl, successMsg = '✅ 복사됨! Ctrl+V') {
    const payload = String(text ?? '');
    try {
      if (navigator.clipboard && navigator.clipboard.writeText) {
        await navigator.clipboard.writeText(payload);
      } else {
        throw new Error('NO_CLIPBOARD_API');
      }
    } catch {
      const ta = document.createElement('textarea');
      ta.value = payload;
      ta.style.position = 'fixed';
      ta.style.opacity = '0';
      document.body.appendChild(ta);
      ta.focus();
      ta.select();
      document.execCommand('copy');
      document.body.removeChild(ta);
    }

    if (btnEl) {
      const prevText = btnEl.textContent;
      btnEl.textContent = successMsg;
      btnEl.disabled = true;
      setTimeout(() => {
        btnEl.textContent = prevText;
        btnEl.disabled = false;
      }, 1800);
    }
  }

  function readExcelBuffer(buffer) {
    if (typeof XLSX === 'undefined') {
      throw new Error('엑셀 라이브러리(xlsx-js-style)가 아직 로드되지 않았습니다.');
    }
    const u8 = new Uint8Array(buffer);
    const isOle2 = u8.length >= 4 && u8[0] === 0xD0 && u8[1] === 0xCF && u8[2] === 0x11 && u8[3] === 0xE0;
    try {
      const wb = XLSX.read(u8, { type: 'array' });
      const sheets = {};
      wb.SheetNames.forEach((name) => {
        sheets[name] = XLSX.utils.sheet_to_json(wb.Sheets[name], { header: 1, defval: '' });
      });
      return sheets;
    } catch (err) {
      if (isOle2 || /password|encrypt/i.test(err?.message || '')) {
        throw new Error('ENCRYPTED_FILE');
      }
      throw err;
    }
  }

  function bindDropZone(boxId, inputId, onFile) {
    const box = $(boxId);
    const input = $(inputId);
    if (input) {
      input.addEventListener('change', function () {
        if (this.files && this.files[0]) {
          onFile(this.files[0]);
          this.value = '';
        }
      });
    }
    if (!box) return;
    ['dragenter', 'dragover'].forEach((ev) => {
      box.addEventListener(ev, (e) => {
        e.preventDefault();
        e.stopPropagation();
        box.classList.add('dragover');
      });
    });
    ['dragleave', 'drop'].forEach((ev) => {
      box.addEventListener(ev, (e) => {
        e.preventDefault();
        e.stopPropagation();
        box.classList.remove('dragover');
      });
    });
    box.addEventListener('drop', (e) => {
      const f = e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files[0];
      if (f) onFile(f);
    });
  }

  global.PortalCommon = {
    $,
    setElDisplay,
    escapeHtml,
    triggerBlobDownload,
    copyTextToClipboard,
    readExcelBuffer,
    bindDropZone
  };
  global.triggerBlobDownload = triggerBlobDownload;
})(window);
