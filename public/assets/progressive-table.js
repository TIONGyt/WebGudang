/**
 * Shared progressive batch loader for large WebGudang tables.
 * Loads initial 50 rows on SSR, then progressively fetches remaining 50-row chunks
 * using requestAnimationFrame / idle yields so the page stays 100% responsive.
 */
(function (global) {
  function escHtml(v) {
    if (v === null || v === undefined) return '';
    return String(v)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&#39;');
  }

  function fmtNum(v) {
    var n = Number(v || 0);
    if (!isFinite(n)) return '0';
    return Math.round(n).toLocaleString('id-ID');
  }

  function fmtQty(v) {
    var n = Number(v || 0);
    if (!isFinite(n)) return '0';
    if (Math.abs(n - Math.round(n)) < 0.0005) {
      return Math.round(n).toLocaleString('id-ID');
    }
    return n.toLocaleString('id-ID', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
  }

  function initProgressiveTable(opts) {
    var tbody = document.querySelector(opts.tbodySelector);
    var statusEl = opts.statusSelector ? document.querySelector(opts.statusSelector) : null;
    if (!tbody) return;

    var loaded = Number(opts.initialCount || 0);
    var total = Number(opts.totalCount || 0);
    var batchSize = Number(opts.batchSize || 50);
    var chunkUrl = String(opts.chunkUrl || '');
    var renderRow = opts.renderRow;
    var onBatchAppended = typeof opts.onBatchAppended === 'function' ? opts.onBatchAppended : null;

    function updateStatus(stateText, done) {
      if (!statusEl) return;
      var pct = total > 0 ? Math.min(100, Math.round((loaded / total) * 100)) : 100;
      if (done) {
        statusEl.classList.add('is-done');
        statusEl.innerHTML =
          '<span class="chunk-status-text">' + escHtml(stateText) + '</span>';
      } else {
        statusEl.classList.remove('is-done');
        statusEl.innerHTML =
          '<span class="chunk-status-text">' + escHtml(stateText) + '</span>' +
          '<span class="chunk-progress-track"><span class="chunk-progress-fill" style="width:' + pct + '%"></span></span>';
      }
    }

    if (total <= loaded || !chunkUrl || typeof renderRow !== 'function') {
      if (statusEl && total > 0) {
        updateStatus('Semua ' + fmtNum(total) + ' baris telah dimuat.', true);
      }
      return;
    }

    var cancelled = false;
    window.addEventListener('beforeunload', function () { cancelled = true; });

    function fetchNext() {
      if (cancelled || loaded >= total) {
        updateStatus('Semua ' + fmtNum(loaded) + ' baris telah dimuat.', true);
        return;
      }

      updateStatus('Memuat bertahap: ' + fmtNum(loaded) + ' / ' + fmtNum(total) + ' baris...', false);

      var sep = chunkUrl.indexOf('?') >= 0 ? '&' : '?';
      var url = chunkUrl + sep + 'offset=' + encodeURIComponent(loaded) + '&limit=' + encodeURIComponent(batchSize);

      fetch(url, { credentials: 'same-origin', headers: { Accept: 'application/json' } })
        .then(function (r) {
          if (!r.ok) throw new Error('HTTP ' + r.status);
          return r.json();
        })
        .then(function (data) {
          if (cancelled) return;
          var rows = Array.isArray(data.rows) ? data.rows : [];
          if (typeof data.totalCount === 'number' && data.totalCount >= loaded) {
            total = data.totalCount;
          }
          if (!rows.length) {
            updateStatus('Semua ' + fmtNum(loaded) + ' baris telah dimuat.', true);
            return;
          }

          var htmlParts = [];
          for (var i = 0; i < rows.length; i++) {
            htmlParts.push(renderRow(rows[i], loaded + i));
          }
          tbody.insertAdjacentHTML('beforeend', htmlParts.join(''));
          loaded += rows.length;

          if (onBatchAppended) onBatchAppended(loaded, total);

          if (loaded < total && rows.length >= batchSize) {
            // Yield to browser paint so scrolling & clicks stay silky-smooth
            window.requestAnimationFrame(function () {
              setTimeout(fetchNext, 35);
            });
          } else {
            updateStatus('Semua ' + fmtNum(loaded) + ' baris telah dimuat.', true);
          }
        })
        .catch(function (err) {
          if (cancelled) return;
          updateStatus('Gagal memuat lanjutan (' + (err && err.message ? err.message : 'error') + '). ' + fmtNum(loaded) + ' baris tampil.', true);
        });
    }

    // Kick off background loading right after initial 50 rows paint
    window.requestAnimationFrame(function () {
      setTimeout(fetchNext, 50);
    });
  }

  global.WebGudangChunk = {
    init: initProgressiveTable,
    esc: escHtml,
    fmtNum: fmtNum,
    fmtQty: fmtQty,
  };
})(window);
