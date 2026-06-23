window.informesMinedu = {
    toast: function (message, type) {
        type = type || 'info';
        const id = 'toast-' + Date.now();
        const colors = {
            success: 'text-bg-success',
            danger: 'text-bg-danger',
            warning: 'text-bg-warning',
            info: 'text-bg-primary'
        };
        const cls = colors[type] || colors.info;
        let container = document.getElementById('informes-toast-container');
        if (!container) {
            container = document.createElement('div');
            container.id = 'informes-toast-container';
            container.className = 'toast-container position-fixed bottom-0 end-0 p-3';
            container.style.zIndex = '1080';
            document.body.appendChild(container);
        }
        const html = `<div id="${id}" class="toast align-items-center ${cls} border-0" role="alert">
            <div class="d-flex"><div class="toast-body">${message}</div>
            <button type="button" class="btn-close btn-close-white me-2 m-auto" data-bs-dismiss="toast"></button></div></div>`;
        container.insertAdjacentHTML('beforeend', html);
        const el = document.getElementById(id);
        if (window.bootstrap && bootstrap.Toast) {
            const t = new bootstrap.Toast(el, { delay: 5000 });
            t.show();
            el.addEventListener('hidden.bs.toast', () => el.remove());
        } else {
            setTimeout(() => el?.remove(), 5000);
        }
    },

    getLocal: function (key) {
        try { return localStorage.getItem(key); } catch { return null; }
    },

    setLocal: function (key, value) {
        try { localStorage.setItem(key, value); } catch { }
    },

    getRecentFolders: function () {
        try {
            const raw = localStorage.getItem('minedu_recent_folders');
            return raw ? JSON.parse(raw) : [];
        } catch { return []; }
    },

    addRecentFolder: function (path) {
        if (!path) return;
        let list = window.informesMinedu.getRecentFolders();
        list = list.filter(p => p !== path);
        list.unshift(path);
        if (list.length > 8) list = list.slice(0, 8);
        try { localStorage.setItem('minedu_recent_folders', JSON.stringify(list)); } catch { }
    },

    saveDatosDraft: function (json) {
        window.informesMinedu.setLocal('minedu_datos_draft', json);
    },

    loadDatosDraft: function () {
        return window.informesMinedu.getLocal('minedu_datos_draft');
    },

    initPdfDragDrop: function (listId, dotNetRef) {
        const list = document.getElementById(listId);
        if (!list) return;
        let dragIdx = null;
        list.querySelectorAll('[data-pdf-idx]').forEach(el => {
            el.setAttribute('draggable', 'true');
            el.addEventListener('dragstart', e => {
                dragIdx = parseInt(el.getAttribute('data-pdf-idx'), 10);
                e.dataTransfer.effectAllowed = 'move';
            });
            el.addEventListener('dragover', e => {
                e.preventDefault();
                e.dataTransfer.dropEffect = 'move';
            });
            el.addEventListener('drop', e => {
                e.preventDefault();
                const dropIdx = parseInt(el.getAttribute('data-pdf-idx'), 10);
                if (dragIdx !== null && !isNaN(dropIdx) && dragIdx !== dropIdx) {
                    dotNetRef.invokeMethodAsync('OnPdfDragDrop', dragIdx, dropIdx);
                }
                dragIdx = null;
            });
        });
    },

    initShortcuts: function (dotNetRef) {
        if (window._mineduShortcutsBound) return;
        window._mineduShortcutsBound = true;
        document.addEventListener('keydown', function (e) {
            if (!dotNetRef) return;
            if (e.ctrlKey && (e.key === 's' || e.key === 'S')) {
                e.preventDefault();
                dotNetRef.invokeMethodAsync('OnAtajoGuardar');
            }
            if (e.key === 'F5') {
                e.preventDefault();
                dotNetRef.invokeMethodAsync('OnAtajoVerificar');
            }
        });
    }
};
