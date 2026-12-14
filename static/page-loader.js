// Loader pindah halaman: tampil saat klik tautan internal / submit form
// yang benar-benar menavigasi halaman ini. Tautan tab baru (_blank),
// unduhan, anchor, dan modal tidak memicu loader.
(function () {
    if (window.__pageLoaderBound) return;
    window.__pageLoaderBound = true;

    var hideTimer = null;

    function ensureLoader() {
        var el = document.getElementById('page-loader');
        if (el) return el;
        el = document.createElement('div');
        el.id = 'page-loader';
        el.className = 'page-loader no-print';
        el.setAttribute('aria-hidden', 'true');
        el.innerHTML = '<div class="page-loader-spinner" role="presentation"></div>' +
                       '<span class="page-loader-text">Memuat</span>';
        document.body.appendChild(el);
        return el;
    }

    function showLoader() {
        ensureLoader().classList.add('aktif');
        clearTimeout(hideTimer);
        // Pengaman: jangan sampai loader tertinggal bila navigasi dibatalkan
        hideTimer = setTimeout(hideLoader, 10000);
    }

    function hideLoader() {
        clearTimeout(hideTimer);
        var el = document.getElementById('page-loader');
        if (el) el.classList.remove('aktif');
    }

    // Kembali lewat back-forward cache: sembunyikan loader
    window.addEventListener('pageshow', hideLoader);

    document.addEventListener('click', function (e) {
        if (e.defaultPrevented || e.button !== 0 || e.metaKey || e.ctrlKey || e.shiftKey || e.altKey) return;
        var link = e.target.closest ? e.target.closest('a') : null;
        if (!link) return;
        var href = link.getAttribute('href');
        if (!href || href.charAt(0) === '#') return;
        if (link.target && link.target !== '_self') return;
        if (link.hasAttribute('download')) return;
        var url;
        try { url = new URL(link.href, window.location.href); } catch (err) { return; }
        if (url.origin !== window.location.origin) return;
        // Tujuan sama persis dengan halaman sekarang (anchor di halaman sendiri)
        if (url.pathname === window.location.pathname && url.search === window.location.search) return;
        showLoader();
    });

    document.addEventListener('submit', function (e) {
        var form = e.target;
        if (!(form instanceof HTMLFormElement)) return;
        if (form.hasAttribute('data-no-loader')) return;
        if (form.target && form.target !== '_self') return;
        var submitter = e.submitter;
        if (submitter && submitter.getAttribute && submitter.getAttribute('formtarget') === '_blank') return;
        showLoader();
    }, true);
})();
