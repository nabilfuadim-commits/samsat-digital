document.addEventListener("DOMContentLoaded", () => {
  // 1. INISIALISASI LENIS (JIKA TERSEDIA)
  let lenis = null;
  if (typeof Lenis !== "undefined") {
    lenis = new Lenis({
      duration: 1.2,
      easing: (t) => Math.min(1, 1.001 - Math.pow(2, -10 * t)),
      smoothWheel: true,
    });

    if (typeof gsap !== "undefined" && typeof ScrollTrigger !== "undefined") {
      gsap.registerPlugin(ScrollTrigger);
      lenis.on("scroll", ScrollTrigger.update);
      gsap.ticker.add((time) => {
        lenis.raf(time * 1000);
      });
      gsap.ticker.lagSmoothing(0);
    } else {
      function raf(time) {
        lenis.raf(time);
        requestAnimationFrame(raf);
      }
      requestAnimationFrame(raf);
    }
  }

  // PERSIAPAN EFEK SUARA KLIK (AUDIO POOL - ANTI DELAY & ANTI HILANG)
  const jumlahPool = 5;
  const poolSuara = Array.from({ length: jumlahPool }, () => {
    const audio = new Audio("/static/audio/klik.wav");
    audio.preload = "auto";
    audio.volume = 0.7;
    return audio;
  });
  let indexSuara = 0;

  function putarSuaraKlik() {
    const audio = poolSuara[indexSuara];
    indexSuara = (indexSuara + 1) % jumlahPool;

    audio.currentTime = 0;
    audio.play().catch((err) => {
      console.error("Error audio:", err);
    });
  }

  // Bunyikan suara langsung saat tombol ditekan (lebih presisi daripada 'click')
  document.addEventListener("pointerdown", (e) => {
    const semuaTombol = e.target.closest(".btn, button, a[data-scroll]");
    if (semuaTombol) {
      putarSuaraKlik();
    }
  });

  // 2. FUNGSI GULIR HALUS (SMOOTH GLIDE) ANTI-TERLEMPAR
  function gulirHalusKe(targetSelector, durasiMs = 1200) {
    const targetEl = document.querySelector(targetSelector);
    if (!targetEl) return;

    const targetY =
      targetEl.getBoundingClientRect().top + window.pageYOffset - 28;

    // Jika Lenis aktif, gunakan Lenis
    if (lenis) {
      lenis.scrollTo(targetY, {
        duration: durasiMs / 1000,
        easing: (t) => 1 - Math.pow(1 - t, 4),
      });
      return;
    }

    // Cadangan 100% jalan walau tanpa internet/CDN (Custom Easing Curve)
    const startY = window.pageYOffset;
    const jarak = targetY - startY;
    let waktuMulai = null;

    function animasiScroll(waktuSekarang) {
      if (!waktuMulai) waktuMulai = waktuSekarang;
      const waktuBerjalan = waktuSekarang - waktuMulai;
      const progress = Math.min(waktuBerjalan / durasiMs, 1);

      // Kurva easeInOutCubic (awal pelan -> tengah meluncur -> akhir melambat lembut)
      const ease =
        progress < 0.5
          ? 4 * progress * progress * progress
          : 1 - Math.pow(-2 * progress + 2, 3) / 2;

      window.scrollTo(0, startY + jarak * ease);

      if (waktuBerjalan < durasiMs) {
        requestAnimationFrame(animasiScroll);
      }
    }

    requestAnimationFrame(animasiScroll);
  }

  // Tangkap klik pada tombol yang memakai data-scroll="..."
  document.addEventListener("click", (e) => {
    const tombolScroll = e.target.closest("[data-scroll]");
    if (!tombolScroll) return;

    const tujuan = tombolScroll.getAttribute("data-scroll");
    const halamanTujuan = tombolScroll.getAttribute("data-page");

    // Jika tombol berada di halaman lain (misal tombol "Daftar Kendaraan" di navbar saat buka /loket)
    if (halamanTujuan && halamanTujuan !== window.location.pathname) {
      window.location.href = `${halamanTujuan}?scroll=${encodeURIComponent(tujuan)}`;
      return;
    }

    e.preventDefault();
    gulirHalusKe(tujuan, 1200);
  });

  // Cek jika datang dari halaman lain membawa parameter ?scroll=#form-pendaftaran
  const urlParams = new URLSearchParams(window.location.search);
  const autoScrollTarget = urlParams.get("scroll");
  if (autoScrollTarget) {
    setTimeout(() => {
      gulirHalusKe(autoScrollTarget, 1200);
    }, 200);
  }

  // 3. GSAP + SCROLLTRIGGER: JUDUL MUNCUL PER KATA SAAT DI-SCROLL
  if (typeof gsap !== "undefined" && typeof ScrollTrigger !== "undefined") {
    gsap.registerPlugin(ScrollTrigger);

    document.querySelectorAll("h1, h2, .sub-title").forEach((judul) => {
      const teksAsli = judul.textContent.trim();
      const daftarKata = teksAsli.split(/\s+/);

      judul.innerHTML = daftarKata
        .map(
          (kata) =>
            `<span class="word-mask"><span class="word-item">${kata}</span></span>`
        )
        .join(" ");

      gsap.from(judul.querySelectorAll(".word-item"), {
        yPercent: 110,
        opacity: 0,
        duration: 0.65,
        stagger: 0.06,
        ease: "power3.out",
        scrollTrigger: {
          trigger: judul,
          start: "top 90%",
          toggleActions: "play none none none",
        },
      });
    });

    gsap.utils.toArray(".card").forEach((card) => {
      gsap.from(card, {
        y: 30,
        opacity: 0,
        duration: 0.6,
        ease: "power2.out",
        scrollTrigger: {
          trigger: card,
          start: "top 88%",
          toggleActions: "play none none none",
        },
      });
    });
  }

  // 4. MOTION: INTERAKSI TOMBOL
  if (window.Motion) {
    const { animate, hover, press } = window.Motion;
    hover(".btn", (el) => {
      animate(el, { scale: 1.03, y: -2 }, { duration: 0.2 });
      return () => animate(el, { scale: 1, y: 0 }, { duration: 0.2 });
    });
    press(".btn", (el) => {
      animate(el, { scale: 0.96 }, { duration: 0.1 });
      return () => animate(el, { scale: 1.03 }, { duration: 0.1 });
    });
  }
});
