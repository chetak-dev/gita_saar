(() => {
  'use strict';

  const STORAGE_KEY = 'gitaSaar.lang';
  const DEFAULT_LANG = 'en';
  const dictionaries = window.GITA_SAAR_I18N;
  const langButtons = document.querySelectorAll('[data-lang]');
  const header = document.querySelector('[data-header]');
  let currentLang = DEFAULT_LANG;

  const t = (key) => (dictionaries[currentLang] || {})[key] ?? dictionaries[DEFAULT_LANG][key] ?? key;

  const applyLanguage = (lang) => {
    currentLang = dictionaries[lang] ? lang : DEFAULT_LANG;
    document.documentElement.lang = currentLang;
    document.querySelectorAll('[data-i18n]').forEach((el) => {
      el.textContent = t(el.dataset.i18n);
    });
    document.querySelectorAll('[data-i18n-alt]').forEach((el) => {
      el.alt = t(el.dataset.i18nAlt);
    });
    document.querySelectorAll('[data-i18n-placeholder]').forEach((el) => {
      el.placeholder = t(el.dataset.i18nPlaceholder);
    });
    document.title = t(document.body.dataset.titleKey || 'meta.title');
    langButtons.forEach((btn) => {
      btn.setAttribute('aria-pressed', String(btn.dataset.lang === currentLang));
    });
  };

  window.GitaSaar = { t, getLang: () => currentLang };

  langButtons.forEach((btn) => {
    btn.addEventListener('click', () => {
      applyLanguage(btn.dataset.lang);
      try {
        localStorage.setItem(STORAGE_KEY, btn.dataset.lang);
      } catch {
        // Storage blocked by privacy settings: the choice just isn't remembered.
      }
    });
  });

  let savedLang = null;
  try {
    savedLang = localStorage.getItem(STORAGE_KEY);
  } catch {
    // Storage blocked by privacy settings: fall back to English.
  }
  if (savedLang && dictionaries[savedLang]) {
    applyLanguage(savedLang);
  } else {
    applyLanguage(DEFAULT_LANG);
  }

  const updateHeader = () => header.classList.toggle('is-scrolled', window.scrollY > 8);
  updateHeader();
  window.addEventListener('scroll', updateHeader, { passive: true });

  const revealItems = document.querySelectorAll(
    '.about-text, .about-visual, .sheet .section-head, .benefit-card, .org-card, .faq-head, .faq-item',
  );
  if ('IntersectionObserver' in window) {
    const observer = new IntersectionObserver((entries) => {
      entries.forEach((entry) => {
        if (!entry.isIntersecting) return;
        entry.target.classList.add('is-visible');
        observer.unobserve(entry.target);
      });
    }, { threshold: 0.15, rootMargin: '0px 0px -40px 0px' });
    revealItems.forEach((el) => {
      el.classList.add('reveal');
      observer.observe(el);
    });
  }
})();
