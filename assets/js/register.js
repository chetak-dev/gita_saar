(() => {
  'use strict';

  const form = document.querySelector('[data-register-form]');
  if (!form) return;

  const { t, getLang } = window.GitaSaar;
  const status = document.querySelector('[data-form-status]');
  const submitButton = form.querySelector('button[type="submit"]');
  const submitLabel = form.querySelector('[data-submit-label]');
  const success = document.querySelector('[data-success]');
  const successText = success.querySelector('[data-success-text]');
  const receipt = success.querySelector('[data-success-receipt]');
  const receiptNumber = success.querySelector('[data-success-number]');
  const receiptEmail = success.querySelector('[data-success-email]');
  const joinLink = success.querySelector('[data-success-join]');
  const manualNote = success.querySelector('[data-success-manual]');
  const demoNote = success.querySelector('[data-success-demo]');
  const anotherButton = success.querySelector('[data-register-another]');
  const countdown = success.querySelector('[data-countdown]');
  const countdownNumber = success.querySelector('[data-countdown-number]');

  // Keep in sync with EMAIL_PATTERN in apps-script/Code.gs.
  const EMAIL_PATTERN = /^[^\s@,;<>]+@[^\s@,;<>]+\.[^\s@,;<>]+$/;
  const PIN_PATTERN = /^[1-9]\d{5}$/;
  const WHATSAPP_GROUP_PATTERN = /^https:\/\/chat\.whatsapp\.com\/[A-Za-z0-9]+(\?[\w=&-]*)?$/;
  const REDIRECT_SECONDS = 5;
  const REQUEST_TIMEOUT_MS = 20000;
  const SHARED_FAMILY_FIELDS = ['address', 'city', 'pin', 'heardFrom'];
  const isLocalPreview = ['127.0.0.1', 'localhost'].includes(window.location.hostname);
  const endpoint = String((window.GITA_SAAR_CONFIG || {}).registrationEndpoint || '').trim();
  let countdownTimer = null;

  // Google Apps Script answers slowly after a pause, so wake it while the visitor fills in the form.
  if (endpoint) fetch(endpoint).catch(() => {});

  // Keep in sync with normalizePhone_ in apps-script/Code.gs.
  const normalizePhone = (raw) => {
    const text = String(raw || '').trim();
    const digits = text.replace(/\D/g, '');
    if (text.startsWith('+') && !text.startsWith('+91')) {
      return /^\d{8,15}$/.test(digits) ? `+${digits}` : '';
    }
    let local = digits;
    if (local.length === 12 && local.startsWith('91')) local = local.slice(2);
    else if (local.length === 11 && local.startsWith('0')) local = local.slice(1);
    return /^[6-9]\d{9}$/.test(local) ? `+91${local}` : '';
  };

  const value = (name) => String(form.elements[name].value || '').trim();

  const rules = {
    name: () => (value('name').length >= 2 ? null : 'err.name'),
    gender: () => (value('gender') ? null : 'err.choose'),
    ageGroup: () => (value('ageGroup') ? null : 'err.choose'),
    occupation: () => (value('occupation') ? null : 'err.choose'),
    phone: () => (normalizePhone(value('phone')) ? null : 'err.phone'),
    email: () => (EMAIL_PATTERN.test(value('email')) ? null : 'err.email'),
    address: () => (value('address').length >= 3 ? null : 'err.required'),
    city: () => (value('city').length >= 2 ? null : 'err.required'),
    pin: () => (!value('pin') || PIN_PATTERN.test(value('pin')) ? null : 'err.pin'),
  };

  const serverErrorKeys = {
    name: 'err.name',
    phone: 'err.phone',
    email: 'err.email',
    pin: 'err.pin',
    address: 'err.required',
    city: 'err.required',
    gender: 'err.choose',
    ageGroup: 'err.choose',
    occupation: 'err.choose',
    heardFrom: 'err.choose',
  };

  const setText = (el, key) => {
    el.dataset.i18n = key;
    el.textContent = t(key);
  };

  const setError = (name, key) => {
    const message = document.getElementById(`e-${name}`);
    form.querySelectorAll(`[name="${name}"]`).forEach((control) => {
      if (key) control.setAttribute('aria-invalid', 'true');
      else control.removeAttribute('aria-invalid');
    });
    message.closest('.field').classList.toggle('is-invalid', Boolean(key));
    message.hidden = !key;
    if (key) {
      setText(message, key);
    } else {
      delete message.dataset.i18n;
      message.textContent = '';
    }
  };

  const validateField = (name) => {
    const key = rules[name]();
    setError(name, key);
    return !key;
  };

  const showStatus = (key) => {
    setText(status, key);
    status.hidden = false;
  };

  const clearStatus = () => {
    delete status.dataset.i18n;
    status.textContent = '';
    status.hidden = true;
  };

  const setBusy = (busy) => {
    form.setAttribute('aria-busy', String(busy));
    submitButton.disabled = busy;
    setText(submitLabel, busy ? 'reg.submitting' : 'reg.submit');
  };

  const collect = () => ({
    name: value('name'),
    gender: value('gender'),
    ageGroup: value('ageGroup'),
    occupation: value('occupation'),
    phone: normalizePhone(value('phone')),
    email: value('email'),
    address: value('address'),
    city: value('city'),
    pin: value('pin'),
    heardFrom: value('heardFrom'),
    lang: getLang(),
    website: form.elements.website.value,
  });

  const send = async (payload) => {
    if (!endpoint) {
      // Without a connected Google Sheet, only local previews pretend to succeed.
      return isLocalPreview ? { ok: true, demo: true, whatsappUrl: null } : { ok: false, error: 'unavailable' };
    }
    const controller = new AbortController();
    const timer = window.setTimeout(() => controller.abort(), REQUEST_TIMEOUT_MS);
    try {
      const response = await fetch(endpoint, {
        method: 'POST',
        body: new URLSearchParams(payload),
        signal: controller.signal,
      });
      if (!response.ok) throw new Error(`HTTP ${response.status}`);
      return await response.json();
    } finally {
      window.clearTimeout(timer);
    }
  };

  const replayAnimation = (el, className) => {
    el.classList.remove(className);
    void el.offsetWidth; // force a reflow so the CSS animation starts again
    el.classList.add(className);
  };

  const startCountdown = (url) => {
    let remaining = REDIRECT_SECONDS;
    countdownNumber.textContent = String(remaining);
    countdown.style.setProperty('--countdown-duration', `${REDIRECT_SECONDS}s`);
    countdown.hidden = false;
    replayAnimation(countdown, 'is-running');
    countdownTimer = window.setInterval(() => {
      remaining -= 1;
      if (remaining <= 0) {
        window.clearInterval(countdownTimer);
        countdown.hidden = true;
        window.location.assign(url);
        return;
      }
      countdownNumber.textContent = String(remaining);
      replayAnimation(countdownNumber, 'is-ticking');
    }, 1000);
  };

  const showSuccess = (result) => {
    const url = typeof result.whatsappUrl === 'string' && WHATSAPP_GROUP_PATTERN.test(result.whatsappUrl)
      ? result.whatsappUrl
      : null;
    form.hidden = true;
    success.hidden = false;
    setText(successText, url ? 'ok.text' : 'ok.noLink');
    receipt.hidden = !result.registrationNo;
    receiptNumber.textContent = result.registrationNo || '';
    receiptEmail.textContent = value('email');
    joinLink.hidden = !url;
    manualNote.hidden = !url;
    demoNote.hidden = !result.demo;
    countdown.hidden = true;
    if (url) {
      joinLink.href = url;
      startCountdown(url);
    }
    success.scrollIntoView({ block: 'start' });
    success.focus({ preventScroll: true });
  };

  const handleResult = (result) => {
    if (result && result.ok) {
      showSuccess(result);
      return;
    }
    if (result && result.error === 'duplicate' && ['phone', 'email'].includes(result.field)) {
      setError(result.field, result.field === 'phone' ? 'err.phoneTaken' : 'err.emailTaken');
      showStatus('err.duplicate');
      form.querySelector(`[name="${result.field}"]`).focus();
      return;
    }
    if (result && result.error === 'validation' && Array.isArray(result.fields)) {
      const fields = result.fields.filter((name) => serverErrorKeys[name]);
      fields.forEach((name) => setError(name, serverErrorKeys[name]));
      showStatus('err.summary');
      if (fields.length) form.querySelector(`[name="${fields[0]}"]`).focus();
      return;
    }
    const errorKeys = { closed: 'err.closed', unavailable: 'err.unavailable' };
    showStatus(errorKeys[result && result.error] || 'err.network');
  };

  form.addEventListener('submit', async (event) => {
    event.preventDefault();
    if (form.getAttribute('aria-busy') === 'true') return;
    clearStatus();

    const invalid = Object.keys(rules).filter((name) => !validateField(name));
    if (invalid.length) {
      showStatus('err.summary');
      form.querySelector(`[name="${invalid[0]}"]`).focus();
      return;
    }

    setBusy(true);
    try {
      handleResult(await send(collect()));
    } catch (error) {
      console.error('Registration request failed', error);
      showStatus('err.network');
    } finally {
      setBusy(false);
    }
  });

  const revalidate = (event) => {
    const { name } = event.target;
    if (rules[name] && !document.getElementById(`e-${name}`).hidden) validateField(name);
  };
  form.addEventListener('input', revalidate);
  form.addEventListener('change', revalidate);

  anotherButton.addEventListener('click', () => {
    window.clearInterval(countdownTimer);
    countdown.hidden = true;
    const kept = Object.fromEntries(SHARED_FAMILY_FIELDS.map((name) => [name, form.elements[name].value]));
    form.reset();
    SHARED_FAMILY_FIELDS.forEach((name) => { form.elements[name].value = kept[name]; });
    Object.keys(rules).forEach((name) => setError(name, null));
    clearStatus();
    success.hidden = true;
    form.hidden = false;
    form.elements.name.focus();
  });
})();
