(function (root, factory) {
  if (typeof module === 'object' && module.exports) {
    module.exports = factory();
  } else {
    root.UlincAutoLogin = factory();
  }
})(typeof globalThis !== 'undefined' ? globalThis : this, function () {
  'use strict';

  /**
   * Runs inside the Ulinc <webview> document context (or a test DOM).
   * Inspects whether we are on /login, checks for server error banners,
   * and optionally fills & submits the Laravel login form while preserving _token.
   */
  function inspectAndLoginInDom(doc, loc, payload) {
    const pathname = String((loc && loc.pathname) || '').toLowerCase();
    const href = String((loc && loc.href) || '');
    const shouldSubmit = Boolean(payload && payload.shouldSubmit);
    const email = String((payload && payload.email) || '').trim();
    const code = String((payload && payload.code) || '');

    const emailInput =
      doc.querySelector('form[action*="login"] input[name="email"]') ||
      doc.querySelector('input[name="email"][type="email"]') ||
      doc.querySelector('input[name="email"]');
    const passwordInput =
      doc.querySelector('form[action*="login"] input[name="password"]') ||
      doc.querySelector('input[name="password"][type="password"]') ||
      doc.querySelector('input[name="password"]');

    const isLoginPath = pathname === '/login' || pathname.startsWith('/login/');
    const hasLoginForm = Boolean(emailInput && passwordInput);

    // Detect Laravel / Nginx "429 | Too Many Requests" rate-limit error screen
    const titleText = String(doc.title || '').trim();
    const bodySample =
      doc.body && typeof doc.body.textContent === 'string'
        ? doc.body.textContent.trim().replace(/\s+/g, ' ').slice(0, 240)
        : '';
    const isRateLimited =
      /\b429\b/.test(titleText) ||
      /too many requests/i.test(titleText) ||
      (!hasLoginForm && /\b429\b.*too many requests/i.test(bodySample)) ||
      (!hasLoginForm && /^too many requests$/i.test(bodySample));

    if (isRateLimited) {
      return {
        state: 'rate_limited',
        url: href,
        error: 'Ulinc rate limit (429 Too Many Requests) — auto-retrying after cooldown…'
      };
    }

    // Not on login page and no login form -> user is authenticated inside Ulinc
    if (!isLoginPath && !hasLoginForm) {
      return {
        state: 'authenticated',
        url: href,
        title: titleText
      };
    }

    // Check for any visible error message returned by Ulinc / Laravel
    const errorSelectors = [
      '.alert-danger',
      '.alert-error',
      '.alert',
      '.help-block',
      '.invalid-feedback',
      '.error-message',
      '.text-danger'
    ];
    let detectedError = '';
    for (const sel of errorSelectors) {
      const el = doc.querySelector(sel);
      if (el && el.textContent && el.textContent.trim()) {
        detectedError = el.textContent.trim().replace(/\s+/g, ' ').slice(0, 180);
        break;
      }
    }

    if (!hasLoginForm) {
      return {
        state: isLoginPath ? 'login_loading' : 'authenticated',
        url: href,
        error: detectedError
      };
    }

    // If we shouldn't auto-submit (e.g. previous attempt already ran or missing credentials)
    if (!shouldSubmit) {
      return {
        state: 'login_page',
        url: href,
        error: detectedError || 'Returned to login page — please verify Email & Code.'
      };
    }

    if (!email || !code) {
      return {
        state: 'missing_credentials',
        url: href,
        error: !email ? 'Missing email address' : 'Missing login code (password)'
      };
    }

    const form = emailInput.closest('form') || doc.querySelector('form[action*="login"]') || doc.querySelector('form');
    const csrfInput = form ? form.querySelector('input[name="_token"]') : null;

    // Set native input values so both vanilla forms and reactive listeners pick them up
    const setNativeValue = (input, value) => {
      const proto = Object.getPrototypeOf(input);
      const descriptor = proto ? Object.getOwnPropertyDescriptor(proto, 'value') : null;
      if (descriptor && typeof descriptor.set === 'function') {
        descriptor.set.call(input, value);
      } else {
        input.value = value;
      }
      if (typeof Event === 'function') {
        input.dispatchEvent(new Event('input', { bubbles: true }));
        input.dispatchEvent(new Event('change', { bubbles: true }));
      }
    };

    setNativeValue(emailInput, email);
    setNativeValue(passwordInput, code);

    const submitBtn =
      (form && form.querySelector('button.login[type="submit"]')) ||
      (form && form.querySelector('button[type="submit"], input[type="submit"]'));

    if (submitBtn && typeof submitBtn.click === 'function') {
      submitBtn.click();
    } else if (form && typeof form.submit === 'function') {
      form.submit();
    }

    return {
      state: 'submitted',
      url: href,
      hasCsrfToken: Boolean(csrfInput && csrfInput.value)
    };
  }

  /**
   * Builds a self-contained JS snippet string safe to pass to webview.executeJavaScript().
   */
  function buildWebviewLoginScript(payload) {
    const serializedFn = inspectAndLoginInDom.toString();
    const serializedPayload = JSON.stringify(payload || {});
    return `(${serializedFn})(document, window.location, ${serializedPayload});`;
  }

  /**
   * Inserts expanded snippet text into the currently focused (or last message) input inside Ulinc,
   * and returns whether direct insertion succeeded.
   */
  function insertTextInDom(doc, text) {
    const active = doc.activeElement;
    const target =
      (active &&
        (active.tagName === 'TEXTAREA' ||
          (active.tagName === 'INPUT' && /^(text|search|email|url)$/i.test(active.type || 'text')) ||
          active.isContentEditable) &&
        active) ||
      doc.querySelector('textarea:not([readonly]):not([disabled])') ||
      doc.querySelector('[contenteditable="true"]');

    if (!target) {
      return { inserted: false };
    }

    target.focus();
    if (target.isContentEditable) {
      if (doc.execCommand) {
        doc.execCommand('insertText', false, text);
      } else {
        target.textContent = (target.textContent || '') + text;
      }
      return { inserted: true, targetType: 'contenteditable' };
    }

    const start = typeof target.selectionStart === 'number' ? target.selectionStart : target.value.length;
    const end = typeof target.selectionEnd === 'number' ? target.selectionEnd : target.value.length;
    const before = target.value.slice(0, start);
    const after = target.value.slice(end);
    const nextValue = before + text + after;

    const proto = Object.getPrototypeOf(target);
    const descriptor = proto ? Object.getOwnPropertyDescriptor(proto, 'value') : null;
    if (descriptor && typeof descriptor.set === 'function') {
      descriptor.set.call(target, nextValue);
    } else {
      target.value = nextValue;
    }

    const cursor = start + text.length;
    if (typeof target.setSelectionRange === 'function') {
      target.setSelectionRange(cursor, cursor);
    }
    if (typeof Event === 'function') {
      target.dispatchEvent(new Event('input', { bubbles: true }));
      target.dispatchEvent(new Event('change', { bubbles: true }));
    }
    return { inserted: true, targetType: target.tagName.toLowerCase() };
  }

  function buildWebviewInsertScript(text) {
    const serializedFn = insertTextInDom.toString();
    return `(${serializedFn})(document, ${JSON.stringify(String(text || ''))});`;
  }

  /**
   * Optional lightweight slash-shortcut listener injected into Ulinc webviews
   * so typing `/cal` + Space/Tab expands built-in snippets natively right inside Ulinc messages.
   */
  function installSlashExpanderInDom(win, snippetsMap) {
    if (!win || !win.document) return false;
    win.__ulinkSnippetsMap = snippetsMap || {};
    if (win.__ulinkSlashInstalled) return true;
    win.__ulinkSlashInstalled = true;

    win.document.addEventListener(
      'keydown',
      function (e) {
        if (e.key !== ' ' && e.key !== 'Tab') return;
        const map = win.__ulinkSnippetsMap || {};
        const el = win.document.activeElement;
        if (!el) return;

        if (el.tagName === 'TEXTAREA' || (el.tagName === 'INPUT' && el.type === 'text')) {
          const pos = el.selectionStart;
          if (typeof pos !== 'number') return;
          const before = el.value.slice(0, pos);
          const match = before.match(/(?:^|\s)(\/[a-zA-Z0-9_-]{2,20})$/);
          if (!match) return;
          const shortcut = match[1].toLowerCase();
          const replacement = map[shortcut];
          if (!replacement) return;

          e.preventDefault();
          const tokenStart = pos - match[1].length;
          const nextVal = el.value.slice(0, tokenStart) + replacement + (e.key === ' ' ? ' ' : '') + el.value.slice(pos);
          el.value = nextVal;
          const nextPos = tokenStart + replacement.length + (e.key === ' ' ? 1 : 0);
          el.setSelectionRange(nextPos, nextPos);
          el.dispatchEvent(new Event('input', { bubbles: true }));
        }
      },
      true
    );
    return true;
  }

  function buildSlashExpanderScript(snippetsMap) {
    const serializedFn = installSlashExpanderInDom.toString();
    return `(${serializedFn})(window, ${JSON.stringify(snippetsMap || {})});`;
  }

  return {
    inspectAndLoginInDom,
    buildWebviewLoginScript,
    insertTextInDom,
    buildWebviewInsertScript,
    installSlashExpanderInDom,
    buildSlashExpanderScript
  };
});
