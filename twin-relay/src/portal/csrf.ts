// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

/** Native URL-encoded forms retain their no-JavaScript submission path. */
export function csrfInput(token: string | undefined): string {
  return token && /^[A-Za-z0-9_-]{43}$/.test(token) ? `<input type="hidden" name="_csrf" value="${token}">` : '';
}

/** Shared transport for Portal pages and old/new Console HTML served by the gateway. */
export function csrfBootstrap(token: string | undefined): string {
  if (!token || !/^[A-Za-z0-9_-]{43}$/.test(token)) return '';
  return `<script>
(() => {
  const token = ${JSON.stringify(token)};
  const unsafe = method => !['GET', 'HEAD', 'OPTIONS'].includes(method.toUpperCase());
  const covered = url => url.origin === location.origin && /^\\/portal(?:\\/|$)/i.test(url.pathname);
  const originalFetch = window.fetch.bind(window);
  // The gateway serves already-installed clients; a scoped transport adapter
  // avoids requiring every old Console bundle to learn a new cloud header.
  window.fetch = (input, init) => {
    const request = input instanceof Request ? input : null;
    const url = new URL(request ? request.url : String(input), document.baseURI);
    const method = init?.method ?? request?.method ?? 'GET';
    const credentials = init?.credentials ?? request?.credentials ?? 'same-origin';
    const headers = new Headers(init?.headers ?? request?.headers);
    // A FormData(form) proof belongs to native form submission, not API payloads.
    if (init?.body instanceof FormData || init?.body instanceof URLSearchParams) init.body.delete('_csrf');
    if (covered(url) && unsafe(method) && credentials !== 'omit') {
      headers.set('X-Twin-CSRF', token);
      // Never forward the token through an unexpected external redirect.
      return originalFetch(input, { ...init, headers, redirect: 'error' });
    }
    if (headers.has('X-Twin-CSRF')) {
      headers.delete('X-Twin-CSRF');
      return originalFetch(input, { ...init, headers });
    }
    return originalFetch(input, init);
  };
  // Covers native forms, dynamically-created forms, form.submit(), and
  // FormData(form). GET/external forms must never serialize a token into a URL.
  const submitters = new WeakMap();
  document.addEventListener('submit', event => {
    submitters.set(event.target, event.submitter);
  }, true);
  document.addEventListener('formdata', event => {
    const form = event.target;
    const button = submitters.get(form);
    const method = button?.getAttribute('formmethod') || form.method;
    const action = button?.getAttribute('formaction') || form.action;
    if (unsafe(method) && covered(new URL(action, document.baseURI))) event.formData.set('_csrf', token);
    else event.formData.delete('_csrf');
  });
})();
</script>`;
}
