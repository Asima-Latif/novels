// Receives shared text and lets the app open without internet
self.addEventListener('fetch', e => {
  const url = new URL(e.request.url);
  if (e.request.method === 'POST' && url.pathname.endsWith('/share')) {
    e.respondWith(e.request.formData().then(f => {
      const text = f.get('text') || f.get('title') || f.get('url') || '';
      return Response.redirect('./#add=' + encodeURIComponent(text), 303);
    }));
    return;
  }
  if (e.request.method !== 'GET') return;
  e.respondWith(fetch(e.request).then(r => {
    const copy = r.clone();
    caches.open('reader').then(c => c.put(e.request, copy));
    return r;
  }).catch(() => caches.match(e.request)));
});
