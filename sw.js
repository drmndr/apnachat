self.addEventListener('fetch', function(event) {
  // Network-first strategy for live chat
  event.respondWith(fetch(event.request));
});
