// The timers of clock.js: rings with the id it was given, `ms` later.
self.onmessage = ({ data: { id, ms } }) => { setTimeout(() => self.postMessage(id), ms); };
