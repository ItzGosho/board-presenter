// The few things the PowerPoint library uses that Chrome 80-91 lacks.
function at(n) {
  n = Math.trunc(n) || 0;
  return this[n < 0 ? this.length + n : n];
}
for (const C of [Array, String, Object.getPrototypeOf(Int8Array)]) {
  if (!C.prototype.at) Object.defineProperty(C.prototype, 'at', { value: at, writable: true, configurable: true });
}
if (!String.prototype.replaceAll) {
  Object.defineProperty(String.prototype, 'replaceAll', {
    value(find, to) {
      if (find instanceof RegExp) return this.replace(find, to);
      const escaped = String(find).replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
      return this.replace(new RegExp(escaped, 'g'), to);
    },
    writable: true, configurable: true,
  });
}
if (typeof Element !== 'undefined') {
  for (const C of [Element, Document, DocumentFragment]) {
    if (!C.prototype.replaceChildren) {
      C.prototype.replaceChildren = function (...nodes) {
        while (this.firstChild) this.removeChild(this.firstChild);
        this.append(...nodes);
      };
    }
  }
}
