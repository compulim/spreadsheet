/**
 * Reports an error without throwing, like an error thrown by an event listener. Falls back to throwing it in a
 * microtask where `reportError()` is not available (e.g. Node.js).
 */
function reportErrorPolyfill(error: unknown): void {
  typeof globalThis.reportError === 'function'
    ? globalThis.reportError(error)
    : queueMicrotask(() => {
        throw error;
      });
}

export default reportErrorPolyfill;
