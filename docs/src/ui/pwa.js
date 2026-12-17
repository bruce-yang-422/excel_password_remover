/**
 * PWA installation, Service Worker registration, offline cache verification,
 * and batch-safe update notifications.
 */

export function initPwaController({
  onOfflineStatusChange,
  onUpdateReady,
}) {
  let registration = null;
  let waitingWorker = null;
  let deferredInstallPrompt = null;
  let reloading = false;

  async function verifyCacheReady() {
    if (!('serviceWorker' in navigator)) {
      onOfflineStatusChange({
        ready: false,
        online: navigator.onLine,
        label: navigator.onLine ? '不支援離線快取' : '目前離線（未快取）',
      });
      return;
    }

    try {
      const reg = await navigator.serviceWorker.ready;
      const active = reg.active;
      if (!active) {
        onOfflineStatusChange({
          ready: false,
          online: navigator.onLine,
          label: '正在準備離線資源…',
        });
        return;
      }

      const isCached = await new Promise((resolve) => {
        const channel = new MessageChannel();
        const timer = setTimeout(() => resolve(false), 3000);
        channel.port1.onmessage = (event) => {
          clearTimeout(timer);
          resolve(Boolean(event.data && event.data.ready));
        };
        active.postMessage({ type: 'CHECK_CACHE_READY' }, [channel.port2]);
      });

      if (isCached) {
        onOfflineStatusChange({
          ready: true,
          online: navigator.onLine,
          label: navigator.onLine ? '離線可用' : '離線模式（可用）',
        });
      } else {
        onOfflineStatusChange({
          ready: false,
          online: navigator.onLine,
          label: navigator.onLine ? '正在快取離線資源…' : '離線資源不完整',
        });
      }
    } catch {
      onOfflineStatusChange({
        ready: false,
        online: navigator.onLine,
        label: navigator.onLine ? '僅線上模式' : '目前離線',
      });
    }
  }

  function monitorRegistration(reg) {
    registration = reg;

    if (reg.waiting && navigator.serviceWorker.controller) {
      waitingWorker = reg.waiting;
      onUpdateReady(true);
    }

    reg.addEventListener('updatefound', () => {
      const installing = reg.installing;
      if (!installing) return;
      installing.addEventListener('statechange', () => {
        if (installing.state === 'installed') {
          if (navigator.serviceWorker.controller) {
            waitingWorker = installing;
            onUpdateReady(true);
          } else {
            verifyCacheReady();
          }
        } else if (installing.state === 'activated') {
          verifyCacheReady();
        }
      });
    });
  }

  async function start() {
    window.addEventListener('online', () => verifyCacheReady());
    window.addEventListener('offline', () => verifyCacheReady());

    window.addEventListener('beforeinstallprompt', (event) => {
      event.preventDefault();
      deferredInstallPrompt = event;
    });

    window.addEventListener('appinstalled', () => {
      deferredInstallPrompt = null;
    });

    if (!('serviceWorker' in navigator)) {
      verifyCacheReady();
      return;
    }

    navigator.serviceWorker.addEventListener('controllerchange', () => {
      if (reloading) return;
      reloading = true;
      window.location.reload();
    });

    try {
      const reg = await navigator.serviceWorker.register('./sw.js', { scope: './' });
      monitorRegistration(reg);
      await verifyCacheReady();
    } catch {
      onOfflineStatusChange({
        ready: false,
        online: navigator.onLine,
        label: navigator.onLine ? '僅線上模式' : '目前離線',
      });
    }
  }

  async function promptInstall() {
    try {
      if (typeof navigator.install === 'function') {
        await navigator.install();
        return true;
      }
      if (!deferredInstallPrompt) return false;
      const event = deferredInstallPrompt;
      deferredInstallPrompt = null;
      await event.prompt();
      return true;
    } catch {
      return false;
    }
  }

  function applyUpdate() {
    if (waitingWorker) {
      waitingWorker.postMessage({ type: 'SKIP_WAITING' });
    } else if (registration && registration.waiting) {
      registration.waiting.postMessage({ type: 'SKIP_WAITING' });
    } else {
      window.location.reload();
    }
  }

  start();

  return {
    promptInstall,
    applyUpdate,
    verifyCacheReady,
  };
}
