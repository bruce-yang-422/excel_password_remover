/**
 * PWA installation, Service Worker registration, offline cache verification,
 * and batch-safe update notifications.
 */

export function initPwaController({
  onOfflineStatusChange,
  onInstallStateChange,
  onUpdateReady,
  canReload,
}) {
  const serviceWorkers = navigator.serviceWorker;
  const standaloneMode = window.matchMedia('(display-mode: standalone)');
  let registration = null;
  let controller = serviceWorkers?.controller;
  let deferredInstallPrompt = null;
  let installedInSession = false;
  let reloadRequested = false;

  function updateInstallState() {
    onInstallStateChange({
      installed: installedInSession || standaloneMode.matches || navigator.standalone === true,
      canPrompt: typeof navigator.install === 'function' || Boolean(deferredInstallPrompt),
    });
  }

  function markInstalled() {
    installedInSession = true;
    deferredInstallPrompt = null;
    updateInstallState();
  }

  async function verifyCacheReady() {
    if (!serviceWorkers) {
      onOfflineStatusChange({
        ready: false,
        online: navigator.onLine,
        label: navigator.onLine ? '不支援離線快取' : '目前離線（未快取）',
      });
      return;
    }

    const active = serviceWorkers.controller || registration?.active;
    if (!active) {
      const preparing = !registration || registration.installing || registration.waiting;
      const label = preparing ? '正在準備離線資源…' : '離線資源不完整';
      onOfflineStatusChange({
        ready: false,
        online: navigator.onLine,
        label: navigator.onLine ? label : '目前離線（未快取）',
      });
      return;
    }

    try {
      const isCached = await new Promise((resolve) => {
        const channel = new MessageChannel();
        const finish = (ready) => {
          clearTimeout(timer);
          channel.port1.close();
          resolve(ready);
        };
        const timer = setTimeout(() => finish(false), 3000);
        channel.port1.onmessage = (event) => finish(Boolean(event.data?.ready));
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
          label: '離線資源不完整',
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
    if (reg.waiting && serviceWorkers.controller) {
      onUpdateReady();
    }

    function watchInstallation() {
      const installing = reg.installing;
      if (!installing) return;
      installing.addEventListener('statechange', () => {
        if (installing.state === 'installed' && serviceWorkers.controller) {
          onUpdateReady();
        } else if (installing.state === 'activated' || installing.state === 'redundant') {
          verifyCacheReady();
        }
      });
    }

    reg.addEventListener('updatefound', watchInstallation);
    watchInstallation();
  }

  async function start() {
    window.addEventListener('online', () => verifyCacheReady());
    window.addEventListener('offline', () => verifyCacheReady());

    window.addEventListener('beforeinstallprompt', (event) => {
      event.preventDefault();
      deferredInstallPrompt = event;
      updateInstallState();
    });
    window.addEventListener('appinstalled', markInstalled);
    standaloneMode.addEventListener('change', updateInstallState);
    updateInstallState();

    if (!serviceWorkers) {
      verifyCacheReady();
      return;
    }

    serviceWorkers.addEventListener('controllerchange', () => {
      const nextController = serviceWorkers.controller;
      const updated = controller && nextController && controller !== nextController;
      controller = nextController;
      if (reloadRequested && nextController) {
        reloadRequested = false;
        if (canReload()) {
          window.location.reload();
          return;
        }
      }
      if (updated) onUpdateReady();
      verifyCacheReady();
    });

    try {
      registration = await serviceWorkers.register('./sw.js', { scope: './' });
      monitorRegistration(registration);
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
    if (typeof navigator.install === 'function') {
      try {
        await navigator.install();
        markInstalled();
        return true;
      } catch (error) {
        if (error?.name === 'AbortError') return true;
      }
    }

    if (!deferredInstallPrompt) return false;
    const event = deferredInstallPrompt;
    deferredInstallPrompt = null;
    updateInstallState();
    try {
      const { outcome } = await event.prompt();
      if (outcome === 'accepted') markInstalled();
      return true;
    } catch {
      return false;
    }
  }

  function applyUpdate() {
    if (!canReload()) return;
    const waiting = registration?.waiting;
    if (waiting) {
      reloadRequested = true;
      waiting.postMessage({ type: 'SKIP_WAITING' });
    } else {
      window.location.reload();
    }
  }

  start();

  return {
    promptInstall,
    applyUpdate,
  };
}
