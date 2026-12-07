(function () {
  let deferredPrompt = null;

  function getInstallButton() {
    return document.getElementById('pwa-install-button');
  }

  function showInstallButton() {
    const button = getInstallButton();
    if (button) {
      button.hidden = false;
    }
  }

  function hideInstallButton() {
    const button = getInstallButton();
    if (button) {
      button.hidden = true;
    }
  }

  window.addEventListener('beforeinstallprompt', event => {
    event.preventDefault();
    deferredPrompt = event;
    showInstallButton();
  });

  window.addEventListener('appinstalled', () => {
    deferredPrompt = null;
    hideInstallButton();
  });

  document.addEventListener('click', async event => {
    const button = event.target.closest('#pwa-install-button');
    if (!button || !deferredPrompt) {
      return;
    }

    hideInstallButton();
    deferredPrompt.prompt();

    try {
      await deferredPrompt.userChoice;
    } finally {
      deferredPrompt = null;
    }
  });

  if ('serviceWorker' in navigator) {
    window.addEventListener('load', () => {
      navigator.serviceWorker.register('service-worker.js').catch(() => { });
    });
  }
})();
