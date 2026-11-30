const serviceWorkerSupported = "serviceWorker" in navigator;

if (serviceWorkerSupported && window.isSecureContext) {
  let refreshing = false;
  navigator.serviceWorker.addEventListener("controllerchange", () => {
    if (refreshing) return;
    refreshing = true;
    window.location.reload();
  });

  window.addEventListener("load", async () => {
    try {
      const registration = await navigator.serviceWorker.register("./service-worker.js?v=1.2.0-r2", {
        scope: "./",
        updateViaCache: "none"
      });
      await registration.update();
    } catch (error) {
      console.warn("Offline-Unterstützung konnte nicht aktiviert werden.", error);
    }
  });
}
