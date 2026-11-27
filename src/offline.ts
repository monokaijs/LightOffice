export type OfflineStatus = 'available' | 'preparing' | 'ready' | 'unavailable' | 'failed';

const workerUrl = new URL('../sw.js', document.baseURI);
let registration: Promise<ServiceWorkerRegistration> | undefined;

function requestWorker(): Promise<ServiceWorkerRegistration> {
  return registration ??= navigator.serviceWorker.register(workerUrl, { updateViaCache: 'none' })
    .then(() => navigator.serviceWorker.ready)
    .catch(error => {
      registration = undefined;
      throw error;
    });
}

async function send(action: 'status' | 'prepare'): Promise<boolean> {
  const worker = (await requestWorker()).active;
  if (!worker) return false;
  return new Promise((resolve, reject) => {
    const channel = new MessageChannel();
    const timeout = window.setTimeout(() => {
      channel.port1.close();
      reject(new Error('The offline setup timed out.'));
    }, 120_000);
    channel.port1.onmessage = ({ data }) => {
      window.clearTimeout(timeout);
      channel.port1.close();
      if (data.error) reject(new Error(data.error));
      else resolve(data.ready === true);
    };
    worker.postMessage({ action }, [channel.port2]);
  });
}

export async function offlineStatus(): Promise<OfflineStatus> {
  if (!isSecureContext || !('serviceWorker' in navigator)) return 'unavailable';
  return await send('status') ? 'ready' : 'available';
}

export async function prepareOffline(): Promise<void> {
  if (!await send('prepare')) throw new Error('The offline pack could not be verified.');
}
