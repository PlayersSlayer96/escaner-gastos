/**
 * ESCÁNER DE GASTOS — service worker de la app instalable
 *
 * - Recibe lo que compartes desde otras apps (menú Compartir → Gastos) y abre la app con ?compartido=1.
 * - Guarda la pantalla para que abra aunque no haya internet (registrar gastos sí necesita conexión).
 * Las llamadas a Apps Script (script.google.com) no pasan por aquí.
 */

const VERSION = 'escaner-gastos-v1';
const BASICOS = ['./', './index.html', './manifest.webmanifest', './icono-192.png', './icono-512.png'];

self.addEventListener('install', evento => {
  evento.waitUntil(caches.open(VERSION).then(c => c.addAll(BASICOS)).then(() => self.skipWaiting()));
});

self.addEventListener('activate', evento => {
  evento.waitUntil(
    caches.keys()
      .then(nombres => Promise.all(nombres.filter(n => n !== VERSION && n !== 'compartidos').map(n => caches.delete(n))))
      .then(() => self.clients.claim())
  );
});

self.addEventListener('fetch', evento => {
  const url = new URL(evento.request.url);
  if (evento.request.method === 'POST' && url.pathname.endsWith('/compartir')) {
    evento.respondWith(recibirCompartido(evento.request));
    return;
  }
  if (evento.request.method !== 'GET' || url.origin !== self.location.origin) return;
  // Primero la red (así llegan las versiones nuevas); sin internet, lo guardado.
  evento.respondWith(
    fetch(evento.request)
      .then(respuesta => {
        if (respuesta.ok) {
          const copia = respuesta.clone();
          caches.open(VERSION).then(c => c.put(evento.request, copia));
        }
        return respuesta;
      })
      .catch(() => caches.match(evento.request, { ignoreSearch: true }).then(r => r || caches.match('./index.html')))
  );
});

async function recibirCompartido(pedido) {
  try {
    const datos = await pedido.formData();
    const archivo = datos.getAll('archivo').find(a => a && a.size);
    if (archivo) {
      const cache = await caches.open('compartidos');
      await cache.put('compartido', new Response(archivo, {
        headers: {
          'Content-Type': archivo.type || 'application/octet-stream',
          'X-Nombre': encodeURIComponent(archivo.name || 'compartido'),
        },
      }));
    }
  } catch (e) {
    // Si no llegó un archivo, la app avisa al abrirse.
  }
  return Response.redirect(new URL('./?compartido=1', self.registration.scope).href, 303);
}
