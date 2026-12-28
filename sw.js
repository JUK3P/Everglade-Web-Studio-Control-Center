/* Everglade Web Studio - Control Center service worker
   Network first for same-origin files so updates are never stale. */

var CACHE_NAME = "ews-control-center-v1";
var SHELL = [
    "./",
    "./index.html",
    "./style.css",
    "./script.js",
    "./client-hub.html",
    "./client-hub.css",
    "./client-hub.js",
    "./revenue-tracker.html",
    "./revenue-tracker.css",
    "./revenue-tracker.js",
    "./manifest.webmanifest",
    "./icon-192.png",
    "./icon-512.png"
];

self.addEventListener("install", function (event) {
    event.waitUntil(
        caches.open(CACHE_NAME).then(function (cache) {
            return Promise.all(SHELL.map(function (url) {
                return cache.add(new Request(url, { cache: "reload" })).catch(function () {
                    /* One missing file must not stop the install. */
                });
            }));
        }).then(function () {
            return self.skipWaiting();
        })
    );
});

self.addEventListener("activate", function (event) {
    event.waitUntil(
        caches.keys().then(function (keys) {
            return Promise.all(keys.map(function (key) {
                if (key.indexOf("ews-control-center-") === 0 && key !== CACHE_NAME) {
                    return caches.delete(key);
                }
                return Promise.resolve();
            }));
        }).then(function () {
            return self.clients.claim();
        })
    );
});

self.addEventListener("fetch", function (event) {
    var request = event.request;
    if (!request || request.method !== "GET") return;

    var url;
    try {
        url = new URL(request.url);
    } catch (error) {
        return;
    }

    /* Never touch Firebase, fonts, or other external services. */
    if (url.origin !== self.location.origin) return;

    event.respondWith(
        fetch(request).then(function (response) {
            if (response && response.ok && response.type === "basic") {
                var copy = response.clone();
                caches.open(CACHE_NAME).then(function (cache) {
                    cache.put(request, copy);
                }).catch(function () { /* cache is optional */ });
            }
            return response;
        }).catch(function () {
            return caches.match(request, { ignoreSearch: true }).then(function (hit) {
                if (hit) return hit;
                if (request.mode === "navigate") {
                    return caches.match("./index.html").then(function (fallback) {
                        return fallback || new Response("You are offline. Connect to the internet and try again.", {
                            status: 503,
                            headers: { "Content-Type": "text/plain; charset=utf-8" }
                        });
                    });
                }
                return new Response("Offline", { status: 503 });
            });
        })
    );
});
