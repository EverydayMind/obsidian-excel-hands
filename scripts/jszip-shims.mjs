import { createRequire } from 'node:module';
import { join } from 'node:path';

export function jszipShimsPlugin() {
  return {
    name: 'jszip-shims',
    setup(build) {
      build.onResolve({ filter: /^jszip$/ }, () => ({
        path: createRequire(join(build.initialOptions.absWorkingDir ?? process.cwd(), 'package.json')).resolve('jszip/lib/index.js'),
      }));
      // Avoid immediate's legacy script-injection fallback; Electron supports queueMicrotask.
      build.onLoad({ filter: /[\\/]node_modules[\\/]immediate[\\/]lib[\\/](?:index|browser)\.js$/ }, () => ({
        contents: 'module.exports = function immediate(task) { queueMicrotask(task); };', loader: 'js',
      }));
      // Avoid dynamic code and script injection in the legacy setImmediate polyfill.
      build.onLoad({ filter: /[\\/]node_modules[\\/]setimmediate[\\/]setImmediate\.js$/ }, () => ({
        contents: `if (typeof globalThis.setImmediate !== 'function') {
    globalThis.setImmediate = function (callback, ...args) { return setTimeout(function () { callback(...args); }, 0); };
}`, loader: 'js',
      }));
      // Excel Hands does not use Node stream output; disable JSZip's stream support.
      build.onLoad({ filter: /[\\/]node_modules[\\/]jszip[\\/]lib[\\/]readable-stream-browser\.js$/ }, () => ({
        contents: 'module.exports = {};', loader: 'js',
      }));
    },
  };
}
