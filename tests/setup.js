'use strict';
// Makes `import ... from 'SmartGanttWebPartStrings'` work under Node by
// serving the en-us strings (an AMD module in the real build) from the require
// cache. Require this first in every test file.
const Module = require('module');
const fs = require('fs');
const path = require('path');

const STRINGS_REQUEST = 'SmartGanttWebPartStrings';
const stringsFile = path.join(__dirname, '..', 'src', 'webparts', 'smartGantt', 'loc', 'en-us.js');

let strings;
// eslint-disable-next-line no-new-func
new Function('define', fs.readFileSync(stringsFile, 'utf8'))((deps, factory) => { strings = factory(); });

const virtualPath = path.join(__dirname, '__strings__.js');
require.cache[virtualPath] = { id: virtualPath, filename: virtualPath, loaded: true, exports: strings, children: [], paths: [] };

const origResolve = Module._resolveFilename;
Module._resolveFilename = function (request, ...rest) {
  if (request === STRINGS_REQUEST) return virtualPath;
  return origResolve.call(this, request, ...rest);
};

module.exports = { strings, build: path.join(__dirname, '..', 'temp', 'test-build', 'webparts', 'smartGantt') };
