'use strict';
// Preload for every test process: redirects SPFx-only modules to local stubs.
const Module = require('module');
const path = require('path');

const stubs = {
  '@microsoft/sp-http': path.join(__dirname, 'stubs', 'sp-http.js'),
  '@microsoft/sp-webpart-base': path.join(__dirname, 'stubs', 'sp-webpart-base.js'),
  '@microsoft/sp-core-library': path.join(__dirname, 'stubs', 'sp-core-library.js'),
  '@microsoft/sp-property-pane': path.join(__dirname, 'stubs', 'sp-property-pane.js'),
  SmartOnboardingWebPartStrings: path.join(__dirname, 'stubs', 'strings.js'),
};
const original = Module._resolveFilename;
Module._resolveFilename = function (request, ...rest) {
  if (stubs[request]) return stubs[request];
  return original.call(this, request, ...rest);
};
