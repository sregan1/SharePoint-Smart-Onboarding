'use strict';

const build = require('@microsoft/sp-build-web');

build.addSuppression(/Warning - sass/);

build.initialize(require('gulp'));
