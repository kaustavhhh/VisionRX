'use strict';

const gulp = require('gulp');
const build = require('@microsoft/sp-build-web');

build.addSuppression(`Warning - [sass] The local CSS class 'ms-Grid' is not camelCase and will not be type-safe.`);
// Project still has a tslint config from older SPFx versions.
// Disable the legacy tslint task because rush-stack-compiler-4.x no longer supports it.
build.tslintCmd.enabled = false; build.lintCmd.enabled = false;

build.initialize(gulp);
