'use strict';

var fs = require('fs'),
    os = require('os'),
    path = require('path'),
    excelParser = require('../excelParser.js'),
    regression = {};

regression.sheetNameIsNotRunByTheShell = function(test) {
  var marker = path.join(os.tmpdir(), 'excel-parser-marker-' + process.pid);
  excelParser.parse({
    inFile: __dirname + '/master.xls',
    worksheet: '$(touch ' + marker + ')'
  }, function(err) {
    test.ok(err, 'No such sheet');
    test.ok(!fs.existsSync(marker), 'Sheet name was executed');
    fs.rmSync(marker, {force: true});
    test.done();
  });
};

regression.fileNameWithShellCharactersIsRead = function(test) {
  var dir = fs.mkdtempSync(path.join(os.tmpdir(), 'excel-parser-')),
      inFile = path.join(dir, 'a "b" $(c) `d`.xls');
  fs.copyFileSync(__dirname + '/master.xls', inFile);
  excelParser.parse({inFile: inFile, worksheet: 1}, function(err, records) {
    fs.rmSync(dir, {recursive: true, force: true});
    test.ifError(err);
    test.strictEqual(records && records.length, 10000);
    test.done();
  });
};

regression.parallelParsesKeepTheirOwnResults = function(test) {
  var results = {}, pending = 2;
  [1, 2].forEach(function(sheet) {
    excelParser.parse({inFile: __dirname + '/master.xls', worksheet: sheet}, function(err, records) {
      test.ifError(err);
      results[sheet] = records && records.length;
      if(--pending) return;
      test.strictEqual(results[1], 10000);
      test.strictEqual(results[2], 0);
      test.done();
    });
  });
};

exports.regression = regression;
