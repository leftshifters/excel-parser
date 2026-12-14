'use strict';

// Runs the nodeunit-style suites in this folder with Node's built-in test runner.
var test = require('node:test'),
    assert = require('node:assert');

['./parse_test.js', './worksheet_test.js', './regression_test.js'].forEach(function(file) {
  Object.values(require(file)).forEach(function(suite) {
    Object.keys(suite).forEach(function(name) {
      test(name, function(t, done) {
        var expected, count = 0, failures = [];
        var check = function(assertion) {
          count++;
          try { assertion(); } catch(e) { failures.push(e); }
        };
        suite[name]({
          expect: function(n) { expected = n; },
          ok: function(value, message) { check(function() { assert.ok(value, message); }); },
          strictEqual: function(actual, wanted) { check(function() { assert.strictEqual(actual, wanted); }); },
          ifError: function(err) { check(function() { assert.ifError(err); }); },
          done: function() {
            if(expected !== undefined && expected !== count)
              failures.push(new Error('expected ' + expected + ' assertions, ran ' + count));
            done(failures[0]);
          }
        });
      });
    });
  });
});
