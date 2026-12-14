// Verify the standalone HTML file directly so no build step or npm install is needed.
"use strict";
const fs = require("node:fs");
const vm = require("node:vm");
const assert = require("node:assert/strict");
const html = fs.readFileSync("ZenithTools.html", "utf8");
const scripts = [...html.matchAll(/<script[^>]*>([\s\S]*?)<\/script>/g)].map(m => m[1]);
new vm.Script(scripts.join("\n"));
const engine = html.match(/<script id="engine">([\s\S]*?)<\/script>/)[1];
const run = vm.runInNewContext(engine + '\n(a,b,by) => toCsv([titles,...Object.values(compare(parse(a,by),parse(b,by),by)).flat()])');
assert.throws(() => run("姓名\n甲", "001", "id"), /缺少/);
assert.throws(() => run("001,甲", "乙", "name"), /多列/);
assert.throws(() => run("甲", '"乙', "name"), /引号/);
const cases = JSON.parse(fs.readFileSync(0, "utf8"));
process.stdout.write(JSON.stringify(cases.map(args => run(...args))));
