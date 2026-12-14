/**
 * SPDX-FileCopyrightText: 2026 Euro-Office contributors
 * SPDX-License-Identifier: AGPL-3.0-only
 */

'use strict';

// ESLint with two baselines, so CI fails only on regressions:
// - errors: ESLint's own bulk suppressions file (eslint-suppressions.json,
//   per file and rule counts), which plain `eslint` applies too.
// - complexity, max-lines-per-function, max-lines (warnings in the config):
//   eslint-metrics-baseline.json holds the value per function and file, so a
//   function that gets worse fails, not only a new one. Bulk suppressions
//   only count violations and cannot express that. Line counts get 10%
//   slack over their baseline so routine edits in the 10k-line files pass;
//   complexity has none.
// Entries that improved or went away must be shrunk in the baseline, so it
// only ever tightens: line counts may drop silently, they have slack anyway.
// `node scripts/lint.cjs --update` shrinks both baselines and refuses to add
// entries or raise values; `--update --accept` takes regressions as well.
// Inline eslint comments are off (noInlineConfig): exceptions go in the
// config or the baselines, where review sees them.

const fs = require('node:fs');
const path = require('node:path');
const { ESLint } = require('eslint');

const REPO_ROOT = path.resolve(__dirname, '..', '..');
const DIRS = ['common', 'word', 'cell', 'slide', 'pdf', 'visio'];
const SUPPRESSIONS = 'eslint-suppressions.json';
const METRICS = 'eslint-metrics-baseline.json';
const METRIC_VALUE = {
	'complexity': /complexity of (\d+)/,
	'max-lines-per-function': /too many lines \((\d+)\)/,
	'max-lines': /too many lines \((\d+)\)/,
};

const SLACK = { 'max-lines-per-function': 1.1, 'max-lines': 1.1 };

const posix = (cwd, file) => path.relative(cwd, file).split(path.sep).join('/');

// Functions are keyed by the trimmed source line they start on (usually
// `Foo.prototype.bar = function (...)`), so the key survives code being added
// above them. A line that occurs more than once in the file gets `#n`, its
// position among all identical lines, so twins keep their keys when one of
// them drops under a threshold.
function metricKey(rel, msg, lines, occurrence) {
	if (msg.ruleId === 'max-lines') {
		return `${rel} | file`;
	}
	const base = `${rel} | ${(lines[msg.line - 1] || '').trim()}`;
	const n = occurrence[msg.line - 1];
	return n > 1 ? `${base} #${n}` : base;
}

function occurrences(lines) {
	const counts = new Map();
	return lines.map((line) => {
		const text = line.trim();
		counts.set(text, (counts.get(text) || 0) + 1);
		return counts.get(text);
	});
}

function collect(results, cwd) {
	const errors = {};
	const metrics = {};
	for (const result of results) {
		const rel = posix(cwd, result.filePath);
		const lines = result.source !== undefined ? result.source.split('\n') : fs.readFileSync(result.filePath, 'utf8').split('\n');
		let occurrence;
		for (const msg of result.messages) {
			if (msg.ruleId in METRIC_VALUE) {
				const value = Number(METRIC_VALUE[msg.ruleId].exec(msg.message)[1]);
				const rule = (metrics[msg.ruleId] ??= {});
				occurrence ??= occurrences(lines);
				rule[metricKey(rel, msg, lines, occurrence)] = { value, msg: { ...msg, file: rel } };
			} else {
				const file = (errors[rel] ??= {});
				(file[msg.ruleId || 'fatal'] ??= []).push({ ...msg, file: rel });
			}
		}
	}
	return { errors, metrics };
}

// A value within its slack keeps the old baseline, so line growth cannot
// compound it; only a regression taken with --accept raises a value.
const keep = (rule, value, old) => old !== undefined && value <= Math.floor(old * (SLACK[rule] || 1)) ? Math.min(value, old) : value;

function toBaselines({ errors, metrics }, old = {}) {
	const suppressions = {};
	for (const [file, rules] of Object.entries(errors).sort()) {
		for (const [rule, msgs] of Object.entries(rules).sort()) {
			if (rule !== 'fatal') {
				(suppressions[file] ??= {})[rule] = { count: msgs.length };
			}
		}
	}
	const baseline = {};
	for (const [rule, entries] of Object.entries(metrics).sort()) {
		baseline[rule] = Object.fromEntries(Object.entries(entries).sort().map(([key, e]) => [key, keep(rule, e.value, old[rule]?.[key])]));
	}
	return { suppressions, baseline };
}

// Returns the messages that fail the gate and the baseline entries that must shrink.
function compare(collected, suppressions, baseline) {
	const failures = [];
	const stale = [];
	for (const [file, rules] of Object.entries(collected.errors)) {
		for (const [rule, msgs] of Object.entries(rules)) {
			const allowed = suppressions[file]?.[rule]?.count ?? 0;
			if (msgs.length > allowed) {
				failures.push(...msgs.map((m) => allowed ? { ...m, message: `${m.message} (${msgs.length} in file, baseline ${allowed})` } : m));
			} else if (msgs.length < allowed) {
				stale.push(`${file} ${rule}: ${msgs.length}, baseline ${allowed}`);
			}
		}
	}
	for (const [file, rules] of Object.entries(suppressions)) {
		for (const rule of Object.keys(rules).filter((rule) => !collected.errors[file]?.[rule])) {
			stale.push(`${file} ${rule}: 0, baseline ${rules[rule].count}`);
		}
	}
	for (const [rule, entries] of Object.entries(collected.metrics)) {
		for (const [key, { value, msg }] of Object.entries(entries)) {
			const old = baseline[rule]?.[key];
			if (old === undefined) {
				failures.push({ ...msg, message: `${msg.message} New (or its first line changed: if intended, run \`npm run lint:update -- --accept\`).` });
			} else if (value > Math.floor(old * (SLACK[rule] || 1))) {
				failures.push({ ...msg, message: `${msg.message} Got worse, baseline ${old}.` });
			} else if (value < old && !SLACK[rule]) {
				stale.push(`${key} ${rule}: ${value}, baseline ${old}`);
			}
		}
	}
	for (const [rule, entries] of Object.entries(baseline)) {
		for (const key of Object.keys(entries).filter((key) => !collected.metrics[rule]?.[key])) {
			stale.push(`${key} ${rule}: gone, baseline ${entries[key]}`);
		}
	}
	return { failures, stale };
}

async function run({ cwd = REPO_ROOT, patterns = DIRS, update = false, accept = false, cache = false, log = console.log } = {}) {
	const eslint = new ESLint({ cwd, cache, cacheLocation: path.join(cwd, 'build', '.eslintcache'), cacheStrategy: 'content' });
	const collected = collect(await eslint.lintFiles(patterns), cwd);
	const read = (name) => fs.existsSync(path.join(cwd, name)) ? JSON.parse(fs.readFileSync(path.join(cwd, name), 'utf8')) : {};
	const write = (name, data) => fs.writeFileSync(path.join(cwd, name), JSON.stringify(data, null, '\t') + '\n');
	const report = (m) => log(`${m.file}:${m.line}:${m.column} ${m.message} [${m.ruleId || 'fatal'}]`);
	const { failures, stale } = compare(collected, read(SUPPRESSIONS), read(METRICS));
	if (update) {
		const fatal = Object.values(collected.errors).flatMap((rules) => rules.fatal || []);
		if (fatal.length) {
			fatal.forEach(report);
			log(`Not updating: ${fatal.length} parse errors or inline eslint comments, fix them first.`);
			return 1;
		}
		if (failures.length && !accept) {
			failures.forEach(report);
			log(`Not updating: ${failures.length} new lint problems. Fix them, or rerun with \`npm run lint:update -- --accept\` to take them into the baseline.`);
			return 1;
		}
		const { suppressions, baseline } = toBaselines(collected, read(METRICS));
		write(SUPPRESSIONS, suppressions);
		write(METRICS, baseline);
		log(`Wrote ${SUPPRESSIONS} and ${METRICS}.`);
		return 0;
	}
	failures.forEach(report);
	stale.forEach((entry) => log(`Improved, not in the baseline yet: ${entry}`));
	if (stale.length) {
		log(`${stale.length} baseline entries improved or went away, shrink the baseline with \`npm run lint:update\`.`);
	}
	log(failures.length ? `${failures.length} new lint problems.` : 'No new lint problems.');
	return failures.length || stale.length ? 1 : 0;
}

module.exports = { run, collect, compare, toBaselines };

if (require.main === module) {
	run({ update: process.argv.includes('--update'), accept: process.argv.includes('--accept'), cache: process.argv.includes('--cache') })
		.then((code) => { process.exitCode = code; })
		.catch((err) => { console.error(err); process.exitCode = 2; });
}
