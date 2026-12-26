#!/usr/bin/env node
'use strict';

const fs = require('fs');
const path = require('path');
const vm = require('vm');

const args = process.argv.slice(2);
const fix = args.includes('--fix');
const strict = args.includes('--strict');
const targets = args.filter(arg => arg !== '--fix' && arg !== '--strict');

if (!targets.length) {
  console.error('Usage: node minify_guard.js <file-or-directory> [--fix] [--strict]');
  process.exit(2);
}

function filesUnder(target) {
  const stat = fs.statSync(target);
  if (stat.isFile()) return [target];
  const files = [];
  for (const entry of fs.readdirSync(target, { withFileTypes: true })) {
    if (entry.name === '.git' || entry.name === 'node_modules') continue;
    const absolute = path.join(target, entry.name);
    if (entry.isDirectory()) files.push(...filesUnder(absolute));
    else if (/\.(?:html?|js)$/i.test(entry.name)) files.push(absolute);
  }
  return files;
}

function lineNumber(source, index, offset = 0) {
  return offset + source.slice(0, index).split(/\r?\n/).length;
}

function regexAllowed(token) {
  if (!token) return true;
  if (/^(?:return|throw|case|delete|void|typeof|instanceof|in|of|new|yield|await|else|do)$/.test(token)) return true;
  if (token === 'value' || /^[A-Za-z_$][\w$]*$/.test(token) || token === ')' || token === ']' || token === '}') return false;
  return true;
}

function scanJavaScript(source) {
  const comments = [];
  const masked = source.split('');
  let state = 'normal';
  let quote = '';
  let token = '';
  let escaped = false;
  let characterClass = false;

  function blank(index) {
    if (masked[index] !== '\n' && masked[index] !== '\r') masked[index] = ' ';
  }

  for (let i = 0; i < source.length;) {
    const char = source[i];
    const next = source[i + 1];

    if (state === 'string') {
      blank(i);
      if (escaped) escaped = false;
      else if (char === '\\') escaped = true;
      else if (char === quote) {
        state = 'normal';
        token = 'value';
      }
      i++;
      continue;
    }

    if (state === 'block') {
      blank(i);
      if (char === '*' && next === '/') {
        blank(i + 1);
        state = 'normal';
        i += 2;
      } else i++;
      continue;
    }

    if (state === 'regex') {
      blank(i);
      if (escaped) escaped = false;
      else if (char === '\\') escaped = true;
      else if (char === '[') characterClass = true;
      else if (char === ']') characterClass = false;
      else if (char === '/' && !characterClass) {
        state = 'normal';
        token = 'value';
      } else if (char === '\n' || char === '\r') {
        state = 'normal';
        token = '';
      }
      i++;
      continue;
    }

    if (char === '\'' || char === '"' || char === '`') {
      blank(i);
      state = 'string';
      quote = char;
      escaped = false;
      i++;
      continue;
    }

    if (char === '/' && next === '/') {
      let end = i + 2;
      blank(i);
      blank(i + 1);
      while (end < source.length && source[end] !== '\n' && source[end] !== '\r') {
        blank(end);
        end++;
      }
      comments.push({ start: i, end });
      i = end;
      continue;
    }

    if (char === '/' && next === '*') {
      blank(i);
      blank(i + 1);
      state = 'block';
      i += 2;
      continue;
    }

    if (char === '/' && regexAllowed(token)) {
      blank(i);
      state = 'regex';
      escaped = false;
      characterClass = false;
      i++;
      continue;
    }

    if (/[A-Za-z_$]/.test(char)) {
      let end = i + 1;
      while (end < source.length && /[A-Za-z0-9_$]/.test(source[end])) end++;
      token = source.slice(i, end);
      i = end;
      continue;
    }

    if (/[0-9]/.test(char)) {
      let end = i + 1;
      while (end < source.length && /[A-Za-z0-9_.]/.test(source[end])) end++;
      token = 'value';
      i = end;
      continue;
    }

    if (!/\s/.test(char)) {
      if (char === ')' || char === ']' || char === '}') token = 'value';
      else token = char;
    }
    i++;
  }

  return { comments, code: masked.join('') };
}

function lineComments(source) {
  return scanJavaScript(source).comments;
}

function convertLineComments(source, comments) {
  let converted = source;
  for (const comment of [...comments].reverse()) {
    const text = source.slice(comment.start + 2, comment.end).replace(/\*\//g, '*\\/');
    const spacing = text && !/\s$/.test(text) ? ' ' : '';
    converted = converted.slice(0, comment.start) + '/*' + text + spacing + '*/' + converted.slice(comment.end);
  }
  return converted;
}

function functionCounts(source) {
  const code = scanJavaScript(source).code;
  const counts = new Map();
  const patterns = [
    /\bfunction\s+([A-Za-z_$][\w$]*)\s*\(/g,
    /\b(?:const|let|var)\s+([A-Za-z_$][\w$]*)\s*=\s*(?:async\s+)?(?:\([^)]*\)|[A-Za-z_$][\w$]*)\s*=>/g
  ];
  for (const pattern of patterns) {
    for (const match of code.matchAll(pattern)) counts.set(match[1], (counts.get(match[1]) || 0) + 1);
  }
  return counts;
}

function missingFunctions(before, after) {
  const missing = [];
  for (const [name, count] of before) {
    const remaining = after.get(name) || 0;
    if (remaining < count) missing.push(name + ' (' + remaining + '/' + count + ')');
  }
  return missing;
}

function checkInline(source, label, lineOffset) {
  const issues = [];
  let converted = source;
  let fixed = 0;
  const comments = lineComments(source);

  for (const comment of comments) {
    issues.push(label + ':' + lineNumber(source, comment.start, lineOffset) + ': Zeilenkommentar // in Inline-JS');
  }

  for (const marker of ['<!--', '-->']) {
    let index = source.indexOf(marker);
    while (index >= 0) {
      issues.push(label + ':' + lineNumber(source, index, lineOffset) + ': HTML-Kommentarmarker ' + marker + ' in Inline-JS');
      index = source.indexOf(marker, index + marker.length);
    }
  }

  if (fix && comments.length) {
    converted = convertLineComments(source, comments);
    fixed = comments.length;
    issues.splice(0, comments.length);
  }

  try {
    new vm.Script(converted, { filename: label });
  } catch (error) {
    issues.push(label + ': Inline-JS parst nicht: ' + error.message);
    return { source: converted, issues, fixed };
  }

  const minified = converted.replace(/\r?\n/g, '');
  try {
    new vm.Script(minified, { filename: label + ':minified' });
  } catch (error) {
    issues.push(label + ': Minify-Simulation parst nicht: ' + error.message);
    return { source: converted, issues, fixed };
  }

  const missing = missingFunctions(functionCounts(converted), functionCounts(minified));
  if (missing.length) issues.push(label + ': Minify-Simulation verliert Funktionen: ' + missing.join(', '));
  return { source: converted, issues, fixed };
}

function checkHtml(file) {
  const html = fs.readFileSync(file, 'utf8');
  const issues = [];
  const replacements = [];
  let fixed = 0;
  const scripts = [...html.matchAll(/<script\b([^>]*)>([\s\S]*?)<\/script>/gi)];

  scripts.forEach((match, index) => {
    if (/\bsrc\s*=/i.test(match[1])) return;
    const content = match[2];
    const contentStart = match.index + match[0].indexOf('>') + 1;
    const lineOffset = html.slice(0, contentStart).split(/\r?\n/).length - 1;
    const label = file + ':script-' + (index + 1);
    const result = checkInline(content, label, lineOffset);
    issues.push(...result.issues);
    fixed += result.fixed;
    if (result.source !== content) {
      replacements.push({ start: contentStart, end: contentStart + content.length, source: result.source });
    }
  });

  if (replacements.length) {
    let output = html;
    for (const replacement of replacements.reverse()) {
      output = output.slice(0, replacement.start) + replacement.source + output.slice(replacement.end);
    }
    fs.writeFileSync(file, output);
  }
  return { issues, fixed };
}

function checkJavaScript(file) {
  if (!strict) return { issues: [], fixed: 0 };
  const source = fs.readFileSync(file, 'utf8');
  const issues = lineComments(source).map(comment =>
    file + ':' + lineNumber(source, comment.start) + ': Zeilenkommentar // bei --strict in JavaScript'
  );
  return { issues, fixed: 0 };
}

let failures = 0;
let fixes = 0;
for (const target of targets) {
  for (const file of filesUnder(target)) {
    const result = /\.html?$/i.test(file) ? checkHtml(file) : checkJavaScript(file);
    fixes += result.fixed;
    for (const issue of result.issues) {
      console.error('FAIL ' + issue);
      failures++;
    }
  }
}

if (fixes) console.log('FIXED ' + fixes + ' Zeilenkommentar(e) in Inline-JS');
if (failures) {
  console.error('MINIFY GUARD: ' + failures + ' FAIL');
  process.exit(1);
}
console.log('MINIFY GUARD: 0 FAIL');
