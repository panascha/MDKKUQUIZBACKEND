// Offline harness for adminImport sheet whitelist (admin.gs resolveAdminImportSheet_ + router-doPost.gs adminImport block).
// Run: node tools/adminimport-whitelist-harness.cjs (from repo root)
const fs = require('fs'), vm = require('vm'), path = require('path'), assert = require('assert');
const root = path.join(__dirname, '..');
const adminSrc = fs.readFileSync(path.join(root, 'admin.gs'), 'utf8');
const routerSrc = fs.readFileSync(path.join(root, 'router-doPost.gs'), 'utf8');
new vm.Script(adminSrc, { filename: 'admin.gs' });      // syntax check
new vm.Script(routerSrc, { filename: 'router-doPost.gs' });

const ctx = vm.createContext({ console });
new vm.Script(adminSrc, { filename: 'admin.gs' }).runInContext(ctx);
const resolve = ctx.resolveAdminImportSheet_;
assert.strictEqual(typeof resolve, 'function', 'resolveAdminImportSheet_ missing');

// allowed
const ok = { struct: 'Structure', category: 'Category', ques: 'Questions',
             Structure: 'Structure', Category: 'Category', Questions: 'Questions' };
Object.keys(ok).forEach(k => assert.strictEqual(resolve(k), ok[k], 'allow ' + k));

// rejected
['Admins', 'Sessions', 'AI_Config', 'AI_Models', 'IntelSphere_Keys', 'Logs', 'Progress', 'Questions_Trash',
 '', undefined, null, 123, {}, 'constructor', '__proto__', 'toString', 'hasOwnProperty',
 ' struct', 'STRUCT', 'Admins '].forEach(v => assert.strictEqual(resolve(v), null, 'reject ' + String(v)));

// router source: adminImport block
const start = routerSrc.indexOf("if (action === 'adminImport')");
assert(start >= 0, 'adminImport block not found');
const block = routerSrc.slice(start, start + 2500);
const iResolve = block.indexOf('resolveAdminImportSheet_(');
const iGet = block.indexOf('doc.getSheetByName(realSheetName)');
assert(iResolve >= 0 && iGet >= 0 && iResolve < iGet, 'resolve must precede getSheetByName');
assert(!/\|\|\s*payload\.sheetName/.test(routerSrc), 'raw sheetName fallback still present');
assert(/resolveAdminImportSheet_\(\s*payload\s*&&\s*payload\.sheetName\s*\)/.test(block), 'null-payload guard missing');

// invariant: auto-enrol unchanged
const enrol = routerSrc.indexOf('adminsSheet.appendRow([');
assert(enrol >= 0, 'auto-enrol appendRow not found');
assert(routerSrc.slice(enrol, enrol + 600).includes('"Admin",'), 'auto-enrol role changed');
assert(routerSrc.includes('AUTO_ENROLL'), 'AUTO_ENROLL log missing');

console.log('all assertions passed');
