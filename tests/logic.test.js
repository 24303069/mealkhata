/**
 * Automated Unit Tests for MealKhata Core Logic
 * Loads Code.gs in a Node VM sandbox and verifies:
 *  1. Valid JS/V8 syntax for Code.gs and Index.html inline script
 *  2. Meal rate, individual cost, net balance, and zero-meal edge cases
 *  3. Minimum-transfer "Who Pays Whom" settlement algorithm
 *  4. Permission matrix (Regular Member past-day lock, Cook stint override, Manager override)
 *  5. Column letter helper
 */

const fs = require('fs');
const path = require('path');
const vm = require('vm');
const assert = require('assert');

const rootDir = path.resolve(__dirname, '..');
const codeGs = fs.readFileSync(path.join(rootDir, 'Code.gs'), 'utf8');
const indexHtml = fs.readFileSync(path.join(rootDir, 'Index.html'), 'utf8');

// 1. Validate Code.gs syntax and load pure functions into sandbox
const sandbox = { console };
vm.createContext(sandbox);
vm.runInContext(codeGs, sandbox);

// 2. Validate Index.html inline <script> syntax
const scriptMatch = indexHtml.match(/<script>([\s\S]*?)<\/script>/);
assert.ok(scriptMatch, 'Index.html should contain an inline <script> block');
new vm.Script(scriptMatch[1], { filename: 'Index.html' });

let passed = 0;
function test(name, fn) {
  fn();
  passed++;
  console.log('  PASS:', name);
}

console.log('Running MealKhata logic tests...');

test('colToLetter_ converts 1-based column indices accurately', () => {
  assert.strictEqual(sandbox.colToLetter_(1), 'A');
  assert.strictEqual(sandbox.colToLetter_(4), 'D');
  assert.strictEqual(sandbox.colToLetter_(26), 'Z');
  assert.strictEqual(sandbox.colToLetter_(27), 'AA');
  assert.strictEqual(sandbox.colToLetter_(36), 'AJ');
});

test('computeSummaryAndSettlement_ calculates exact meal rate and balances', () => {
  const members = ['A', 'B', 'C', 'D', 'E', 'F'];
  const meals = { A: 50, B: 60, C: 40, D: 50, E: 50, F: 50 }; // Total = 300 meals
  const spent = { A: 5000, B: 6000, C: 4000, D: 5000, E: 5000, F: 5000 }; // Total = 30,000 -> Rate = 100/meal
  const res = sandbox.computeSummaryAndSettlement_(members, meals, spent);

  assert.strictEqual(res.summary.totalMeals, 300);
  assert.strictEqual(res.summary.totalSpent, 30000);
  assert.strictEqual(res.summary.mealRate, 100);
  assert.strictEqual(res.transfers.length, 0);
  res.summary.members.forEach(m => {
    assert.strictEqual(m.net, 0);
    assert.strictEqual(m.status, 'Settled');
  });
});

test('computeSummaryAndSettlement_ handles uneven spending and produces zero-sum minimal transfers', () => {
  const members = ['Rahim', 'Karim', 'Nafis', 'Tanvir'];
  // Total meals = 100, Total spent = 10,000 -> Meal rate = 100/meal
  const meals = { Rahim: 30, Karim: 25, Nafis: 25, Tanvir: 20 };
  // Costs: Rahim 3000, Karim 2500, Nafis 2500, Tanvir 2000
  // Spent: Rahim 6000 (+3000), Karim 4000 (+1500), Nafis 0 (-2500), Tanvir 0 (-2000)
  const spent = { Rahim: 6000, Karim: 4000, Nafis: 0, Tanvir: 0 };
  const res = sandbox.computeSummaryAndSettlement_(members, meals, spent);

  assert.strictEqual(res.summary.mealRate, 100);
  const byName = Object.fromEntries(res.summary.members.map(m => [m.name, m]));
  assert.strictEqual(byName.Rahim.net, 3000);
  assert.strictEqual(byName.Rahim.status, 'Owed');
  assert.strictEqual(byName.Karim.net, 1500);
  assert.strictEqual(byName.Nafis.net, -2500);
  assert.strictEqual(byName.Nafis.status, 'Owes');
  assert.strictEqual(byName.Tanvir.net, -2000);

  // Verify transfers settle every balance to 0
  const postTransfer = { Rahim: 3000, Karim: 1500, Nafis: -2500, Tanvir: -2000 };
  res.transfers.forEach(t => {
    postTransfer[t.from] += t.amount;
    postTransfer[t.to] -= t.amount;
  });
  Object.values(postTransfer).forEach(val => {
    assert.ok(Math.abs(val) < 0.01, `Expected settled balance 0, got ${val}`);
  });
  assert.ok(res.transfers.length <= 3, 'Should require at most N-1 transfers');
});

test('computeSummaryAndSettlement_ handles zero meals gracefully without NaN/Infinity', () => {
  const res = sandbox.computeSummaryAndSettlement_(['A', 'B'], { A: 0, B: 0 }, { A: 500, B: 0 });
  assert.strictEqual(res.summary.totalMeals, 0);
  assert.strictEqual(res.summary.mealRate, 0);
  assert.strictEqual(Number.isFinite(res.summary.mealRate), true);
});

test('canEditMeal_ locks past days for regular members, allows today & future for self', () => {
  const user = { name: 'Karim', role: 'Member' };
  const today = '2026-12-18';

  assert.strictEqual(sandbox.canEditMeal_(user, 'Karim', '2026-12-17', today, 'Rahim').allowed, false);
  assert.strictEqual(sandbox.canEditMeal_(user, 'Karim', '2026-12-18', today, 'Rahim').allowed, true);
  assert.strictEqual(sandbox.canEditMeal_(user, 'Karim', '2026-12-25', today, 'Rahim').allowed, true);
  assert.strictEqual(sandbox.canEditMeal_(user, 'Nafis', '2026-12-18', today, 'Rahim').allowed, false);
});

test('canEditMeal_ allows assigned Cook to edit everyone on their stint days including past days', () => {
  const cookUser = { name: 'Karim', role: 'Member' };
  const today = '2026-12-18';

  assert.strictEqual(sandbox.canEditMeal_(cookUser, 'Nafis', '2026-12-08', today, 'Karim').allowed, true);
  assert.strictEqual(sandbox.canEditMeal_(cookUser, 'Karim', '2026-12-08', today, 'Karim').allowed, true);
  // Not allowed on someone else's past stint day
  assert.strictEqual(sandbox.canEditMeal_(cookUser, 'Nafis', '2026-12-02', today, 'Rahim').allowed, false);
});

test('canEditMeal_ allows Manager to edit anyone on any day', () => {
  const mgr = { name: 'Rahim', role: 'Manager' };
  assert.strictEqual(sandbox.canEditMeal_(mgr, 'Nafis', '2026-12-01', '2026-12-18', 'Karim').allowed, true);
});

console.log(`\nAll ${passed} tests passed!`);
