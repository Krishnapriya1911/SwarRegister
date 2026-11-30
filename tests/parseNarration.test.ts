import assert from "node:assert/strict";
import test from "node:test";
import { parseNarration } from "../src/parseNarration.ts";
import type { Person } from "../src/store.ts";

const people: Person[] = [
  { id: "SR-1042", name: "Sunita Devi", household: "HH-018", category: "Maternal health", age: "26 years", phone: "", area: "Rampur East", followup: "2026-12-12", notes: "" },
  { id: "SR-1043", name: "Ravi Kumar", household: "HH-024", category: "Child health", age: "18 months", phone: "", area: "Rampur North", followup: "2026-12-07", notes: "" },
];
const now = new Date(2026, 10, 30, 12);

test("splits two beneficiaries and leaves unstated follow-ups blank", () => {
  const rows = parseNarration("Sunita received thirty iron tablets. Ravi needs vaccination follow-up next week.", people, now);
  assert.equal(rows.length, 2);
  assert.equal(rows[0].person, "Sunita Devi");
  assert.equal(rows[0].quantity, "30");
  assert.equal(rows[0].followup, "");
  assert.equal(rows[1].person, "Ravi Kumar");
  assert.equal(rows[1].followup, "");
  assert.match(rows[1].notes, /confirm it/);
});

test("uses the final spoken quantity after a self-correction", () => {
  const [row] = parseNarration("Sunita received 20 iron tablets, actually 30 iron tablets.", people, now);
  assert.equal(row.quantity, "30");
  assert.match(row.notes, /Multiple quantities/);
});

test("extracts an explicit calendar date and relative day count", () => {
  const [calendar] = parseNarration("Sunita’s next checkup is December twelve.", people, now);
  assert.equal(calendar.followup, "2026-12-12");
  const [relative] = parseNarration("Sunita follow-up in 7 days.", people, now);
  assert.equal(relative.followup, "2026-12-07");
});

test("does not invent a beneficiary for an unmatched name", () => {
  const [row] = parseNarration("Visited Asha and recorded a nutrition check.", people, now);
  assert.equal(row.person, "");
  assert.match(row.notes, /not matched/);
});
