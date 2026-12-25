import test from "node:test";
import assert from "node:assert/strict";
import { textDiff } from "./textDiff.js";
const changed = (parts) => parts.filter((part) => part.changed).map((part) => part.text).join("");
const plain = (parts) => parts.map((part) => part.text).join("");

test("highlights only the changed day and prefecture within a Japanese name", () => {
  const diff = textDiff("Sales_10月20日_千葉県_講演会", "Sales_10月26日_埼玉県_講演会");
  assert.equal(changed(diff.before), "0千葉");
  assert.equal(changed(diff.after), "6埼玉");
});
test("multiple URL edits leave separators and unchanged parameters readable", () => {
  const diff = textDiff("https://example.com/?id=123&lang=ja", "https://example.com/?id=456&lang=en");
  assert.equal(changed(diff.before), "123ja");
  assert.equal(changed(diff.after), "456en");
});
test("handles additions, clearing a field, and identical values", () => {
  assert.equal(changed(textDiff("", "JP.LIB.26.001").after), "JP.LIB.26.001");
  assert.equal(changed(textDiff("https://example.com", "").before), "https://example.com");
  const same = textDiff("JP.LIB.26.001", "JP.LIB.26.001");
  assert.equal(changed(same.before), ""); assert.equal(changed(same.after), "");
});
test("keeps emoji and combining Japanese characters intact", () => {
  const diff = textDiff("案内👩‍💻か\u3099", "案内👨‍💻が");
  assert.equal(changed(diff.before), "👩‍💻か\u3099");
  assert.equal(changed(diff.after), "👨‍💻が");
});
test("retains exact text, whitespace and common characters on both sides", () => {
  for (const [before, after] of [["MKT_会議A_10月", "Sales_会議B_11月"], ["a b\nc", "a  b\nd"], ["aaaaab", "baaaaa"], ["<img src=x>", "<script>x</script>"], ["a".repeat(1200), "b".repeat(1200)]]) {
    const diff = textDiff(before, after);
    assert.equal(plain(diff.before), before); assert.equal(plain(diff.after), after);
    assert.equal(diff.before.filter((p) => !p.changed).map((p) => p.text).join(""), diff.after.filter((p) => !p.changed).map((p) => p.text).join(""));
  }
});
