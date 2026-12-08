import test from 'node:test';
import assert from 'node:assert/strict';
import { normalizeTeamsMarkdown } from '../dist/agent/markdown-teams.js';

test('moves trailing punctuation out of bold when followed by text', () => {
  assert.equal(normalizeTeamsMarkdown('**原因：**页面本身'), '**原因**：页面本身');
  assert.equal(normalizeTeamsMarkdown('**Cause:**text'), '**Cause**:text');
  assert.equal(
    normalizeTeamsMarkdown('**位置：**点右上角，**修复：**新版本'),
    '**位置**：点右上角，**修复**：新版本',
  );
});

test('leaves already-renderable bold untouched', () => {
  for (const s of ['**原因：** 页面', '**原因**：页面', '前**加粗**后', '**A:**', '**完成。**\n下一行']) {
    assert.equal(normalizeTeamsMarkdown(s), s);
  }
});

test('does not touch code spans or fenced blocks', () => {
  const inline = '用 `**原因：**页面` 举例';
  assert.equal(normalizeTeamsMarkdown(inline), inline);
  const fenced = '```\n**原因：**页面\n```';
  assert.equal(normalizeTeamsMarkdown(fenced), fenced);
});

test('still inserts blank line before glued tables', () => {
  assert.equal(
    normalizeTeamsMarkdown('**QoS：**\n| a | b |\n|---|---|'),
    '**QoS：**\n\n| a | b |\n|---|---|',
  );
});