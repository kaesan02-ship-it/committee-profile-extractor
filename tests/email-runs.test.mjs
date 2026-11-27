import test from 'node:test';
import assert from 'node:assert/strict';
import JSZip from 'jszip';
import { parsePptxProfileInput } from '../src/lib/pptProfileParser.js';

const run = (text) => `<a:r><a:t>${text}</a:t></a:r>`;
const address = 'member@example.org';

for (const [description, xml, expected] of [
  ['restores a run-split initial', run('소속 / q') + run(address), 'q' + address],
  ['keeps an intact email', run('소속 / ') + run(address), address],
  ['respects a trailing source space', run('/ q ') + run(address), address],
  ['respects a leading source space', run('/ q') + run(' ' + address), address],
  ['respects a line break', run('/ q') + '<a:br/>' + run(address), address],
  ['respects a paragraph boundary', run('/ q') + '</a:p><a:p>' + run(address), address],
  ['respects a tab', run('/ q') + '<a:tab/>' + run(address), address],
  ['does not attach a department code', run('연구팀 A') + run(address), address],
  ['does not attach across an explicitly preserved space', run('/ q') + '<a:r><a:t xml:space="preserve"> </a:t></a:r>' + run(address), address],
  ['does not borrow a letter from a second address', run(address + ' / q') + run('another@example.net'), address],
  ['keeps an intact plus address', run('Email: ') + run('Team.A+jobs@example.co.kr'), 'Team.A+jobs@example.co.kr'],
  ['preserves case when restoring an initial', run('Email: Q') + run(address), 'Q' + address],
]) {
  test('email extraction ' + description, async () => {
    const zip = new JSZip();
    zip.file('ppt/slides/slide1.xml', '<a:p>' + run('이메일') + '</a:p><a:p>' + xml + '</a:p>');
    const row = await parsePptxProfileInput(await zip.generateAsync({ type: 'nodebuffer' }), '테스트 프로필.pptx');
    assert.equal(row.email, expected);
  });
}
