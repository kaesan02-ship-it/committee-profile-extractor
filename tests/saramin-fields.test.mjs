import assert from 'node:assert/strict';
import test from 'node:test';
import { getSaraminFields, splitSaraminEvaluation } from '../src/lib/saraminFields.js';

test('keeps explicit interview and document screening entries separate', () => {
  assert.deepEqual(
    splitSaraminEvaluation('<채용면접> 가상공사 [서류] 가상은행 [서류] 가상은행\n자격: 예시 자격'),
    { interview: '가상공사', screening: '가상은행', hasUnclassified: true }
  );
});

test('does not infer a category for generic or combined evaluation experience', () => {
  for (const value of ['가상공사 평가위원', '<서류·면접> 가상공사', '[심사] 가상공사']) {
    assert.deepEqual(splitSaraminEvaluation(value), { interview: '', screening: '', hasUnclassified: true });
  }
  assert.deepEqual(splitSaraminEvaluation('미상'), { interview: '', screening: '', hasUnclassified: false });
});

test('recognizes explicit screening labels on the same line as interview history', () => {
  assert.deepEqual(
    splitSaraminEvaluation('면접: 가상공사, 가상재단 서류: 가상은행, 가상협회 자문: 가상기관'),
    { interview: '가상공사, 가상재단', screening: '가상은행, 가상협회', hasUnclassified: true }
  );
});

test('maps only documented education, career and contacts into the template', () => {
  const { fields } = getSaraminFields({
    name: '가상위원',
    birth: '1980년 1월 2일',
    email: '미상',
    phone: '011-123-4567',
    reviewTags: ['phone_suspicious'],
    educationDetails: '가상대학교 문학과',
    careerDetails: '前 가상기관 연구원',
    career: '가상기관',
  });
  assert.equal(fields[14], '가상위원');
  assert.equal(fields[60], '1980. 01. 02.');
  assert.equal(fields[84], '가상대학교 문학과');
  assert.equal(fields[62], '前 가상기관 연구원');
  for (const idx of [18, 55, 56, 63, 65, 67]) assert.equal(fields[idx], '');
  assert.equal(getSaraminFields({ birth: '1980.01.02' }).fields[60], '1980. 01. 02.');
  assert.equal(
    getSaraminFields({ careerDetails: '現 가상공사 연구원 (2018~현재) 前 가상대학 조교' }).fields[62],
    '現 가상공사 연구원 (2018~현재)\n前 가상대학 조교'
  );
});
