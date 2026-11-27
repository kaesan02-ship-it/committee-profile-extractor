import { EMPTY_VALUE } from './extractionRules.js';

const valueOrBlank = (value = '') => {
  const cleaned = String(value ?? '').trim();
  return cleaned === EMPTY_VALUE ? '' : cleaned;
};

const SCREENING = '서류(?:\\s*(?:전형|평가|심사|위원))?';
const INTERVIEW = '(?:(?:채용|영어|인성|토론|PT|관찰|인바스켓|공채)\\s*)?면접(?:\\s*(?:전형|평가|심사|위원|관))?';
const ACTIVE_LABEL = `(?:${SCREENING}|${INTERVIEW})`;
const OTHER_LABEL = '(?:서류\\s*면접|기타|자격(?:\\s*및\\s*이수)?|자격사항|교육|저서|논문|수상|심사(?:위원)?|자문(?:위원)?|컨설팅|프로젝트|주요경력|주요이력|수행실적|주요실적)';
const COMBINED_LABEL = `(?:${ACTIVE_LABEL}\\s*[/·,및&]+\\s*${ACTIVE_LABEL})`;
const LABEL = `(?:${COMBINED_LABEL}|${ACTIVE_LABEL}|${OTHER_LABEL})`;
const evaluationHeading = new RegExp(
  `[\\[<＜【(]\\s*(${LABEL})\\s*[\\]>＞】)]\\s*[:：]?|(?:^|\\s)[•●▪-]?\\s*(${LABEL})\\s*[:：]|(?:^|\\n)\\s*[•●▪-]?\\s*(${LABEL})(?:\\s*[–-]|(?=\\n|$))`,
  'gi'
);

export const splitSaraminEvaluation = (value) => {
  const text = valueOrBlank(value);
  const groups = { interview: new Set(), screening: new Set() };
  const labels = [...text.matchAll(evaluationHeading)];
  let hasUnclassified = Boolean(text.slice(0, labels[0]?.index ?? text.length).trim());
  labels.forEach((match, index) => {
    const label = match[1] || match[2] || match[3];
    const body = text.slice(match.index + match[0].length, labels[index + 1]?.index)
      .replace(/^\s*[:：]\s*/, '').trim();
    if (!body) return;
    if (new RegExp(`^${SCREENING}$`).test(label)) groups.screening.add(body);
    else if (new RegExp(`^${INTERVIEW}$`, 'i').test(label)) groups.interview.add(body);
    else hasUnclassified = true;
  });
  return {
    interview: [...groups.interview].join('\n'),
    screening: [...groups.screening].join('\n'),
    hasUnclassified,
  };
};

export const getSaraminFields = (row, credentials = '') => {
  const evaluate = splitSaraminEvaluation(row.evaluationRaw);
  const career = valueOrBlank(row.careerDetails) || valueOrBlank(row.careerRaw);
  return {
    fields: {
      14: valueOrBlank(row.name),
      18: valueOrBlank(row.email),
      55: credentials,
      56: evaluate.interview,
      60: valueOrBlank(row.birth).replace(/^(\d{4})\s*[년.-]\s*(\d{1,2})\s*[월.-]\s*(\d{1,2})\s*[일.]?$/, (_, year, month, day) =>
        `${year}. ${month.padStart(2, '0')}. ${day.padStart(2, '0')}.`
      ),
      62: career.replace(/[ \t]+(?=(?:[現前](?:[ \t]+|[).:：])|\([現前현전]\)))/g, '\n'),
      63: '',
      64: valueOrBlank(row.expertise),
      65: evaluate.screening,
      66: valueOrBlank(row.affiliation),
      67: row.reviewTags?.includes('phone_suspicious') ? '' : valueOrBlank(row.phone),
      84: valueOrBlank(row.educationDetails) || valueOrBlank(row.education),
    },
    hasUnclassified: evaluate.hasUnclassified,
  };
};
