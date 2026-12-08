import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import JSZip from 'jszip';
import { useDropzone } from 'react-dropzone';
import { EMPTY_VALUE, parsePptxProfile } from './lib/pptProfileParser';
import { buildProfileWorkbook } from './lib/profileWorkbook.js';
import { forgetSaraminTemplate, loadSaraminTemplate, saveSaraminTemplate } from './lib/saraminTemplateStorage.js';

const normalizeRelativePath = (relativePath = '', fallbackName = '') => {
  const normalized = String(relativePath || '')
    .replaceAll('\\', '/')
    .replace(/^\/+|\/+$/g, '');
  return normalized || fallbackName;
};

const getSourceFolder = (relativePath = '', fallbackLabel = '개별 업로드') => {
  const segments = normalizeRelativePath(relativePath).split('/').filter(Boolean);
  return segments.length > 1 ? segments[segments.length - 2] : fallbackLabel;
};

const createUploadItem = (file, relativePath = '') => {
  const sourceRelativePath = normalizeRelativePath(relativePath || file.webkitRelativePath, file.name);

  return {
    file,
    sourceFolder: getSourceFolder(sourceRelativePath),
    sourceRelativePath,
  };
};

const normalizeText = (value = '') => {
  const text = String(value ?? '').trim();
  return text && text !== EMPTY_VALUE ? text : EMPTY_VALUE;
};

const normalizeMultiline = (value = '') => {
  const text = normalizeText(value);
  if (text === EMPTY_VALUE) return EMPTY_VALUE;
  return text
    .split(/\n+/)
    .map((line) => line.trim())
    .filter(Boolean)
    .join('\n');
};

const normalizeReviewTags = (tags = []) => {
  if (!Array.isArray(tags) || !tags.length) return EMPTY_VALUE;
  return tags.join(', ');
};

const bulletizeMultiline = (value = '') => {
  const text = normalizeMultiline(value);
  if (text === EMPTY_VALUE) return EMPTY_VALUE;
  return text
    .split(/\n+/)
    .map((line) => `• ${line}`)
    .join('\n');
};

const createStamp = () => {
  const now = new Date();
  const yyyy = now.getFullYear();
  const mm = String(now.getMonth() + 1).padStart(2, '0');
  const dd = String(now.getDate()).padStart(2, '0');
  const hh = String(now.getHours()).padStart(2, '0');
  const mi = String(now.getMinutes()).padStart(2, '0');
  return `${yyyy}-${mm}-${dd}_${hh}${mi}`;
};

const downloadWorkbook = async (results) => {
  const workbook = await buildProfileWorkbook(results);
  const buffer = await workbook.xlsx.writeBuffer();
  const blob = new Blob(
    [buffer],
    { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }
  );

  const url = URL.createObjectURL(blob);
  const link = document.createElement('a');
  link.href = url;
  link.download = `위원_프로필_DB_${createStamp()}.xlsx`;
  document.body.appendChild(link);
  link.click();
  link.remove();
  URL.revokeObjectURL(url);
};

function App() {
  const [files, setFiles] = useState([]);
  const [uploadNotice, setUploadNotice] = useState('');
  const [results, setResults] = useState([]);
  const [isProcessing, setIsProcessing] = useState(false);
  const [isDownloading, setIsDownloading] = useState(false);
  const [currentIdx, setCurrentIdx] = useState(-1);
  const [progress, setProgress] = useState(0);
  const [saraminProgress, setSaraminProgress] = useState(null);
  const [saraminResult, setSaraminResult] = useState(null);
  const [saraminTemplate, setSaraminTemplate] = useState(undefined);
  const [templateMessage, setTemplateMessage] = useState('');
  const [isTemplateSaved, setIsTemplateSaved] = useState(false);

  const fileInputRef = useRef(null);
  const folderInputRef = useRef(null);
  const saraminInputRef = useRef(null);
  const saraminDownloadRef = useRef(null);
  const isConvertingPpt = saraminProgress !== null;
  const saraminDownloadUrl = saraminResult?.url;

  useEffect(() => {
    let active = true;
    loadSaraminTemplate().catch(() => null).then((saved) => {
      if (!active) return;
      setSaraminTemplate(saved ?? null);
      setIsTemplateSaved(Boolean(saved));
    });
    return () => { active = false; };
  }, []);

  useEffect(() => {
    if (!saraminDownloadUrl) return;
    saraminDownloadRef.current?.click();
    return () => URL.revokeObjectURL(saraminDownloadUrl);
  }, [saraminDownloadUrl]);

  const onDrop = useCallback(async (acceptedFiles) => {
    if (!acceptedFiles.length) return;
    const collected = [];
    const unreadableArchives = [];

    for (const file of acceptedFiles) {
      if (file.name.startsWith('~$')) continue;
      const lowerFileName = file.name.toLowerCase();
      const sourcePath = normalizeRelativePath(file.webkitRelativePath, file.name);

      if (lowerFileName.endsWith('.pptx')) {
        collected.push(createUploadItem(file, sourcePath));
        continue;
      }

      if (lowerFileName.endsWith('.zip')) {
        try {
          const zip = await JSZip.loadAsync(file);
          const archiveItems = [];
          const archivePath = sourcePath.replace(/\.zip$/i, '');
          for (const entry of Object.values(zip.files)) {
            const name = entry.name.split('/').pop();
            if (entry.dir || !name.toLowerCase().endsWith('.pptx') || name.startsWith('~$')) continue;
            const blob = await entry.async('blob');
            const extractedFile = new File([blob], name, {
              type: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
            });
            archiveItems.push(createUploadItem(extractedFile, `${archivePath}/${entry.name}`));
          }
          collected.push(...archiveItems);
        } catch {
          unreadableArchives.push(sourcePath);
        }
      }
    }

    if (collected.length) {
      setFiles((prev) => [...prev, ...collected]);
      setSaraminResult(null);
    }
    const skipped = unreadableArchives.length
      ? '열 수 없는 ZIP ' + unreadableArchives.length + '개를 건너뛰었습니다: ' + unreadableArchives.join(', ')
      : '';
    setUploadNotice([
      !collected.length && '선택한 항목에 지원하는 PPTX가 없습니다.',
      skipped,
    ].filter(Boolean).join(' '));
  }, []);

  const handleSelection = (event) => {
    const input = event.currentTarget;
    const selected = Array.from(input.files || []);
    input.value = '';
    onDrop(selected);
  };

  const { getRootProps, getInputProps, isDragActive } = useDropzone({
    onDrop,
    noClick: true,
  });

  const startProcessing = async () => {
    if (!files.length) return;

    setIsProcessing(true);
    setResults([]);
    setCurrentIdx(-1);
    setProgress(0);

    const nextResults = [];

    for (let i = 0; i < files.length; i += 1) {
      setCurrentIdx(i);
      const upload = files[i];
      const parsed = await parsePptxProfile(upload.file, upload.sourceRelativePath);

      nextResults.push({
        ...parsed,
        sourceFolder: upload.sourceFolder,
        sourceRelativePath: upload.sourceRelativePath,
      });

      setResults([...nextResults]);
      setProgress(Math.round(((i + 1) / files.length) * 100));
    }

    setIsProcessing(false);
  };

  const handleDownload = async () => {
    if (!results.length) return;

    setIsDownloading(true);
    try {
      await downloadWorkbook(results);
    } finally {
      setIsDownloading(false);
    }
  };

  const downloadSaramin = async (templateFile) => {
    if (!files.length || isConvertingPpt) return;
    setSaraminProgress(0);
    setSaraminResult(null);
    if (templateFile) setTemplateMessage('');
    let failureTitle = '사람인 PPT 변환을 시작하지 못했습니다.';
    try {
      const { prepareSaraminTemplate, buildSaraminDownload } = await import('./lib/saraminPptx.js');
      failureTitle = templateFile ? '선택한 사람인 양식을 사용할 수 없습니다.' : '사람인 PPT 변환에 실패했습니다.';
      const template = templateFile ? await prepareSaraminTemplate(templateFile) : saraminTemplate;
      if (templateFile) {
        const saved = await saveSaraminTemplate(template).then(() => true, () => false);
        setSaraminTemplate(template);
        setIsTemplateSaved(saved);
        setTemplateMessage(saved ? '' : '이 브라우저에서는 양식을 저장할 수 없어 현재 탭에서만 사용할 수 있습니다.');
      }
      failureTitle = '사람인 PPT 변환에 실패했습니다.';
      const result = await buildSaraminDownload(template, files, setSaraminProgress);
      setSaraminResult({
        count: result.count,
        total: files.length,
        issues: result.issues,
        name: result.name,
        url: result.blob ? URL.createObjectURL(result.blob) : null,
      });
    } catch (error) {
      setSaraminResult({ failureTitle, detail: error?.message || '파일을 다시 선택해 주세요.' });
    } finally {
      setSaraminProgress(null);
    }
  };

  const clearTemplate = async () => {
    setSaraminTemplate(undefined);
    setTemplateMessage('');
    try {
      if (isTemplateSaved) await forgetSaraminTemplate();
      setSaraminTemplate(null);
      setIsTemplateSaved(false);
    } catch {
      setSaraminTemplate(saraminTemplate);
      setTemplateMessage('저장한 양식을 지우지 못했습니다.');
    }
  };

  const removeFile = (targetIndex) => {
    setFiles((prev) => prev.filter((_, index) => index !== targetIndex));
    setResults((prev) => prev.filter((_, index) => index !== targetIndex));
    setSaraminResult(null);
  };

  const clearAll = () => {
    setFiles([]);
    setUploadNotice('');
    setResults([]);
    setProgress(0);
    setCurrentIdx(-1);
    setIsProcessing(false);
    setIsDownloading(false);
    setSaraminResult(null);
  };

  const stats = useMemo(() => ({
    total: files.length,
    completed: results.filter((row) => !row.error).length,
    errors: results.filter((row) => row.error).length,
  }), [files.length, results]);

  return (
    <div className="card">
      <div className="header">
        <h1>위원 프로필 PPTX → Excel 추출기</h1>
        <p>
          학력은 학사·석사·박사 단위로 줄바꿈해 정리하고, 경력도 항목별 줄바꿈으로 내려받을 수 있도록
          엑셀 저장 형식을 개선한 버전입니다.
        </p>
      </div>

      <div className="guide-box">
        <strong>Excel 저장 양식</strong><br />
        프로필 요약과 IBK기업은행 양식으로 저장합니다.
      </div>

      <div className="upload-options">
        <button className="upload-option-btn" onClick={() => fileInputRef.current?.click()}>
          📁 파일/ZIP 선택
        </button>
        <button className="upload-option-btn" onClick={() => folderInputRef.current?.click()}>
          📂 폴더 선택
        </button>
        <input
          type="file"
          ref={fileInputRef}
          style={{ display: 'none' }}
          multiple
          onChange={handleSelection}
        />
        <input
          type="file"
          ref={folderInputRef}
          style={{ display: 'none' }}
          webkitdirectory="true"
          onChange={handleSelection}
        />
      </div>

      <div {...getRootProps()} className={`dropzone ${isDragActive ? 'dropzone-active' : ''}`}>
        <input {...getInputProps()} />
        <div>
          <div style={{ fontSize: '3rem', marginBottom: '1rem' }}>📄</div>
          <h3 style={{ marginBottom: '0.75rem' }}>PPTX 또는 ZIP 파일을 드래그해서 올려주세요</h3>
          <p style={{ color: 'var(--text-muted)', lineHeight: 1.7 }}>
            ZIP 내부의 PPTX도 자동 분리합니다. 폴더 선택 업로드 시 원본폴더와 원본상대경로를 함께 기록합니다.
            임시 파일(~$)은 제외합니다.
          </p>
        </div>
      </div>

      {uploadNotice && <p className="upload-notice" role="status">{uploadNotice}</p>}

      {files.length > 0 && (
        <div className="result-area">
          <div className="info-grid">
            <div className="stat-card">
              <div className="stat-value">{stats.total}</div>
              <div className="stat-label">업로드 파일</div>
            </div>
            <div className="stat-card">
              <div className="stat-value">{stats.completed}</div>
              <div className="stat-label">정상 추출</div>
            </div>
            <div className="stat-card">
              <div className="stat-value">{stats.errors}</div>
              <div className="stat-label">오류</div>
            </div>
          </div>

          <div className="action-row">
            <button className="btn-primary" disabled={isProcessing || isConvertingPpt} onClick={startProcessing}>
              {isProcessing ? '추출 중...' : '업데이트 버전 실행'}
            </button>
            <button
              className="btn-secondary"
              disabled={!results.length || isProcessing || isDownloading}
              onClick={handleDownload}
            >
              {isDownloading ? 'Excel 생성 중...' : '예쁘게 Excel 다운로드'}
            </button>
            <button
              className="btn-secondary"
              disabled={isProcessing || isDownloading || isConvertingPpt || saraminTemplate === undefined}
              onClick={() => saraminTemplate ? downloadSaramin() : saraminInputRef.current?.click()}
            >
              {isConvertingPpt
                ? (saraminProgress ? 'PPT 변환 중 ' + saraminProgress + ' / ' + files.length : '양식 확인 중...')
                : '사람인 PPT 변환'}
            </button>
            <input
              type="file"
              hidden
              ref={saraminInputRef}
              aria-label="빈 사람인 프로필 양식 4.2 선택"
              accept=".pptx"
              onChange={(event) => {
                const input = event.currentTarget;
                const template = input.files[0];
                input.value = '';
                if (template) downloadSaramin(template);
              }}
            />
            <button className="btn-secondary" disabled={isProcessing || isDownloading || isConvertingPpt} onClick={clearAll}>
              전체 초기화
            </button>
          </div>

          <div aria-live="polite">
            {templateMessage && <p className="saramin-result">{templateMessage}</p>}
            {isConvertingPpt && (
              <p className="saramin-result">
                {saraminProgress ? `사람인 변환 중: ${saraminProgress}/${files.length}건` : '사람인 양식 확인 중…'}
              </p>
            )}
            {saraminResult && (
              <div className="saramin-result">
                {saraminResult.failureTitle ? (
                  <p><strong>{saraminResult.failureTitle}</strong> {saraminResult.detail}</p>
                ) : (
                  <p>사람인 PPT 변환 {saraminResult.count}/{saraminResult.total}건 완료</p>
                )}
                {saraminDownloadUrl && (
                  <a ref={saraminDownloadRef} className="saramin-download" href={saraminDownloadUrl} download={saraminResult.name}>
                    {saraminResult.total === 1 ? '변환된 PPTX 다운로드' : '변환된 ZIP 다운로드'}
                  </a>
                )}
                {saraminResult.issues?.length > 0 && (
                  <details open={!saraminResult.count}>
                    <summary>확인 필요한 파일 {saraminResult.issues.length}건</summary>
                    <ul>
                      {saraminResult.issues.map((issue, index) => <li key={index}>{issue}</li>)}
                    </ul>
                  </details>
                )}
              </div>
            )}
          </div>

          {saraminTemplate && (
            <button
              className="btn-secondary saramin-template-reset"
              disabled={isConvertingPpt}
              onClick={clearTemplate}
            >
              {isTemplateSaved ? '저장한 사람인 양식 지우기' : '선택한 사람인 양식 지우기'}
            </button>
          )}

          {isProcessing && (
            <div className="progress-wrap">
              <div style={{ marginBottom: '0.5rem', color: 'var(--text-muted)' }}>
                {currentIdx + 1} / {files.length} · {files[currentIdx]?.file?.name || '분석 중'}
              </div>
              <div className="progress-bar-container">
                <div className="progress-bar" style={{ width: `${progress}%` }} />
              </div>
            </div>
          )}

          <div className="file-list">
            {files.map((upload, index) => {
              const status = index < results.length
                ? (results[index]?.error ? '오류' : '완료')
                : index === currentIdx
                  ? '처리중'
                  : '대기';
              const statusClass = index < results.length
                ? (results[index]?.error ? 'status-error' : 'status-success')
                : 'status-pending';

              return (
                <div className="file-item" key={`${upload.sourceRelativePath}-${index}`}>
                  <div>
                    <div>{upload.file.name}</div>
                    <div style={{ fontSize: '0.85rem', color: 'var(--text-muted)' }}>
                      {upload.sourceFolder} · {upload.sourceRelativePath}
                    </div>
                  </div>
                  <div style={{ display: 'flex', gap: '0.5rem', alignItems: 'center' }}>
                    <span className={`status-badge ${statusClass}`}>{status}</span>
                    {!isProcessing && !isConvertingPpt && (
                      <button
                        className="btn-secondary"
                        style={{ padding: '0.4rem 0.8rem' }}
                        onClick={() => removeFile(index)}
                      >
                        삭제
                      </button>
                    )}
                  </div>
                </div>
              );
            })}
          </div>

          {results.length > 0 && (
            <div className="data-preview">
              <table>
                <thead>
                  <tr>
                    <th>원본폴더</th>
                    <th>원본상대경로</th>
                    <th>검수태그</th>
                    <th>성명</th>
                    <th>현소속</th>
                    <th>최종학력</th>
                    <th>학력상세</th>
                    <th>경력상세</th>
                  </tr>
                </thead>
                <tbody>
                  {results.map((row, index) => (
                    <tr key={`${row.fileName}-${index}`}>
                      <td>{row.sourceFolder || EMPTY_VALUE}</td>
                      <td style={{ minWidth: '220px' }}>{row.sourceRelativePath || EMPTY_VALUE}</td>
                      <td style={{ minWidth: '180px' }}>{normalizeReviewTags(row.reviewTags)}</td>
                      <td>{row.name || EMPTY_VALUE}</td>
                      <td style={{ minWidth: '220px' }}>{row.affiliation || EMPTY_VALUE}</td>
                      <td style={{ minWidth: '220px' }}>{row.education || EMPTY_VALUE}</td>
                      <td style={{ whiteSpace: 'pre-line', minWidth: '280px' }}>
                        {bulletizeMultiline(row.educationDetails)}
                      </td>
                      <td style={{ whiteSpace: 'pre-line', minWidth: '320px' }}>
                        {bulletizeMultiline(row.careerDetails)}
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          )}
        </div>
      )}
    </div>
  );
}

export default App;
