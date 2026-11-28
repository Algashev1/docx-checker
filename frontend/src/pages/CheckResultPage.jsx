import { useCallback, useEffect, useState } from 'react';
import { useParams } from 'react-router-dom';
import { api } from '../api';
import PagedDocumentView from '../components/PagedDocumentView';
import PdfDocumentView from '../components/PdfDocumentView';
import DocxPreview from '../components/DocxPreview';

const SEVERITY_LABEL = { error: 'Ошибка', warning: 'Предупреждение', info: 'Инфо' };

export default function CheckResultPage() {
  const { id } = useParams();
  const [data, setData] = useState(null);
  const [error, setError] = useState('');
  const [highlighted, setHighlighted] = useState(null);
  const [selectedIssueId, setSelectedIssueId] = useState(null);
  const [pdfUnavailable, setPdfUnavailable] = useState(false);
  const [downloadingComments, setDownloadingComments] = useState(false);
  const [downloadError, setDownloadError] = useState('');
  const [updatingIssueId, setUpdatingIssueId] = useState(null);
  const [actionError, setActionError] = useState('');
  const [driveStatus, setDriveStatus] = useState(null);
  const [driveSaving, setDriveSaving] = useState(false);
  const [driveError, setDriveError] = useState('');
  const [driveLink, setDriveLink] = useState('');
  const [viewMode, setViewMode] = useState('commented');
  const handlePdfUnavailable = useCallback(() => setPdfUnavailable(true), []);

  useEffect(() => {
    api.googleStatus().then(setDriveStatus).catch(() => setDriveStatus(null));
  }, []);

  useEffect(() => {
    setData(null);
    setError('');
    setPdfUnavailable(false);
    api
      .getCheck(id)
      .then((result) => {
        setData(result);
        setViewMode(result.document_pagination_method === 'rendered' ? 'pdf' : 'commented');
      })
      .catch((err) => setError(err.message));
  }, [id]);

  if (error) return <div className="error-banner">{error}</div>;
  if (!data) return <div className="page-loading">Загрузка результата…</div>;

  const { check_run, issues, paragraphs, document_filename, ruleset_name, document_pagination_method } = data;
  const activeIssues = issues.filter((issue) => !issue.ignored);
  const ignoredIssues = issues.filter((issue) => issue.ignored);
  const issuesById = Object.fromEntries(activeIssues.map((i) => [i.id, i]));
  const allIgnored = activeIssues.length === 0 && ignoredIssues.length > 0;
  const ok = activeIssues.length === 0;

  function scrollToParagraph(paragraphIndex) {
    setHighlighted(paragraphIndex);
    const el = window.document.getElementById(`paragraph-${paragraphIndex}`);
    if (el) el.scrollIntoView({ behavior: 'smooth', block: 'center' });
  }

  function scrollToIssue(issueId) {
    setSelectedIssueId(issueId);
    const el = window.document.getElementById(`issue-${issueId}`);
    if (el) el.scrollIntoView({ behavior: 'smooth', block: 'center' });
  }

  function handleParagraphClick(paragraphIndex) {
    setHighlighted(paragraphIndex);
    const para = paragraphs.find((p) => p.index === paragraphIndex);
    if (para?.issue_ids?.length) {
      scrollToIssue(para.issue_ids[0]);
    }
  }

  async function downloadCommentedDocx() {
    setDownloadingComments(true);
    setDownloadError('');
    try {
      const blob = await api.getCommentedDocx(id);
      const url = URL.createObjectURL(blob);
      const link = document.createElement('a');
      link.href = url;
      link.download = `${document_filename.replace(/\.docx$/i, '')}_с_замечаниями.docx`;
      document.body.appendChild(link);
      link.click();
      link.remove();
      URL.revokeObjectURL(url);
    } catch (err) {
      setDownloadError(err.message);
    } finally {
      setDownloadingComments(false);
    }
  }

  async function toggleIssueIgnored(issue) {
    setUpdatingIssueId(issue.id);
    setActionError('');
    try {
      const updated = await api.setIssueIgnored(id, issue.id, !issue.ignored);
      setData(updated);
    } catch (err) {
      setActionError(err.message);
    } finally {
      setUpdatingIssueId(null);
    }
  }

  async function saveToGoogleDrive() {
    const folder = window.prompt(
      'Ссылка на папку Google Диска (или её ID). Файл появится в этой папке:',
      localStorage.getItem('google_folder_id') || '',
    );
    if (!folder) return;
    setDriveSaving(true);
    setDriveError('');
    setDriveLink('');
    try {
      const result = await api.googleSaveCheck(id, folder);
      setDriveLink(result.web_view_link || '');
      if (folder.includes('/folders/')) {
        const match = folder.match(/\/folders\/([A-Za-z0-9_-]+)/);
        if (match) localStorage.setItem('google_folder_id', match[1]);
      } else {
        localStorage.setItem('google_folder_id', folder);
      }
    } catch (err) {
      setDriveError(err.message);
    } finally {
      setDriveSaving(false);
    }
  }

  function renderIssue(issue) {
    return (
      <div
        key={issue.id}
        id={`issue-${issue.id}`}
        className={`issue-card${issue.id === selectedIssueId ? ' selected' : ''}${issue.ignored ? ' ignored' : ''}`}
        onClick={() => {
          setSelectedIssueId(issue.id);
          if (issue.paragraph_index >= 0) scrollToParagraph(issue.paragraph_index);
        }}
      >
        <div className="issue-rule">
          <span className={`badge ${issue.severity}`}>{SEVERITY_LABEL[issue.severity]}</span>{' '}
          {issue.rule_code}
        </div>
        <div className="issue-message">{issue.message}</div>
        <div className="issue-meta">
          {issue.page_number != null ? (
            <>Страница {issue.page_number}</>
          ) : (
            <span className="badge doc-level">весь документ</span>
          )}
          {issue.excerpt && <> · «{issue.excerpt}»</>}
        </div>
        <div className="issue-actions">
          <button
            type="button"
            className="link-button"
            disabled={updatingIssueId === issue.id}
            onClick={(event) => {
              event.stopPropagation();
              toggleIssueIgnored(issue);
            }}
          >
            {issue.ignored ? 'Вернуть в проверку' : 'Не считать ошибкой'}
          </button>
        </div>
      </div>
    );
  }

  return (
    <div>
      <h1>Результат проверки</h1>
      <p className="muted">
        Документ: <strong>{document_filename}</strong> · Набор правил:{' '}
        <strong>{ruleset_name}</strong> · Дата:{' '}
        {new Date(check_run.created_at).toLocaleString('ru-RU')}
        {check_run.excluded_pages?.length > 0 && (
          <>
            {' '}
            · Исключённые страницы: {check_run.excluded_pages.join(', ')}
          </>
        )}
      </p>

      {ok ? (
        <div className="result-banner ok">
          {allIgnored
            ? 'Все замечания исключены из проверки.'
            : 'Всё хорошо, ошибок не найдено.'}
        </div>
      ) : (
        <div className="result-banner issues">
          Найдено {check_run.summary.errors || 0} ошибок, {check_run.summary.warnings || 0}{' '}
          предупреждений, {check_run.summary.info || 0} информационных замечаний.
        </div>
      )}

      {activeIssues.length > 0 && (
        <div className="result-actions">
          <button
            type="button"
            className="btn secondary"
            onClick={downloadCommentedDocx}
            disabled={downloadingComments}
          >
            {downloadingComments ? 'Формируем документ…' : 'Скачать DOCX с комментариями'}
          </button>
          {downloadError && <span className="download-error">{downloadError}</span>}
          {driveStatus?.connected && (
            <button
              type="button"
              className="btn secondary"
              onClick={saveToGoogleDrive}
              disabled={driveSaving}
            >
              {driveSaving ? 'Сохраняем…' : 'Сохранить на Google Диск'}
            </button>
          )}
          {driveError && <span className="download-error">{driveError}</span>}
          {driveLink && (
            <a href={driveLink} target="_blank" rel="noreferrer">
              Открыть файл на Google Диске
            </a>
          )}
        </div>
      )}
      {actionError && <div className="download-error">{actionError}</div>}

      <div className="result-columns">
        <div className="document-view">
          {activeIssues.length > 0 && (
            <div className="view-switch">
              {document_pagination_method === 'rendered' && !pdfUnavailable && (
                <button
                  type="button"
                  className={viewMode === 'pdf' ? 'active' : ''}
                  onClick={() => setViewMode('pdf')}
                >
                  PDF с подсветкой
                </button>
              )}
              <button
                type="button"
                className={viewMode === 'commented' ? 'active' : ''}
                onClick={() => setViewMode('commented')}
              >
                Итоговый DOCX с ошибками
              </button>
              <button
                type="button"
                className={viewMode === 'source' ? 'active' : ''}
                onClick={() => setViewMode('source')}
              >
                Исходный вид
              </button>
            </div>
          )}
          {viewMode === 'pdf' &&
          document_pagination_method === 'rendered' &&
          !pdfUnavailable ? (
            <PdfDocumentView
              documentId={check_run.document_id}
              paragraphs={paragraphs}
              issuesById={issuesById}
              highlightedParagraphIndex={highlighted}
              excludedPages={new Set(check_run.excluded_pages || [])}
              onUnavailable={handlePdfUnavailable}
              onParagraphClick={handleParagraphClick}
            />
          ) : viewMode === 'commented' && activeIssues.length > 0 ? (
            <DocxPreview checkId={id} />
          ) : document_pagination_method === 'rendered' && !pdfUnavailable ? (
            <PdfDocumentView
              documentId={check_run.document_id}
              paragraphs={paragraphs}
              issuesById={issuesById}
              highlightedParagraphIndex={highlighted}
              excludedPages={new Set(check_run.excluded_pages || [])}
              onUnavailable={handlePdfUnavailable}
              onParagraphClick={handleParagraphClick}
            />
          ) : (
            <PagedDocumentView
              paragraphs={paragraphs}
              issuesById={issuesById}
              highlightedParagraphIndex={highlighted}
              excludedPages={new Set(check_run.excluded_pages || [])}
              onParagraphClick={handleParagraphClick}
            />
          )}
        </div>

        <div className="issues-panel">
          <h3>Список замечаний ({activeIssues.length})</h3>
          {activeIssues.length === 0 && (
            <p className="muted">
              {ignoredIssues.length > 0
                ? 'Все замечания исключены.'
                : 'Замечаний нет.'}
            </p>
          )}
          {activeIssues.map(renderIssue)}

          {ignoredIssues.length > 0 && (
            <details className="ignored-issues">
              <summary>
                Исключённые замечания ({ignoredIssues.length})
              </summary>
              <p className="muted ignored-hint">
                Они не подсвечиваются в документе и не попадают в DOCX с комментариями.
              </p>
              {ignoredIssues.map(renderIssue)}
            </details>
          )}
        </div>
      </div>
    </div>
  );
}
