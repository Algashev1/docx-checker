import { useCallback, useEffect, useRef, useState } from 'react';
import { useNavigate } from 'react-router-dom';
import { api } from '../api';
import PagedDocumentView from '../components/PagedDocumentView';
import PdfDocumentView from '../components/PdfDocumentView';

// "2, 4-6, 9" <-> {2,4,5,6,9}, same page-range syntax as Word's print dialog.
function formatPageRanges(pages) {
  const sorted = Array.from(pages).sort((a, b) => a - b);
  if (sorted.length === 0) return '';
  const parts = [];
  let start = sorted[0];
  let prev = sorted[0];
  for (let i = 1; i <= sorted.length; i += 1) {
    const cur = sorted[i];
    if (cur === prev + 1) {
      prev = cur;
      continue;
    }
    parts.push(start === prev ? `${start}` : `${start}-${prev}`);
    if (cur !== undefined) {
      start = cur;
      prev = cur;
    }
  }
  return parts.join(', ');
}

function parsePageRanges(text, maxPage) {
  const result = new Set();
  const tokens = (text || '').split(',').map((t) => t.trim()).filter(Boolean);
  for (const token of tokens) {
    const rangeMatch = token.match(/^(\d+)\s*-\s*(\d+)$/);
    if (rangeMatch) {
      let a = Number(rangeMatch[1]);
      let b = Number(rangeMatch[2]);
      if (a > b) [a, b] = [b, a];
      for (let p = a; p <= b; p += 1) {
        if (p >= 1 && p <= maxPage) result.add(p);
      }
    } else if (/^\d+$/.test(token)) {
      const p = Number(token);
      if (p >= 1 && p <= maxPage) result.add(p);
    }
  }
  return result;
}

export default function DashboardPage() {
  const navigate = useNavigate();
  const fileInputRef = useRef(null);

  const [rulesets, setRulesets] = useState([]);
  const [rulesetId, setRulesetId] = useState('');
  const [dragOver, setDragOver] = useState(false);
  const [uploading, setUploading] = useState(false);
  const [document_, setDocument_] = useState(null);
  const [excludedPages, setExcludedPages] = useState(new Set());
  const [excludeInputValue, setExcludeInputValue] = useState('');
  const [pdfUnavailable, setPdfUnavailable] = useState(false);
  const [docColumns, setDocColumns] = useState(2);
  const [error, setError] = useState('');
  const [running, setRunning] = useState(false);
  const handlePdfUnavailable = useCallback(() => setPdfUnavailable(true), []);

  useEffect(() => {
    api
      .listRulesets()
      .then((rs) => {
        setRulesets(rs);
        if (rs.length > 0) setRulesetId(String(rs[0].id));
      })
      .catch((err) => setError(err.message));
  }, []);

  async function handleFile(file) {
    if (!file) return;
    setError('');
    setUploading(true);
    setDocument_(null);
    setExcludedPages(new Set());
    setPdfUnavailable(false);
    try {
      const doc = await api.uploadDocument(file);
      setDocument_(doc);
    } catch (err) {
      setError(err.message);
    } finally {
      setUploading(false);
    }
  }

  function onDrop(e) {
    e.preventDefault();
    setDragOver(false);
    const file = e.dataTransfer.files?.[0];
    handleFile(file);
  }

  // Checkboxes -> text input. Runs whenever excludedPages changes via the
  // checkboxes; the input's own edits go through commitExcludeInput below,
  // which also keeps this in sync, so there's no risk of clobbering
  // in-progress typing (typing alone never touches excludedPages).
  useEffect(() => {
    setExcludeInputValue(formatPageRanges(excludedPages));
  }, [excludedPages]);

  function togglePage(pageNum) {
    setExcludedPages((prev) => {
      const next = new Set(prev);
      if (next.has(pageNum)) next.delete(pageNum);
      else next.add(pageNum);
      return next;
    });
  }

  // Text input -> checkboxes.
  function commitExcludeInput() {
    if (!document_) return;
    const parsed = parsePageRanges(excludeInputValue, document_.page_count_approx);
    setExcludedPages(parsed);
    setExcludeInputValue(formatPageRanges(parsed));
  }

  async function handleRunCheck() {
    if (!document_ || !rulesetId) return;
    setError('');
    setRunning(true);
    try {
      const result = await api.runCheck({
        document_id: document_.id,
        ruleset_id: Number(rulesetId),
        excluded_pages: Array.from(excludedPages),
      });
      navigate(`/checks/${result.check_run.id}`);
    } catch (err) {
      setError(err.message);
    } finally {
      setRunning(false);
    }
  }

  return (
    <div>
      <h1>Личный кабинет</h1>
      {error && <div className="error-banner">{error}</div>}

      <div className="card">
        <h2>1. Загрузите документ (.doc / .docx)</h2>
        <div
          className={`upload-dropzone${dragOver ? ' dragover' : ''}`}
          onDragOver={(e) => {
            e.preventDefault();
            setDragOver(true);
          }}
          onDragLeave={() => setDragOver(false)}
          onDrop={onDrop}
          onClick={() => fileInputRef.current?.click()}
        >
          <input
            ref={fileInputRef}
            type="file"
            accept=".doc,.docx"
            onChange={(e) => handleFile(e.target.files?.[0])}
          />
          {uploading ? (
            <div className="upload-progress">
              <div className="spinner" />
              <p>Загрузка и разбор документа…</p>
            </div>
          ) : (
            <p>
              Перетащите файл сюда или нажмите, чтобы выбрать (.doc, .docx)
            </p>
          )}
        </div>

        {document_ && (
          <div style={{ marginTop: 16 }}>
            <p>
              <strong>Файл:</strong> {document_.original_filename}
              <br />
              <strong>{document_.pagination_method === 'rendered' ? 'Число страниц' : 'Примерное число страниц'}:</strong>{' '}
              {document_.page_count_approx}{' '}
              {document_.pagination_method === 'rendered' ? (
                <span className="badge ok">точная разбивка (рендер LibreOffice)</span>
              ) : (
                <span className="muted">
                  (оценка по разрывам страниц/разделов — LibreOffice недоступен на сервере, см. README)
                </span>
              )}
            </p>
          </div>
        )}
      </div>

      {document_ && (
        <div className="card">
          <h2>2. Выберите набор правил</h2>
          <div className="form-field" style={{ maxWidth: 480 }}>
            <select value={rulesetId} onChange={(e) => setRulesetId(e.target.value)}>
              {rulesets.map((rs) => (
                <option key={rs.id} value={rs.id}>
                  {rs.name}
                </option>
              ))}
            </select>
          </div>
          {rulesets.find((r) => String(r.id) === rulesetId)?.description && (
            <p className="muted">{rulesets.find((r) => String(r.id) === rulesetId).description}</p>
          )}

          <h2 style={{ marginTop: 24 }}>3. Выберите страницы для проверки (необязательно)</h2>
          <p className="muted">
            Замечания уровня документа (поля страницы, нумерация страниц) нельзя исключить по
            отдельной странице — они относятся ко всему документу.
          </p>

          <div className="form-field" style={{ maxWidth: 480 }}>
            <label>Исключить страницы (например: 2, 4-6, 9)</label>
            <input
              type="text"
              value={excludeInputValue}
              onChange={(e) => setExcludeInputValue(e.target.value)}
              onBlur={commitExcludeInput}
              onKeyDown={(e) => {
                if (e.key === 'Enter') {
                  e.preventDefault();
                  commitExcludeInput();
                  e.target.blur();
                }
              }}
              placeholder="Например: 2, 4-6, 9"
            />
          </div>

          <p className="muted">
            Будет проверено {document_.page_count_approx - excludedPages.size} из{' '}
            {document_.page_count_approx} страниц.
          </p>

          <button className="btn" onClick={handleRunCheck} disabled={running} style={{ marginBottom: 20 }}>
            {running ? 'Проверяем…' : 'Запустить проверку'}
          </button>

          <div className="doc-columns-control">
            <span className="muted">Страниц в строку:</span>
            <div className="btn-group">
              {[1, 2, 3, 4].map((n) => (
                <button
                  key={n}
                  type="button"
                  className={n === docColumns ? 'active' : ''}
                  onClick={() => setDocColumns(n)}
                >
                  {n}
                </button>
              ))}
            </div>
          </div>

          {document_.pagination_method === 'rendered' && !pdfUnavailable ? (
            <PdfDocumentView
              documentId={document_.id}
              paragraphs={document_.paragraphs}
              excludedPages={excludedPages}
              onTogglePage={togglePage}
              onUnavailable={handlePdfUnavailable}
              columns={docColumns}
            />
          ) : (
            <PagedDocumentView
              paragraphs={document_.paragraphs}
              excludedPages={excludedPages}
              onTogglePage={togglePage}
              columns={docColumns}
            />
          )}
        </div>
      )}
    </div>
  );
}
