import { severityOfParagraph } from '../utils/severity';

export default function PagedDocumentView({
  paragraphs,
  issuesById = {},
  highlightedParagraphIndex = null,
  excludedPages = null,
  onTogglePage = null,
  columns = 1,
  onParagraphClick = null,
}) {
  if (!paragraphs || paragraphs.length === 0) {
    return <p className="muted">Нет текста для отображения.</p>;
  }

  const pageNumbers = [];
  const byPage = new Map();
  for (const p of paragraphs) {
    if (!byPage.has(p.page_number)) {
      byPage.set(p.page_number, []);
      pageNumbers.push(p.page_number);
    }
    byPage.get(p.page_number).push(p);
  }
  pageNumbers.sort((a, b) => a - b);

  return (
    <div className="paged-document-view" style={{ '--doc-cols': columns }}>
      {pageNumbers.map((pageNum) => {
        const isExcluded = excludedPages?.has(pageNum) ?? false;
        return (
          <div
            key={pageNum}
            className={`page-sheet${isExcluded ? ' page-sheet--excluded' : ''}`}
          >
            <div className="page-sheet-header">
              <span>Страница {pageNum}</span>
              {onTogglePage ? (
                <label className="page-toggle">
                  <input
                    type="checkbox"
                    checked={isExcluded}
                    onChange={() => onTogglePage(pageNum)}
                  />
                  <span>Исключить</span>
                </label>
              ) : (
                isExcluded && <span className="badge doc-level">Исключено из проверки</span>
              )}
            </div>
            <div className="page-sheet-body">
              {byPage.get(pageNum).map((p) => {
                const sev = severityOfParagraph(p, issuesById);
                const isEmpty = !p.text.trim();
                const clickable = Boolean(sev && onParagraphClick);
                const classes = ['paragraph-block'];
                if (isEmpty) classes.push('empty');
                if (isEmpty && sev) classes.push('empty-flagged');
                if (p.is_heading) classes.push('heading');
                if (sev) classes.push(`sev-${sev}`);
                if (highlightedParagraphIndex === p.index) classes.push('highlighted');
                if (clickable) classes.push('clickable');
                return (
                  <div
                    key={p.index}
                    id={`paragraph-${p.index}`}
                    className={classes.join(' ')}
                    onClick={clickable ? () => onParagraphClick(p.index) : undefined}
                  >
                    {p.text || ' '}
                  </div>
                );
              })}
            </div>
          </div>
        );
      })}
    </div>
  );
}
