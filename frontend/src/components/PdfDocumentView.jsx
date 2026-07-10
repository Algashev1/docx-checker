import { useEffect, useLayoutEffect, useRef, useState } from 'react';
import * as pdfjsLib from 'pdfjs-dist';
import pdfjsWorker from 'pdfjs-dist/build/pdf.worker.mjs?url';
import { api } from '../api';
import { severityOfParagraph } from '../utils/severity';

pdfjsLib.GlobalWorkerOptions.workerSrc = pdfjsWorker;

// Must match the grid `gap` set on .paged-document-view in App.css --
// used to derive each page's target render width when columns > 1.
const GRID_GAP_PX = 16;

function groupByPage(paragraphs) {
  const byPage = new Map();
  for (const p of paragraphs) {
    if (!byPage.has(p.page_number)) byPage.set(p.page_number, []);
    byPage.get(p.page_number).push(p);
  }
  return byPage;
}

export default function PdfDocumentView({
  documentId,
  paragraphs,
  issuesById = {},
  highlightedParagraphIndex = null,
  excludedPages = null,
  onTogglePage = null,
  onUnavailable = () => {},
  columns = 1,
  onParagraphClick = null,
}) {
  const containerRef = useRef(null);
  const [containerWidth, setContainerWidth] = useState(0);
  const [pdfDoc, setPdfDoc] = useState(null);
  const [loadFailed, setLoadFailed] = useState(false);

  useEffect(() => {
    let cancelled = false;
    setPdfDoc(null);
    setLoadFailed(false);
    (async () => {
      const bytes = await api.getDocumentPdfBytes(documentId);
      if (cancelled) return;
      if (!bytes) {
        setLoadFailed(true);
        onUnavailable();
        return;
      }
      try {
        const doc = await pdfjsLib.getDocument({ data: bytes }).promise;
        if (!cancelled) setPdfDoc(doc);
      } catch {
        if (!cancelled) {
          setLoadFailed(true);
          onUnavailable();
        }
      }
    })();
    return () => {
      cancelled = true;
    };
    // onUnavailable is expected to be referentially stable from the caller
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [documentId]);

  useLayoutEffect(() => {
    const el = containerRef.current;
    if (!el) return;
    const update = () => setContainerWidth(el.clientWidth);
    update();
    const observer = new ResizeObserver(update);
    observer.observe(el);
    return () => observer.disconnect();
  }, []);

  if (loadFailed) return null;

  if (!pdfDoc || !containerWidth) {
    return (
      <div ref={containerRef} className="pdf-page-loading">
        Загружаем и рендерим документ…
      </div>
    );
  }

  const byPage = groupByPage(paragraphs);
  const pageTargetWidth =
    columns > 1 ? (containerWidth - GRID_GAP_PX * (columns - 1)) / columns : containerWidth;

  return (
    <div ref={containerRef} className="paged-document-view" style={{ '--doc-cols': columns }}>
      {Array.from({ length: pdfDoc.numPages }, (_, i) => i + 1).map((pageNum) => (
        <PdfPage
          key={pageNum}
          pdfDoc={pdfDoc}
          pageNumber={pageNum}
          containerWidth={pageTargetWidth}
          paragraphs={byPage.get(pageNum) || []}
          issuesById={issuesById}
          highlightedParagraphIndex={highlightedParagraphIndex}
          isExcluded={excludedPages?.has(pageNum) ?? false}
          onTogglePage={onTogglePage}
          onParagraphClick={onParagraphClick}
        />
      ))}
    </div>
  );
}

function PdfPage({
  pdfDoc,
  pageNumber,
  containerWidth,
  paragraphs,
  issuesById,
  highlightedParagraphIndex,
  isExcluded,
  onTogglePage,
  onParagraphClick,
}) {
  const canvasRef = useRef(null);
  const renderTaskRef = useRef(null);
  const [renderedSize, setRenderedSize] = useState(null);

  useEffect(() => {
    let cancelled = false;
    setRenderedSize(null);

    (async () => {
      const page = await pdfDoc.getPage(pageNumber);
      if (cancelled) return;

      const baseViewport = page.getViewport({ scale: 1 });
      const scale = containerWidth / baseViewport.width;
      const viewport = page.getViewport({ scale });

      const canvas = canvasRef.current;
      if (!canvas) return;
      // Render the canvas backing store at devicePixelRatio so text stays
      // crisp on HiDPI screens, while the CSS size stays at the logical
      // (unscaled) viewport size -- the standard pdf.js HiDPI recipe.
      const outputScale = window.devicePixelRatio || 1;
      canvas.width = Math.floor(viewport.width * outputScale);
      canvas.height = Math.floor(viewport.height * outputScale);
      canvas.style.width = `${Math.floor(viewport.width)}px`;
      canvas.style.height = `${Math.floor(viewport.height)}px`;

      const ctx = canvas.getContext('2d');
      const transform = outputScale !== 1 ? [outputScale, 0, 0, outputScale, 0, 0] : null;

      if (renderTaskRef.current) renderTaskRef.current.cancel();
      const task = page.render({ canvasContext: ctx, viewport, transform });
      renderTaskRef.current = task;
      try {
        await task.promise;
      } catch (err) {
        if (err?.name === 'RenderingCancelledException') return;
        throw err;
      }
      if (!cancelled) setRenderedSize({ width: viewport.width, height: viewport.height });
    })();

    return () => {
      cancelled = true;
      if (renderTaskRef.current) renderTaskRef.current.cancel();
    };
  }, [pdfDoc, pageNumber, containerWidth]);

  const highlightedParagraph = paragraphs.find((p) => p.index === highlightedParagraphIndex);
  const pinpointMissing =
    !!highlightedParagraph && (!highlightedParagraph.boxes || highlightedParagraph.boxes.length === 0);

  return (
    <div
      className={`page-sheet${isExcluded ? ' page-sheet--excluded' : ''}${
        pinpointMissing ? ' page-sheet--pinpoint-missing' : ''
      }`}
    >
      <div className="page-sheet-header">
        <span>Страница {pageNumber}</span>
        {onTogglePage ? (
          <label className="page-toggle">
            <input
              type="checkbox"
              checked={isExcluded}
              onChange={() => onTogglePage(pageNumber)}
            />
            <span>Исключить</span>
          </label>
        ) : (
          isExcluded && <span className="badge doc-level">Исключено из проверки</span>
        )}
      </div>
      <div className="pdf-canvas-wrap">
        <canvas ref={canvasRef} />
        {isExcluded && <div className="pdf-exclude-overlay" />}
        {renderedSize &&
          paragraphs.flatMap((p) => {
            const sev = severityOfParagraph(p, issuesById);
            const isHighlighted = highlightedParagraphIndex === p.index;
            if (!sev && !isHighlighted) return [];
            const clickable = Boolean(sev && onParagraphClick);
            const handleClick = clickable ? () => onParagraphClick(p.index) : undefined;
            const classes = ['pdf-highlight-box'];
            if (sev) classes.push(`sev-${sev}`);
            if (isHighlighted) classes.push('highlighted');
            if (clickable) classes.push('clickable');
            if (!p.boxes || p.boxes.length === 0) {
              // LibreOffice/PyMuPDF couldn't locate this paragraph's exact
              // text on the page (line-wrap/hyphenation/formatting
              // mismatch) -- still render an anchor so clicking the issue
              // scrolls to the right page, even without a precise box.
              return [
                <div
                  key={`${p.index}-anchor`}
                  id={`paragraph-${p.index}`}
                  style={{ position: 'absolute', top: 0, left: 0, width: 1, height: 1 }}
                />,
              ];
            }
            return p.boxes.map(([x0, y0, x1, y1], boxIdx) => (
              <div
                key={`${p.index}-${boxIdx}`}
                id={boxIdx === 0 ? `paragraph-${p.index}` : undefined}
                className={classes.join(' ')}
                onClick={handleClick}
                style={{
                  left: `${x0 * renderedSize.width}px`,
                  top: `${y0 * renderedSize.height}px`,
                  width: `${(x1 - x0) * renderedSize.width}px`,
                  height: `${(y1 - y0) * renderedSize.height}px`,
                  pointerEvents: clickable ? 'auto' : undefined,
                }}
              />
            ));
          })}
      </div>
    </div>
  );
}
