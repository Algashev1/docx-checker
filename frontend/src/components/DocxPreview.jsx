import { useEffect, useRef, useState } from 'react';
import { renderAsync } from 'docx-preview';
import { api } from '../api';

export default function DocxPreview({ checkId }) {
  const containerRef = useRef(null);
  const [error, setError] = useState('');
  const [commentsFallback, setCommentsFallback] = useState(false);

  useEffect(() => {
    let cancelled = false;
    let removeScaleListener = () => {};
    const container = containerRef.current;
    if (!container) return undefined;
    container.innerHTML = '';
    setError('');
    setCommentsFallback(false);

    (async () => {
      try {
        const blob = await api.getCommentedDocx(checkId);
        if (cancelled) return;

        const applyScale = () => {
          const wrapper = container.querySelector('.docx-wrapper');
          const page = wrapper?.querySelector('section.docx');
          if (!wrapper || !page) return;
          const pageWidth = page.offsetWidth || page.getBoundingClientRect().width;
          const available = container.clientWidth - 24;
          if (pageWidth > available && available > 0) {
            wrapper.style.zoom = String(available / pageWidth);
          } else {
            wrapper.style.zoom = '';
          }
        };

        const renderWithComments = async (renderComments) => {
          container.innerHTML = '';
          await renderAsync(blob, container, null, {
            inWrapper: true,
            breakPages: true,
            ignoreWidth: false,
            ignoreHeight: false,
            renderHeaders: true,
            renderFooters: true,
            renderFootnotes: true,
            renderComments,
            useBase64URL: true,
          });
        };

        try {
          await renderWithComments(true);
        } catch {
          // docx-preview 0.4.x can crash on some comment XML structures.
          // The document itself is still useful; comments remain in the
          // right-hand panel of the result page.
          await renderWithComments(false);
          setCommentsFallback(true);
        }
        if (cancelled) return;

        applyScale();
        window.addEventListener('resize', applyScale);
        removeScaleListener = () => window.removeEventListener('resize', applyScale);
      } catch (err) {
        if (!cancelled) setError(err.message);
      }
    })();

    return () => {
      cancelled = true;
      removeScaleListener();
      if (container) container.innerHTML = '';
    };
  }, [checkId]);

  return (
    <div className="docx-preview">
      {error && <div className="error-banner">{error}</div>}
      {commentsFallback && !error && (
        <p className="muted docx-comments-fallback">
          Комментарии Word не удалось отрисовать внутри страницы — они показаны
          в списке справа.
        </p>
      )}
      <div ref={containerRef} />
    </div>
  );
}
