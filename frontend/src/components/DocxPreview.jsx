import { useEffect, useRef, useState } from 'react';
import { renderAsync } from 'docx-preview';
import { api } from '../api';

export default function DocxPreview({ checkId }) {
  const containerRef = useRef(null);
  const [error, setError] = useState('');

  useEffect(() => {
    let cancelled = false;
    let removeScaleListener = () => {};
    const container = containerRef.current;
    if (!container) return undefined;
    container.innerHTML = '';
    setError('');

    (async () => {
      try {
        const blob = await api.getCommentedDocx(checkId);
        if (cancelled) return;
        await renderAsync(blob, container, null, {
          inWrapper: true,
          breakPages: true,
          ignoreWidth: false,
          ignoreHeight: false,
          renderHeaders: true,
          renderFooters: true,
          renderFootnotes: true,
          renderComments: true,
          useBase64URL: true,
        });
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
      <div ref={containerRef} />
    </div>
  );
}
