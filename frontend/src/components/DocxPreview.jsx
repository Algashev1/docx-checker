import { useEffect, useRef, useState } from 'react';
import { renderAsync } from 'docx-preview';
import { api } from '../api';

export default function DocxPreview({ checkId }) {
  const containerRef = useRef(null);
  const [error, setError] = useState('');

  useEffect(() => {
    let cancelled = false;
    const container = containerRef.current;
    if (!container) return undefined;
    container.innerHTML = '';
    setError('');

    (async () => {
      try {
        const blob = await api.getCommentedDocx(checkId);
        if (cancelled) return;
        await renderAsync(blob, container, null, {
          className: 'docx-preview-document',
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
      } catch (err) {
        if (!cancelled) setError(err.message);
      }
    })();

    return () => {
      cancelled = true;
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
