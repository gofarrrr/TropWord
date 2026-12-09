/**
 * R6: Read-only `.redline.docx` viewer using `@stll/folio-react` in `mode="viewing"`.
 * Strictly read-only: no autosave, no editor-save POSTs, no flush/hold WebSocket hooks,
 * no toolbar, no editing surface mutations.
 */
import { forwardRef, useEffect, useImperativeHandle, useRef, useState } from 'react';
import { IntlProvider } from 'use-intl';
import { DocxEditor, type DocxEditorRef } from '@stll/folio-react';
import { messages as plMessages } from '@stll/folio-react/messages/pl';
import '@stll/folio-react/editor.css';
import { hubClient } from '../api/hub-client';

export interface RedlinePreviewHandle {
  scrollToParaId(paraId: string): boolean;
}

interface RedlinePreviewViewProps {
  fileName: string;
  bytesUrl: string;
  onNotice(message: string, kind?: 'info' | 'error'): void;
}

export const RedlinePreviewView = forwardRef<RedlinePreviewHandle, RedlinePreviewViewProps>(
  function RedlinePreviewView({ fileName, bytesUrl, onNotice }, ref) {
    const editorRef = useRef<DocxEditorRef>(null);
    const noticeRef = useRef(onNotice);
    noticeRef.current = onNotice;
    const [buffer, setBuffer] = useState<ArrayBuffer | null>(null);
    const [loadError, setLoadError] = useState<string | null>(null);

    useImperativeHandle(ref, () => ({
      scrollToParaId(paraId: string): boolean {
        const prevActive = document.activeElement instanceof HTMLElement ? document.activeElement : null;
        const keepOutsideEditor = !prevActive?.closest?.('.ProseMirror');
        const ok = editorRef.current?.scrollToParaId(paraId) ?? false;
        if (ok && keepOutsideEditor) {
          const restoreOutsideEditor = () => {
            if (!document.activeElement?.closest?.('.ProseMirror')) return;
            if (
              prevActive &&
              prevActive !== document.body &&
              prevActive !== document.documentElement &&
              prevActive.isConnected &&
              !prevActive.closest('.ProseMirror')
            ) {
              prevActive.focus({ preventScroll: true });
            }
            if (document.activeElement?.closest?.('.ProseMirror')) {
              (document.activeElement as HTMLElement).blur();
            }
          };
          restoreOutsideEditor();
          window.requestAnimationFrame(restoreOutsideEditor);
        }
        return ok;
      },
    }));

    useEffect(() => {
      let cancelled = false;
      setBuffer(null);
      setLoadError(null);
      void hubClient
        .getRedlinePreviewBytes(bytesUrl)
        .then((buf) => {
          if (cancelled) return;
          setBuffer(buf);
        })
        .catch((err) => {
          if (cancelled) return;
          const msg = err instanceof Error ? err.message : 'Nie udało się wczytać pliku porównania.';
          setLoadError(msg);
          noticeRef.current(msg, 'error');
        });
      return () => {
        cancelled = true;
      };
    }, [bytesUrl]);

    if (loadError) {
      return (
        <div role="alert" className="flex-1 min-w-0 p-6 text-danger text-ui" data-testid="redline-preview-error">
          {loadError}
        </div>
      );
    }

    if (!buffer) {
      return (
        <div className="flex-1 min-w-0 p-6 text-label text-muted" data-testid="redline-preview-loading">
          Wczytywanie podglądu porównania {fileName}…
        </div>
      );
    }

    return (
      <div
        className="flex-1 min-w-0 min-h-0 flex flex-col overflow-hidden"
        data-testid="redline-preview-view"
        data-redline-file={fileName}
      >
        <div className="relative flex-1 min-w-0 min-h-0 lexdocx-folio-readonly overflow-hidden">
          <style>{'.lexdocx-folio-readonly [aria-label="Przyjmij zmianę"], .lexdocx-folio-readonly [aria-label="Odrzuć zmianę"] { display: none !important; }'}</style>
          <IntlProvider locale="pl" messages={plMessages as never}>
            <DocxEditor
              key={bytesUrl}
              ref={editorRef}
              accessibleName={`Podgląd porównania (tylko do odczytu): ${fileName}`}
              documentBuffer={buffer}
              mode="viewing"
              showToolbar={false}
              showReviewControls={false}
              showHeaderFooterEditing={false}
              autoOpenReviewSidebar={false}
              onError={(error) => noticeRef.current(error.message, 'error')}
            />
          </IntlProvider>
        </div>
      </div>
    );
  },
);
