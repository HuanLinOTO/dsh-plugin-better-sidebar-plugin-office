/**
 * .docx renderer chunk (lazy): docx-preview renders preserved
 * styles/images/tables into a container div and owns no canvas. Unmounting
 * clears the container so a reopen starts clean.
 *
 * This module is only fetched when a .docx file is first opened; the entry
 * bundle registers a lazy wrapper around {@link DocxView}.
 */
import { useEffect, useRef, useState } from 'react'
import { renderAsync } from 'docx-preview'
import type { OfficeViewProps } from '../office-types.ts'

/** Loading / ready / error state. */
type LoadState =
  | { status: 'loading' }
  | { status: 'ready' }
  | { status: 'error'; message: string }

/**
 * Render a .docx file via docx-preview.
 * @param props - media/download URLs, title, translator, and the shared CSS class map.
 */
export function DocxView({ mediaUrl, downloadUrl, title, t, css }: OfficeViewProps): JSX.Element {
  const viewportRef = useRef<HTMLDivElement>(null)
  const wrapRef = useRef<HTMLDivElement>(null)
  const [load, setLoad] = useState<LoadState>({ status: 'loading' })
  const [zoom, setZoom] = useState(100)

  useEffect(() => {
    let cancelled = false
    const container = viewportRef.current
    const wrap = wrapRef.current
    if (container === null || wrap === null) return
    setZoom(100)
    void (async () => {
      try {
        const response = await fetch(mediaUrl)
        if (cancelled) return
        if (!response.ok) {
          throw new Error(`HTTP ${response.status}`)
        }
        const buf = await response.arrayBuffer()
        if (cancelled) return
        // docx-preview ships its own CSS through the className option; the
        // wrapper div scopes its render output.
        await renderAsync(buf, wrap, undefined, {
          className: 'docx',
          inWrapper: true,
          ignoreWidth: false,
          ignoreHeight: false,
          breakPages: true,
          experimental: false,
        })
        if (!cancelled) setLoad({ status: 'ready' })
      } catch (error) {
        if (!cancelled) {
          setLoad({ status: 'error', message: error instanceof Error ? error.message : String(error) })
        }
      }
    })()
    return () => {
      cancelled = true
      // Tear down the rendered DOM so a reopen starts clean.
      if (wrap !== null) wrap.innerHTML = ''
    }
  }, [mediaUrl])

  useEffect(() => {
    const viewport = viewportRef.current
    if (viewport === null) return
    const onWheel = (event: WheelEvent): void => {
      if (!event.altKey) return
      event.preventDefault()
      const delta = event.deltaY < 0 ? 10 : -10
      setZoom(current => Math.max(50, Math.min(200, current + delta)))
    }
    viewport.addEventListener('wheel', onWheel, { passive: false })
    return () => { viewport.removeEventListener('wheel', onWheel) }
  }, [])

  return (
    <div className={css.editorDocx}>
      <div className={css.editorDocxViewport} ref={viewportRef}>
        {load.status === 'loading' && <div className={css.editorPlaceholder}>{t('loading')}</div>}
        {load.status === 'error' && (
          <BinaryFallback downloadUrl={downloadUrl} message={load.message} t={t} css={css} />
        )}
        {load.status !== 'error' && (
          <div
            className={css.editorDocxWrap}
            ref={wrapRef}
            aria-label={title}
            style={{ zoom: zoom / 100 }}
          />
        )}
      </div>
      <div className={css.editorDocxZoom}>
        <span className={css.editorDocxZoomHint}>{t('zoomHint')}</span>
        <input
          className={css.editorDocxZoomRange}
          type="range"
          min={50}
          max={200}
          step={10}
          value={zoom}
          aria-label={t('zoom')}
          onChange={(event) => { setZoom(Number(event.currentTarget.value)) }}
        />
        <span className={css.editorDocxZoomValue}>{zoom}%</span>
      </div>
    </div>
  )
}

/** Failure affordance: the reason plus a download link, so the file stays reachable. */
function BinaryFallback({ downloadUrl, message, t, css }: {
  downloadUrl: string
  message: string
  t: OfficeViewProps['t']
  css: OfficeViewProps['css']
}): JSX.Element {
  return (
    <div className={css.editorBinary}>
      <span className={css.editorBinaryNotice}>{message}</span>
      <a className={css.editorDownloadLink} href={downloadUrl} download>
        {t('downloadToView')}
      </a>
    </div>
  )
}
