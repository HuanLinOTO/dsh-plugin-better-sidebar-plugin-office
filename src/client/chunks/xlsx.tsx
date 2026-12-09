/**
 * .xlsx renderer chunk (lazy): SheetJS parses the workbook and the Univer
 * sheets preset renders it (formula bar, sheet tabs, formula engine). The
 * Univer stylesheet rides the dsh-css-inline pipeline: importing it here
 * injects one `<style data-plugin-css>` tag when this chunk materializes,
 * and the tag id keeps a re-load idempotent.
 *
 * Unmounting calls `univer.dispose()`; without it the canvas, workers, and
 * DOM listeners leak.
 */
import { useEffect, useRef, useState } from 'react'
import * as XLSX from 'xlsx'
import { createUniver, LocaleType, mergeLocales } from '@univerjs/presets'
import { UniverSheetsCorePreset } from '@univerjs/preset-sheets-core'
import enUS from '@univerjs/preset-sheets-core/locales/en-US'
import zhCN from '@univerjs/preset-sheets-core/locales/zh-CN'
import '@univerjs/preset-sheets-core/lib/index.css'
import { xlsxWorkbookToUniver } from '../xlsx-to-univer.ts'
import type { OfficeViewProps } from '../office-types.ts'

/** Loading / ready / error state. */
type LoadState =
  | { status: 'loading' }
  | { status: 'ready' }
  | { status: 'error'; message: string }

/**
 * Render a .xlsx file via Univer.
 * @param props - media/download URLs, title, translator, and the shared CSS class map.
 */
export function XlsxView({ mediaUrl, downloadUrl, title, t, css }: OfficeViewProps): JSX.Element {
  const hostRef = useRef<HTMLDivElement>(null)
  const univerRef = useRef<{ dispose: () => void } | null>(null)
  const [load, setLoad] = useState<LoadState>({ status: 'loading' })

  useEffect(() => {
    let cancelled = false
    const host = hostRef.current
    if (host === null) return
    void (async () => {
      try {
        const response = await fetch(mediaUrl)
        if (cancelled) return
        if (!response.ok) {
          throw new Error(`HTTP ${response.status}`)
        }
        const buf = await response.arrayBuffer()
        if (cancelled) return

        // Locales pick the browser language; falls back to en-US.
        const isZh = typeof navigator !== 'undefined' && navigator.language.toLowerCase().startsWith('zh')
        const localePack = isZh ? zhCN : enUS

        const wb = XLSX.read(buf, { type: 'array' })
        const locale = isZh ? LocaleType.ZH_CN : LocaleType.EN_US
        const workbookData = xlsxWorkbookToUniver(wb, '0.25.1', locale)

        if (cancelled) return
        const { univer, univerAPI } = createUniver({
          locale,
          locales: { [locale]: mergeLocales(localePack) },
          presets: [UniverSheetsCorePreset({ container: host })],
        })
        univerRef.current = univer
        univerAPI.createWorkbook(workbookData)
        if (!cancelled) setLoad({ status: 'ready' })
      } catch (error) {
        if (!cancelled) {
          try {
            univerRef.current?.dispose()
          } catch {
            // Partially initialized instance — ignore disposal errors.
          }
          univerRef.current = null
          host.innerHTML = ''
          setLoad({ status: 'error', message: error instanceof Error ? error.message : String(error) })
        }
      }
    })()
    return () => {
      cancelled = true
      // Critical: dispose the Univer instance (canvas + workers + listeners).
      try {
        univerRef.current?.dispose()
      } catch {
        // Already torn down — ignore.
      }
      univerRef.current = null
      // Clear the host in case dispose left DOM behind.
      if (host !== null) host.innerHTML = ''
    }
  }, [mediaUrl])

  return (
    <div className={css.editorXlsx} aria-label={title}>
      {/* Univer exclusively owns this element's descendants. React only owns
          the sibling overlay, so Univer cannot remove a React child. */}
      <div className={css.editorSheetHost} ref={hostRef} />
      {load.status !== 'ready' && (
        <div className={css.editorOfficeOverlay}>
          {load.status === 'loading' && <div className={css.editorPlaceholder}>{t('loading')}</div>}
          {load.status === 'error' && (
            <BinaryFallback downloadUrl={downloadUrl} message={load.message} t={t} css={css} />
          )}
        </div>
      )}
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
