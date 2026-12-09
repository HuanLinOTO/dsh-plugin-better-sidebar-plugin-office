/**
 * Lazy Office chunk wrapper: mirrors better-sidebar's `lazyChunkComponent` /
 * `LazyChunkView` contract (loading placeholder while the chunk script
 * arrives, readable error instead of a blank pane) but loads the chunk
 * through the DSH client-module loader's `require.async` rather than a
 * plugin-owned `/sidebar/bundle` route.
 *
 * The descriptor contract is `component: (props) => ReactNode`, and
 * better-sidebar renders descriptors both by calling them and through
 * `createElement`; the returned wrapper therefore contains no hooks. All
 * state lives in {@link LazyOfficeView}, which the wrapper creates.
 */
import { createElement, useEffect, useState, type ComponentType, type ReactNode } from 'react'
import type { OfficeViewProps } from './office-types.ts'

/** A chunk module namespace, as resolved by `require.async('./client.<name>.js')`. */
export type ChunkModule = Record<string, unknown>

/** One package-local chunk name. */
export type ChunkName = 'docx' | 'xlsx' | 'pptx'

/** The `dsh-client-modules` factory require face this bundle uses. */
declare const require: {
  async(spec: string, options?: { deps?: readonly string[] }): Promise<unknown>
}

/**
 * Package-local chunk specifiers. The build emits each one as
 * `lib/client.<name>.js`; the loader fetches it from
 * `/plugins/<pkg>/client.<name>.js?rev=<rev>` on first use.
 */
export const CHUNK_SPECS: Record<ChunkName, string> = {
  docx: './client.docx.js',
  xlsx: './client.xlsx.js',
  pptx: './client.pptx.js',
}

/** Load one package-local chunk through the factory's asynchronous require. */
export function loadOfficeChunk(name: ChunkName): Promise<unknown> {
  return require.async(CHUNK_SPECS[name])
}

/** Load the chunk module (the direct `require.async` call above). */
export type ChunkLoader<M extends ChunkModule> = () => Promise<M>

/** Select the renderer component from a chunk module (must be module-level stable). */
export type ChunkPick<P, M extends ChunkModule> = (mod: M) => ComponentType<P> | undefined

type LazyState<P> =
  | { status: 'loading' }
  | { status: 'error'; message: string }
  | { status: 'ready'; Component: ComponentType<P> }

interface LazyOfficeViewProps<P extends OfficeViewProps, M extends ChunkModule> {
  load: ChunkLoader<M>
  pick: ChunkPick<P, M>
  viewerProps: P
}

function LazyOfficeView<P extends OfficeViewProps, M extends ChunkModule>(
  { load, pick, viewerProps }: LazyOfficeViewProps<P, M>,
): ReactNode {
  const [state, setState] = useState<LazyState<P>>({ status: 'loading' })

  useEffect(() => {
    let cancelled = false
    setState({ status: 'loading' })
    load().then((mod) => {
      if (cancelled) return
      const Component = pick(mod)
      if (Component === undefined) {
        setState({ status: 'error', message: 'the Office viewer chunk did not export its component' })
        return
      }
      setState({ status: 'ready', Component })
    }).catch((error: unknown) => {
      if (cancelled) return
      setState({ status: 'error', message: error instanceof Error ? error.message : String(error) })
    })
    return () => { cancelled = true }
  }, [load, pick])

  const { css, t } = viewerProps
  if (state.status === 'loading') {
    return <div className={css.editorPlaceholder}>{t('loading')}</div>
  }
  if (state.status === 'error') {
    // Same affordance as the viewers' own file-error fallback: the reason plus
    // a download link, so a failed chunk still leaves the user a way to the file.
    return (
      <div className={css.editorBinary}>
        <span className={css.editorBinaryNotice}>{state.message}</span>
        <a className={css.editorDownloadLink} href={viewerProps.downloadUrl} download>
          {t('downloadToView')}
        </a>
      </div>
    )
  }
  return createElement(state.Component, viewerProps)
}

/**
 * Build a descriptor-compatible lazy wrapper around one chunk component.
 * @param load - module-level loader; a source `import()` the build turns into
 *   `require.async('./client.<name>.js')`.
 * @param pick - module-level selector for the chunk's renderer component.
 */
export function lazyOfficeComponent<P extends OfficeViewProps, M extends ChunkModule>(
  load: ChunkLoader<M>,
  pick: ChunkPick<P, M>,
): (props: P) => ReactNode {
  return (props: P) => createElement(
    LazyOfficeView as ComponentType<LazyOfficeViewProps<P, M>>,
    { load, pick, viewerProps: props },
  )
}
