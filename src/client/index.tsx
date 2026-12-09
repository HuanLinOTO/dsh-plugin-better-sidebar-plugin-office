/**
 * Client half of @huanlin/dsh-plugin-better-sidebar-plugin-office: registers
 * the three Office file viewers (docx / xlsx / pptx) through better-sidebar's
 * `ctx.betterSidebar.registerFileViewer`. The descriptors are identical in
 * shape to the built-ins they replace (same viewer ids, exts, mediaUrl
 * strategy, priority 0) so existing files route the same way, and the Side
 * card settings inventory shows them with their own title + icon.
 *
 * This entry bundle holds no Office render library: each viewer's renderer
 * lives in its own package-local chunk (`lib/client.<name>.js`) and is fetched
 * by the DSH client-module loader only when a file of that type is first
 * opened. The lazy wrapper mirrors better-sidebar's `lazyChunkComponent`
 * loading/error affordances.
 */
import { createElement, type ComponentType } from 'react'
// Type-only: pulls better-sidebar's `declare module 'cordis'` Context merge
// (ctx.betterSidebar) and the FileViewerDescriptor type. Erased at build time,
// so it never reaches the client-bundle purity gate.
import type {} from 'dsh-better-sidebar/client'
import type { FileViewerDescriptor } from 'dsh-better-sidebar'
import { lazyOfficeComponent, loadOfficeChunk } from './lazy-office.tsx'
import { IconDocxOutline16, IconPptxOutline16, IconXlsxOutline16 } from './icons.tsx'
import { NS, attachBetterLocale, attachLocale, en, t, zh } from './locales.ts'
import { dicts } from './dictionaries.ts'
import { downloadUrl, mediaUrl, type SessionScope } from './urls.ts'
import css from './office.module.css'
import type { OfficeViewProps } from './office-types.ts'

/** The DSH LocaleRuntime face this plugin consumes (structural mirror; the
 *  `@deepseek-ai/dsh-client-locale` augmentation does not reach this bundle's
 *  cordis scope). */
type LocaleService = {
  getSnapshot(): { active: string }
  subscribe(fn: () => void): () => void
  register(ns: string, dicts: Record<string, Record<string, string>>): () => void
}

/** The better-locale override store face this plugin consumes (structural
 *  mirror of `BetterLocaleStore`; optional — absent when better-locale is
 *  not installed). */
type BetterLocaleStore = {
  getOverride(dshActive: string, ns: string, key: string): string | undefined
  register(ns: string, dicts: Record<string, Record<string, string>>): () => void
}

/** The client cordis surface `apply` uses (structural mirror of the runtime's
 *  ClientContext; only these two members are touched). */
export interface OfficeClientContext {
  effect(callback: () => void | (() => void), label?: string): () => void
  get(name: string): unknown
}

/** Services required before mounting: better-sidebar's client service + the
 *  DSH locale service (the viewer copy follows its active locale). */
export const inject = ['betterSidebar', 'locale']

/** Loaders for the three package-local chunks; each calls
 *  `require.async('./client.<name>.js')`. Module-level so the wrappers keep a
 *  stable identity across descriptor reads. */
const loadDocx = () => loadOfficeChunk('docx') as Promise<{ DocxView: ComponentType<OfficeViewProps> }>
const loadXlsx = () => loadOfficeChunk('xlsx') as Promise<{ XlsxView: ComponentType<OfficeViewProps> }>
const loadPptx = () => loadOfficeChunk('pptx') as Promise<{ PptxView: ComponentType<OfficeViewProps> }>

const LazyDocxView = lazyOfficeComponent(loadDocx, mod => mod.DocxView)
const LazyXlsxView = lazyOfficeComponent(loadXlsx, mod => mod.XlsxView)
const LazyPptxView = lazyOfficeComponent(loadPptx, mod => mod.PptxView)

/** Compute the props every chunked viewer receives from the entry bundle. */
function viewerProps(scope: SessionScope, path: string, title: string): OfficeViewProps {
  return {
    mediaUrl: mediaUrl(scope, path),
    downloadUrl: downloadUrl(scope, path),
    title,
    t,
    css,
  }
}

/** The three Office viewer descriptors (id / exts match the former built-ins). */
export function officeViewers(): readonly FileViewerDescriptor[] {
  return [
    {
      id: 'docx',
      title: () => t('viewerDocx'),
      icon: (size: number) => createElement(IconDocxOutline16, { size }),
      exts: ['docx'],
      fetchStrategy: 'mediaUrl',
      component: ({ scope, path, title }) => createElement(LazyDocxView, viewerProps(scope, path, title)),
    },
    {
      id: 'xlsx',
      title: () => t('viewerXlsx'),
      icon: (size: number) => createElement(IconXlsxOutline16, { size }),
      exts: ['xlsx'],
      fetchStrategy: 'mediaUrl',
      component: ({ scope, path, title }) => createElement(LazyXlsxView, viewerProps(scope, path, title)),
    },
    {
      id: 'pptx',
      title: () => t('viewerPptx'),
      icon: (size: number) => createElement(IconPptxOutline16, { size }),
      exts: ['pptx'],
      fetchStrategy: 'mediaUrl',
      component: ({ scope, path, title }) => createElement(LazyPptxView, viewerProps(scope, path, title)),
    },
  ]
}

/**
 * Client plugin body.
 * @param ctx - the client cordis context (betterSidebar + locale services).
 */
export function apply(ctx: OfficeClientContext): void {
  // The viewer copy follows the DSH i18n system: attach the locale service
  // so the module-level t()/zh-en chain resolves the Host-backed language
  // preference, register the plugin's dictionaries into the shared locale
  // registry. The disposers run on fiber disposal, so re-activation (HMR)
  // re-registers cleanly.
  const locale = (ctx as unknown as { locale: LocaleService }).locale
  attachLocale(locale)
  ctx.effect(() => locale.register(NS, { zh, en }), 'dsh-better-sidebar-plugin-office: dictionaries')

  // Opt-in third-language support through @huanlin/dsh-plugin-better-locale.
  // When that plugin is installed, it publishes `ctx.betterLocale` (the
  // override store) and patches LocaleRuntime.lookup to consult it. The
  // office copy registers its override dictionaries (see dictionaries.ts)
  // with the store so the patched lookup — and this plugin's own t(),
  // which mirrors the override-aware chain — can render the selected
  // override language. Absent the store, the zh/en chain runs unchanged.
  // Activation-order-safe: re-check ctx.get('betterLocale') on every locale
  // revision bump (better-locale bumps on activation + override switch).
  ctx.effect(() => {
    let dispose: (() => void) | undefined
    const sync = (): void => {
      dispose?.()
      dispose = undefined
      const store = ctx.get('betterLocale') as BetterLocaleStore | undefined
      attachBetterLocale(store)
      if (store !== undefined) {
        dispose = store.register(NS, dicts)
      }
    }
    sync()
    const unsubscribe = locale.subscribe(sync)
    return () => {
      unsubscribe()
      dispose?.()
      attachBetterLocale(undefined)
    }
  }, 'dsh-better-sidebar-plugin-office: better-locale lazy integration')

  const betterSidebar = (ctx as unknown as {
    betterSidebar?: { registerFileViewer(descriptor: FileViewerDescriptor): () => void }
  }).betterSidebar
  if (betterSidebar === undefined) return
  // Register through the service; the disposer unregisters on fiber disposal
  // (HMR-safe). Skipped when better-sidebar is absent (the whole plugin is a
  // viewer provider for its editor).
  for (const viewer of officeViewers()) {
    ctx.effect(() => betterSidebar.registerFileViewer(viewer), `dsh-better-sidebar-plugin-office: viewer ${viewer.id}`)
  }
}
