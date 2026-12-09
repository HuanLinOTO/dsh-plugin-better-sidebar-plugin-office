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
import { type ComponentType, type ReactNode } from 'react';
import type { OfficeViewProps } from './office-types.ts';
/** A chunk module namespace, as resolved by `require.async('./client.<name>.js')`. */
export type ChunkModule = Record<string, unknown>;
/** One package-local chunk name. */
export type ChunkName = 'docx' | 'xlsx' | 'pptx';
/**
 * Package-local chunk specifiers. The build emits each one as
 * `lib/client.<name>.js`; the loader fetches it from
 * `/plugins/<pkg>/client.<name>.js?rev=<rev>` on first use.
 */
export declare const CHUNK_SPECS: Record<ChunkName, string>;
/** Load one package-local chunk through the factory's asynchronous require. */
export declare function loadOfficeChunk(name: ChunkName): Promise<unknown>;
/** Load the chunk module (the direct `require.async` call above). */
export type ChunkLoader<M extends ChunkModule> = () => Promise<M>;
/** Select the renderer component from a chunk module (must be module-level stable). */
export type ChunkPick<P, M extends ChunkModule> = (mod: M) => ComponentType<P> | undefined;
/**
 * Build a descriptor-compatible lazy wrapper around one chunk component.
 * @param load - module-level loader; a source `import()` the build turns into
 *   `require.async('./client.<name>.js')`.
 * @param pick - module-level selector for the chunk's renderer component.
 */
export declare function lazyOfficeComponent<P extends OfficeViewProps, M extends ChunkModule>(load: ChunkLoader<M>, pick: ChunkPick<P, M>): (props: P) => ReactNode;
