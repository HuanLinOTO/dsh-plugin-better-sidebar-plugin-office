import type { FileViewerDescriptor } from 'dsh-better-sidebar';
/** The client cordis surface `apply` uses (structural mirror of the runtime's
 *  ClientContext; only these two members are touched). */
export interface OfficeClientContext {
    effect(callback: () => void | (() => void), label?: string): () => void;
    get(name: string): unknown;
}
/** Services required before mounting: better-sidebar's client service + the
 *  DSH locale service (the viewer copy follows its active locale). */
export declare const inject: string[];
/** The three Office viewer descriptors (id / exts match the former built-ins). */
export declare function officeViewers(): readonly FileViewerDescriptor[];
/**
 * Client plugin body.
 * @param ctx - the client cordis context (betterSidebar + locale services).
 */
export declare function apply(ctx: OfficeClientContext): void;
