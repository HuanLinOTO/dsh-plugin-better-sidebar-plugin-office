/**
 * Shared prop and copy types for the three Office renderer chunks.
 *
 * Type-only on purpose: the entry bundle and the chunks all import this
 * module, and an erased import creates no runtime module (and therefore no
 * shared chunk) in the built artifact.
 */
import type { OfficeKey } from './locales.ts';
/** One Office viewer chunk's props, all computed by the entry wrapper. */
export interface OfficeViewProps {
    /** Absolute URL of the better-sidebar `/sidebar/file` media route. */
    mediaUrl: string;
    /** Absolute URL of the same file's download route. */
    downloadUrl: string;
    /** Editor title (the file name). */
    title: string;
    /** Translate a copy key in the active locale. */
    t: (key: OfficeKey) => string;
    /** `office.module.css` class map injected by the entry bundle. */
    css: Record<string, string>;
}
