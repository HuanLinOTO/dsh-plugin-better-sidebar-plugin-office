import '@univerjs/preset-sheets-core/lib/index.css';
import type { OfficeViewProps } from '../office-types.ts';
/**
 * Render a .xlsx file via Univer.
 * @param props - media/download URLs, title, translator, and the shared CSS class map.
 */
export declare function XlsxView({ mediaUrl, downloadUrl, title, t, css }: OfficeViewProps): JSX.Element;
