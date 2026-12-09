import type { OfficeViewProps } from '../office-types.ts';
/**
 * Render a .docx file via docx-preview.
 * @param props - media/download URLs, title, translator, and the shared CSS class map.
 */
export declare function DocxView({ mediaUrl, downloadUrl, title, t, css }: OfficeViewProps): JSX.Element;
