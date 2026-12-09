import type { OfficeViewProps } from '../office-types.ts';
/**
 * Render a .pptx file with slide navigation.
 * @param props - media/download URLs, title, translator, and the shared CSS class map.
 */
export declare function PptxView({ mediaUrl, downloadUrl, title, t, css }: OfficeViewProps): JSX.Element;
