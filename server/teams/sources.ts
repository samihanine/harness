/**
 * The sources of an answer (what it relied on) are its last block, written by the assistant as a markdown quote: the
 * chat shows a quote on its own background, and the bot sets it in a smaller size, not in italics. The title is in bold,
 * and the assistant puts the important elements (tables, filters, datasets) in bold itself.
 */
export function styleSources(html: string): string {
  const start = html.lastIndexOf("<blockquote>");
  if (start < 0 || !/<\/blockquote>\s*$/.test(html.slice(start))) return html;
  const quote = html
    .slice(start)
    .replace(/<p>\s*Sources\s*:?\s*<\/p>/, "<p><strong>Sources</strong></p>")
    .replace(/<p>([\s\S]*?)<\/p>/g, '<p><span style="font-size:11px">$1</span></p>');
  return html.slice(0, start) + "<p>&nbsp;</p>" + quote;
}
