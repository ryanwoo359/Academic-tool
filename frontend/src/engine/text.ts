// Clean text exported from learning platforms.
//
// Only formatting debris is removed - the words themselves are always kept:
//  * HTML tags such as <p>, </span>, <br>, <div class="x">, <!-- comments -->
//    (the text between tags stays; line-ending tags become line breaks)
//  * &nbsp; and the garbled "¬†" become a normal space
//  * the garbled "Äôs" (often "‚Äôs") is repaired to "'s"

// Real HTML tag names only, so plain text such as "x < 5" is never touched.
const HTML_TAGS =
  "a|abbr|address|article|aside|b|big|blockquote|body|br|caption|center|cite|code|col|" +
  "colgroup|dd|del|div|dl|dt|em|figcaption|figure|font|footer|h[1-6]|head|header|hr|html|" +
  "i|img|ins|kbd|label|li|mark|meta|nobr|o:p|ol|p|pre|q|s|section|small|span|strike|strong|" +
  "sub|sup|table|tbody|td|tfoot|th|thead|tr|tt|u|ul|wbr";
const TAG_RE = new RegExp(`<!--[\\s\\S]*?-->|</?(?:${HTML_TAGS})(?=[\\s/>])[^<>]*>`, "gi");
// Tags that end a line - turned into a line break so words don't run together.
const BREAK_TAG_RE = /<\s*(br|\/p|\/div|\/li|\/tr|\/h[1-6])\b[^<>]*>/gi;
const NBSP_RE = /&nbsp;?|¬†| /gi; // &nbsp;  "¬†"  a no-break space
const APOS_S_RE = /‚?Äôs/g; // "‚Äôs" or "Äôs"

const SPACES_RE = /[ \t]+/g;
const SPACE_AROUND_NEWLINE_RE = / *\n */g;
const EXTRA_BLANK_LINES_RE = /\n{3,}/g;

export function cleanText(text: string): string {
  return text
    .replace(BREAK_TAG_RE, "\n")
    .replace(TAG_RE, "")
    .replace(NBSP_RE, " ")
    .replace(APOS_S_RE, "'s")
    .replace(SPACES_RE, " ") //                 collapse runs of spaces
    .replace(SPACE_AROUND_NEWLINE_RE, "\n") //  trim spaces around line breaks
    .replace(EXTRA_BLANK_LINES_RE, "\n\n") //   at most one blank line in a row
    .trim();
}
