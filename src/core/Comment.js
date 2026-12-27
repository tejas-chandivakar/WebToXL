// Cell comments / notes. In OOXML a "note" is the classic yellow sticky; a
// threaded comment is the newer conversation-thread form that lives in its own
// part. Phase 5 writes legacy notes (the most compatible form) with an author,
// text and optional size and style.

export class Comment {
  /**
   * @param {string} text   plain text (supports \n line breaks)
   * @param {object} [options]
   * @param {string} [options.author]  shown before the text ("Author: …")
   * @param {boolean} [options.showAuthor]  default true
   * @param {number} [options.width]   box width in points (default 100)
   * @param {number} [options.height]  box height in points (default 55)
   * @param {string} [options.fill]    note background color (default #FFFFE1)
   */
  constructor(text, options = {}) {
    if (typeof text !== 'string') throw new TypeError('Comment text must be a string');
    this.text = text;
    this.author = options.author ?? 'WebToXL';
    this.showAuthor = options.showAuthor !== false;
    this.width = Number.isFinite(options.width) ? options.width : 100;
    this.height = Number.isFinite(options.height) ? options.height : 55;
    this.fill = options.fill ?? '#FFFFE1';
    this.visible = options.visible === true;
  }
}

/** Sugar for `new Comment(...)`. */
export function comment(text, options) {
  return new Comment(text, options);
}
