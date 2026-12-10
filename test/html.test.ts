import { describe, expect, it } from 'vitest';
import { checkOutboundHtml, htmlToText, itemBody } from '../src/html.ts';

describe('checkOutboundHtml', () => {
  it('accepts simple formatting and plain links', () => {
    expect(() => checkOutboundHtml('<p>Hi <b>there</b>,<br>see <a href="https://example.com/a?b=1">this</a> or <a href="mailto:a@b.co">write</a>.</p><ul><li>one</li></ul>', 'body')).not.toThrow();
    expect(() => checkOutboundHtml('<table><tr><th colspan="2">A</th></tr><tr><td>1</td><td>2</td></tr></table>', 'body')).not.toThrow();
    expect(() => checkOutboundHtml('2 < 3 and 5 > 4', 'body')).not.toThrow();
  });

  it.each([
    ['<img src="https://evil.example/p.gif">', /<img> is not allowed/],
    ['<script>alert(1)</script>', /<script> is not allowed/],
    ['<p style="display:none">x</p>', /"style" on <p>/],
    ['<a href="javascript:alert(1)">x</a>', /links must start/],
    ['<a href="https://ok.example" onclick="x()">x</a>', /"onclick"/],
    ['<a href=//evil.example>x</a>', /links must start/],
    ['<p>x</p><!-- hidden -->', /comments/],
    ['<iframe src="https://x.example"></iframe>', /<iframe> is not allowed/],
    ['<link rel="stylesheet" href="https://x.example/a.css">', /<link> is not allowed/],
    ['<svg onload="x()">', /<svg> is not allowed/],
    ['<p>unfinished <b', /not closed properly/],
    ['<IMG SRC="x">', /<img> is not allowed/],
  ])('refuses %s', (html, message) => {
    expect(() => checkOutboundHtml(html, 'body')).toThrow(message);
  });
});

describe('itemBody', () => {
  it('passes text through unchecked and checks html', () => {
    expect(itemBody({ body: '<img> is just text here' })).toEqual({ contentType: 'text', content: '<img> is just text here' });
    expect(itemBody({})).toBeUndefined();
    expect(() => itemBody({ body: '<img src=x>', bodyType: 'html' })).toThrow(/<img>/);
  });
});

describe('htmlToText', () => {
  it('keeps the words and the line structure', () => {
    const html = '<html><head><style>p{color:red}</style></head><body><p>Hello&nbsp;<b>world</b> &amp; all</p><ul><li>one</li><li>two</li></ul><script>x()</script><!-- note --></body></html>';
    expect(htmlToText(html)).toBe('Hello world & all\n- one\n- two');
  });

  it('decodes numeric entities and survives bad ones', () => {
    expect(htmlToText('&#65;&#x42;&#xFFFFFFFF;&unknown;')).toBe('AB&unknown;');
  });
});
