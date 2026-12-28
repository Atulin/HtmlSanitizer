# HTML Sanitizer

Client-side HTML sanitizer for browsers. It uses the DOM (`DOMParser`) to parse and sanitize untrusted HTML, helping prevent XSS and unwanted markup in user-generated content.

- Written in TypeScript (ships ESM build + type definitions)
- Fast (DOM-based parsing, not regex)
- Small (~4.5 KB unminified, ~2.4 KB minified ESM build)
- Zero runtime dependencies

> **Important:** Always sanitize untrusted input on the server too. Never trust client-side sanitization alone.

## Install

```sh
npm install @angius/htmlsanitizer
```

## Usage

```ts
import { HtmlSanitizer } from "@angius/htmlsanitizer";

const sanitizer = new HtmlSanitizer();

sanitizer.SanitizeHtml("<div><script>alert('xss!')</script></div>");
// "<div></div>"

sanitizer.SanitizeHtml('<a onclick="alert(\'xss\')"></a>');
// "<a></a>"

sanitizer.SanitizeHtml('<a href="javascript:alert(\'xss\')"></a>');
// "<a></a>"
```

### Allow an element for a single call

Pass a CSS selector as the second argument to allow matching elements that would otherwise be removed:

```ts
sanitizer.SanitizeHtml('<input type="checkbox">', "input[type=checkbox]");
// '<input type="checkbox">'
```

### Filter elements with a callback

You can pass a filter function as the third argument. Return `true` to keep the element, `false` to remove it:

```ts
sanitizer.SanitizeHtml(
  '<a href="https://example.com">ok</a><a href="https://bad.example">no</a>',
  undefined,
  (el) => el.getAttribute("href") !== "https://bad.example",
);
// '<a href="https://example.com">ok</a>'
```

### Browser / ESM usage

The package is published as an ES module. In the browser, load it as a module:

```html
<script type="module">
  import { HtmlSanitizer } from "https://cdn.jsdelivr.net/npm/@angius/htmlsanitizer@latest/dist/HtmlSanitizer.min.js";

  const sanitizer = new HtmlSanitizer();
  const clean = sanitizer.SanitizeHtml("<p>Hello</p>");
</script>
```

## How it works

The sanitizer uses a [whitelisting](https://en.wikipedia.org/wiki/Whitelisting) approach: tags, attributes, CSS properties, URI attributes, and URL protocols that are not explicitly allowed are removed.

`FORM` and `GOOGLE-SHEETS-HTML-ORIGIN` nodes are converted to `div` elements instead of being dropped, so their contents are preserved.

## Configuration

`HtmlSanitizer` is configured per instance via whitelist objects (`Record<string, boolean>`):

- `tagWhitelist` — allowed HTML tag names (uppercase)
- `attributeWhitelist` — allowed attribute names (lowercase)
- `cssWhitelist` — allowed CSS properties
- `schemaWhiteList` — allowed URL protocols/schemas (e.g. `https:`)
- `uriAttributes` — attributes treated as URI-bearing (checked against `schemaWhiteList`)

```ts
const sanitizer = new HtmlSanitizer();

// Disallow a tag
sanitizer.tagWhitelist["TABLE"] = false;

// Allow a tag
sanitizer.tagWhitelist["SCRIPT"] = true;

// Allow an attribute
sanitizer.attributeWhitelist["class"] = true;
```

## Defaults

### Tags allowed by default

`A, ABBR, B, BLOCKQUOTE, BODY, BR, CENTER, CODE, DD, DIV, DL, DT, EM, FONT, H1, H2, H3, H4, H5, H6, HR, I, IMG, LABEL, LI, OL, P, PRE, SMALL, SOURCE, SPAN, STRONG, SUB, SUP, TABLE, TBODY, TR, TD, TH, THEAD, UL, U, VIDEO`

### Attributes allowed by default

`align, color, controls, height, href, id, src, style, target, title, type, width`

### CSS properties allowed by default

`align, background-color, color, font-size, font-weight, height, text-align, text-decoration, width`

### URL protocols allowed by default

`http:, https:, data:, m-files:, file:, ftp:, mailto:, pw:`

Allowed on URI attributes (`href`, `action`, `src`) to block values like `javascript:...`.

## Browser support

Requires a browser environment with `DOMParser` and DOM APIs. The published build targets modern ESM-capable browsers.

## Why?

> Why create a front-end HTML sanitizer if the input has to be sanitized on the server anyway?

Users often copy-paste messy HTML from Word, Outlook, or email clients that needs cleanup. It is also useful for cleaning WYSIWYG editor output, displaying rich content safely in a client app, or reducing the load on server-side sanitization.

## License

MIT

&copy; [Jitbit](https://www.jitbit.com/)
