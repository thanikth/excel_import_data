# PressFill

## Run locally

- `npm run dev` starts the Vite development app and its article metadata endpoint.
- `npm run build` creates the production site in `dist`.
- `npm start` serves the production build and article metadata endpoint at `http://127.0.0.1:4174`.
- On Vercel, the `api/article-metadata.mjs` Serverless Function handles article metadata requests; `vercel.json` sets the build output and function timeout.

Excel files and pasted publication lists are processed in the browser. Publication entries can be pasted into the text area; their numbering is normalized to a continuous sequence in the output, regardless of gaps in the pasted numbering. Article URLs are sent to the same-origin Node API to read each page's title and publication date; those values are written to columns E and C in the template. Facebook, X/Twitter, and Instagram links (as well as publications named with the `Facebook x Twitter` suffix) use platform post embeds or post-body markup only, never the page or account name. X uses its public oEmbed endpoint; Facebook/Instagram use their public embed pages and explicitly marked caption/post fields when available. Only the headline or first main sentence is used, with hashtags and URLs excluded. Social headlines are sized to fit at most two lines in column E, using the template column width and font; an overlong headline is shortened at a word boundary and ends with an ellipsis. If the post body is unavailable or the platform requires login, column E is left blank and the page reports the issue; complete coverage cannot be guaranteed for private or access-restricted posts. The API only accepts same-origin HTTPS requests in production (localhost HTTP for local development) and rejects URLs that resolve to private or reserved network addresses.
