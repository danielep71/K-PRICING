# 🌐 Project website

The public landing page of K-PRICING is [`index.html`](index.html). It says
what the project is, what it provides and what is planned, and links visitors
to the repository's own documentation, which stays the reference. It is not a
calculator and not a release: the add-in and the user manual are attached to
each [GitHub Release](https://github.com/danielep71/K-PRICING/releases).

## Files

| File | Holds |
| --- | --- |
| [`index.html`](index.html) | The page, with its CSS inline: no JavaScript, no external font, no build step |
| [`sitemap.xml`](sitemap.xml) | The page's address, and nothing else |
| `.nojekyll` | An empty file that tells GitHub Pages to publish the files as they are, without Jekyll |
| [`assets/social-preview.png`](assets/social-preview.png) | The image that link previews show, also the README banner |

## Publishing

GitHub Pages publishes the `docs/` folder of `main`. A change to the page
follows the normal flow: a task pull request into the active release branch,
then the integration of that branch into `main`. Pages then publishes it at
<https://danielep71.github.io/K-PRICING/>.

The owner turns Pages on once, in **Settings → Pages → Build and
deployment**: **Deploy from a branch**, branch `main`, folder `/docs`. Once the
address answers, the owner sets it as the **Website** of the repository's
**About** box.

Pages publishes every file under `docs/`, the Markdown included, as plain
files: it does not render Markdown. The page therefore links the repository's
documents on GitHub (`https://github.com/danielep71/K-PRICING/blob/main/...`),
where they are rendered.

## Maintenance

- **Agree with the repository.** Each statement on the page agrees with the
  README, the [user manual](user-manual/0.2.0/MANUAL.md) and the
  [methodology](methodology/README.md) on the same commit. What the page says
  about evidence keeps the [reference classes](methodology/TEST_CASES.md#reference-classes)
  apart: an `illustrative` value is never called validated.
- **No figures that change.** The page does not copy a number that changes
  from one release to the next, such as a count of functions, cases or tests;
  it links the document that holds it. The download link points to the latest
  release page, not to a file whose name carries a version.
- **At each release**, in the pull request of
  [step 1 of RELEASING.md](../RELEASING.md#1-finalize-the-changelog-and-version),
  update the release named on the page, the links to its user manual and the
  status of each layer.
- **Addresses.** The canonical URL, `og:url`, `og:image` and the sitemap name
  the same address; change them together if the repository or its address
  changes.
- **Checks.** `python tools/check_website.py`, part of **Repository
  integrity**, fails on a `<script>` or an inline event handler, a plain
  `http://` link, a local link or image that names no file under `docs/`, a
  link to a file or a heading of this repository that does not exist, and an
  address that disagrees with the canonical URL. It reads no external page;
  look at the page at desktop and phone widths, without JavaScript, before
  merging a change to its layout.
