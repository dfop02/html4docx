.. :changelog:

Release History
---------------

Unreleased
++++++++++

**Fixes**

- Rows of a nested table are no longer repeated as extra rows of the outer table. | `buihdk <https://github.com/buihdk>`_

1.3.1 (2026-12-09)
++++++++++++++++++

**Updates**

- Support ``margin-top`` and ``margin-bottom`` on paragraphs and headings, mapped to Word's spacing before/after. | `franklinbaldo <https://github.com/franklinbaldo>`_
- Support ``page-break-before: always`` and ``break-before: page`` on paragraphs and headings, mapped to Word's "page break before". | `franklinbaldo <https://github.com/franklinbaldo>`_

1.3.0 (2026-11-09)
++++++++++++++++++

**Security**

- Fixed SSRF (CWE-918) and arbitrary local file read (CWE-73 / CWE-22) when converting untrusted HTML through ``<img src>`` and ``<link rel="stylesheet" href>``. All versions up to and including 1.2.1 are affected. See `GHSA-xh3w-67hm-58x9 <https://github.com/dfop02/html4docx/security/advisories/GHSA-xh3w-67hm-58x9>`_ . | `dfop02 <https://github.com/dfop02>`_

  - Remote fetches are restricted to ``http`` and ``https``. ``file://``, ``ftp://`` and other schemes are refused, including through redirects.
  - Connections to non-public IPs (loopback, private, link-local/cloud metadata, reserved, multicast) are refused. The check runs on the connected IP for every redirect hop, which also prevents DNS rebinding.
  - Local files are confined to ``local-files-root``, with ``..`` and symlinks resolved first.
  - Each resource is capped at ``max-resource-bytes``.

**Breaking changes**

- Local files (paths and ``file://``) are disabled by default. Set ``parser.options['local-files-root']`` to the directory that may be read. Relative paths are now resolved against it instead of the current working directory.
- Resources on private network addresses (e.g. intranet servers) are blocked by default. Add them to ``parser.options['private-network-allowlist']``.
- ``HTTP_PROXY`` / ``HTTPS_PROXY`` environment variables are no longer honored when fetching remote resources.

**Updates**

- Resource fetching moved from ``html4docx.utils`` to the new ``html4docx.resources`` module. ``utils.fetch_image``, ``utils.fetch_image_data`` and ``utils.fetch_external_css`` are still importable for backward compatibility and accept an optional ``policy`` argument. | `dfop02 <https://github.com/dfop02>`_
- README: options reorganized, new external resources security and migration sections, and outdated examples fixed. | `dfop02 <https://github.com/dfop02>`_
- Add ``pytest-xdist`` to ``pyproject.toml`` and ``requirements_test.txt`` to speed up tests on CI. | `dfop02 <https://github.com/dfop02>`_
- Add Python 3.15 to the CI tests matrix and add 3.15 to the package classifiers. | `dfop02 <https://github.com/dfop02>`_

**Fixes**

- Malformed ``data:image`` URIs no longer raise an exception; the image is skipped and a warning is logged. | `dfop02 <https://github.com/dfop02>`_

**New Features**

- New options: ``allow-remote-resources``, ``allow-private-network``, ``private-network-allowlist``, ``local-files-root`` and ``max-resource-bytes``. | `dfop02 <https://github.com/dfop02>`_

1.2.1 (2026-10-19)
++++++++++++++++++

**Updates**
- Explicitly declare the setuptools build backend in `pyproject.toml`.

**Fixes**
- None

**New Features**
- None

1.2.0 (2026-08-16)
++++++++++++++++++

**Updates**

- Removed dead commented-out tests and tautological assertions. | `dfop02 <https://github.com/dfop02>`_
- Strengthened weak ``assertIsNotNone`` assertions to ``assertEqual`` with exact expected values. | `dfop02 <https://github.com/dfop02>`_
- Added 103 new tests covering compound selectors, CSS cascade, loading order, nested spans, @media skipping, and complex nesting scenarios. | `dfop02 <https://github.com/dfop02>`_

**Fixes**

- Inline styles (e.g. ``font-weight: normal``) now correctly override CSS rules instead of being overridden by them — the inline rule cleanup in ``handle_endtag`` was running before styles were applied. | `dfop02 <https://github.com/dfop02>`_
- CSS ``!important`` removal is now case-insensitive (``!IMPORTANT`` was detected but not stripped). | `dfop02 <https://github.com/dfop02>`_
- ``has_rules_for_element`` now correctly returns ``True`` for tag rules when ``attrs={}`` (empty dict was short-circuiting the check). | `dfop02 <https://github.com/dfop02>`_
- ``mark_element_used`` no longer iterates a string class character by character in the regex fallback path. | `dfop02 <https://github.com/dfop02>`_
- ``fetch_external_css`` no longer double-reads the HTTP response body (latin-1 fallback returned empty string). | `dfop02 <https://github.com/dfop02>`_
- ``_resolve_custom_style`` now uses the named ``logger`` instead of root ``logging``, keeping it silenceable. | `dfop02 <https://github.com/dfop02>`_
- Outer span CSS class styles are now applied to nested text (the CSS parser path only read the innermost span). | `dfop02 <https://github.com/dfop02>`_
- Nested spans no longer leak inline style rules — cleanup now reads ``data-inline-id`` from each span's own attrs instead of a shared dict entry. | `dfop02 <https://github.com/dfop02>`_
- Div inline styles are now cleaned up from the CSS parser when the div closes. | `dfop02 <https://github.com/dfop02>`_
- Removed ``_pending_styles`` / ``_pending_important_styles`` dead-code paths that set attributes never consumed. | `dfop02 <https://github.com/dfop02>`_
- Removed duplicate ``custom_style`` computation and ``self.tags[tag]`` assignment in ``handle_starttag``. | `dfop02 <https://github.com/dfop02>`_
- Table cell child parsers now share the parent's CSS parser so ``<style>``/``<link>`` rules apply inside cells. | `dfop02 <https://github.com/dfop02>`_

**New Features**

- Support for compound CSS selectors (``p.class``, ``div#id``, ``.a.b``) — previously stored under the wrong key and silently ignored. | `dfop02 <https://github.com/dfop02>`_
- ``@media``, ``@keyframes``, ``@import``, and other CSS at-rules are now skipped instead of being misparsed as regular rules. | `dfop02 <https://github.com/dfop02>`_
- ``<style>`` and ``<link rel="stylesheet">`` tags are now processed in document order so later declarations correctly override earlier ones (matching browser cascade behaviour). | `dfop02 <https://github.com/dfop02>`_


1.1.7 (2026-07-31)
++++++++++++++++++

**Updates**

- None

**Fixes**

- Non-breaking spaces (``&nbsp;``, U+00A0) and other non-ASCII spaces are no longer collapsed into ordinary spaces, so text kept deliberately on one line stays unbroken. | `Lynuxen <https://github.com/Lynuxen>`_

**New Features**

- None


1.1.6 (2026-06-24)
++++++++++++++++++

**Updates**

- Improve code quality with more Ruff linters

**Fixes**

- Fixes `#80 <https://github.com/dfop02/html4docx/issues/80>`_: Update logging to use module-level logger. | `dfop02 <https://github.com/dfop02>`_

**New Features**

- None


1.1.5 (2026-04-17)
++++++++++++++++++

**Updates**

- None

**Fixes**

- Fixes `#70 <https://github.com/dfop02/html4docx/issues/70>`_: malformed table overflow. | `dfop02 <https://github.com/dfop02>`_
- Fixes `#73 <https://github.com/dfop02/html4docx/issues/73>`_: Error parsing styles with spaces. | `dfop02 <https://github.com/dfop02>`_
- Fixes `#71 <https://github.com/dfop02/html4docx/issues/71>`_: Error applying color to table cells. | `vvalchev <https://github.com/vvalchev>`_
- Fixes `#76 <https://github.com/dfop02/html4docx/issues/76>`_: Invalid image width and height. | `dfop02 <https://github.com/dfop02>`_

**New Features**

- None


1.1.4 (2026-02-27)
++++++++++++++++++

**Updates**

- Update `README.md` for `tag_style_override` and custom styles from a Word template usage. | `dfop02 <https://github.com/dfop02>`_

**Fixes**

- Fixes `#62 <https://github.com/dfop02/html4docx/issues/62>`_ : `tag_style_override` not applying custom styles from a Word template. | `dfop02 <https://github.com/dfop02>`_
- Handle invalid rowspan and colspan values in tables. | `dfop02 <https://github.com/dfop02>`_ inspired by `PR #56 <https://github.com/dfop02/html4docx/pull/56>`_ from `kko-harvey <https://github.com/kko-harvey>`_ .
- Fixes `#67 <https://github.com/dfop02/html4docx/issues/67>`_: built-in typing was not supported by old python versions. | `dfop02 <https://github.com/dfop02>`_

**New Features**

- [`PR #61 <https://github.com/dfop02/html4docx/pull/61>`_] Added support for `break-after: page` css properties to determine page breaks. | `chrisonntag <https://github.com/chrisonntag>`_
- [`PR #59 <https://github.com/dfop02/html4docx/pull/59>`_] Added support for `<del>` tag. | `arthrod <https://github.com/arthrod>`_
- [`PR #60 <https://github.com/dfop02/html4docx/pull/60>`_] Added support for `<mark>` and `<ins>` tags. | `arthrod <https://github.com/arthrod>`_
- Add warning when a custom style is not found in the document. | `dfop02 <https://github.com/dfop02>`_

1.1.3 (2025-12-16)
++++++++++++++++++

**Updates**

- None

**Fixes**

- Fixes `#53 <https://github.com/dfop02/html4docx/issues/53>`_: color parsing failing due to invalid colors, falling back to black. | `dfop02 <https://github.com/dfop02>`_

**New Features**

- None


1.1.2 (2025-12-07)
++++++++++++++++++

**Updates**

- Update Pypi Workflow to Validate Tag, Check Lint, Run tests, Build distribution, Publish to PyPI and create release automatically. | `dfop02 <https://github.com/dfop02>`_

**Fixes**

- Fix text decoration color not being applied correctly. | `dfop02 <https://github.com/dfop02>`_
- Fix HISTORY.rst formatting. | `dfop02 <https://github.com/dfop02>`_

**New Features**

- [`PR #44 <https://github.com/dfop02/html4docx/pull/44>`_] Added support for custom css class to word style mappings. | `raithedavion <https://github.com/raithedavion>`_
- [`PR #44 <https://github.com/dfop02/html4docx/pull/44>`_] Added support for html tag to style overrides. | `raithedavion <https://github.com/raithedavion>`_
- [`PR #44 <https://github.com/dfop02/html4docx/pull/44>`_] Added support for setting default word style for new documents. | `raithedavion <https://github.com/raithedavion>`_
- [`PR #44 <https://github.com/dfop02/html4docx/pull/44>`_] Added support for "!important" style precedence. | `raithedavion <https://github.com/raithedavion>`_
- Change linter from flake8 to ruff. | `dfop02 <https://github.com/dfop02>`_


1.1.1 (2025-11-26)
++++++++++++++++++

**Updates**

- Fix Pypi Workflow.
- [`PR #48 <https://github.com/dfop02/html4docx/pull/48>`_] Add support for common CSS properties on text for: ``<h>``, ``<p>`` and ``<span>`` | `Lynuxen <https://github.com/Lynuxen>`_

**Fixes**

- Fixes `#46 <https://github.com/dfop02/html4docx/issues/46>`_: background-color style property highlights the whole paragraph instead of a single word
- Fixes `#47 <https://github.com/dfop02/html4docx/issues/47>`_: text-decoration style property for underline is not applied

**New Features**

- Add support for HTML Comments. | `Dfop02 <https://github.com/dfop02>`_
- Add support for text-align,line-height, margin-left, margin-right, text-indent for paragraphs
- Add support for the following text properties (applies to ``<span>``, ``<p>`` and ``<h>`` tags):
    - font-weight: ('bold', 'bolder', '700', '800', '900', 'normal', 'lighter', '400', '300', '100')
    - font-style: ('italic', 'oblique', 'normal'')
    - text-decoration: ('underline', 'line-through') ('solid', 'double', 'dotted', 'dashed', 'wavy'), and the longhand properties (text-decoration-\*)
    - text-transform: ('uppercase', 'lowercase', 'capitalize')
    - font-size
    - font-family
    - color
    - background-color: Paragraph and run highlight colors can now differ. Partial support on what can be used as a color.


1.1.0 (2025-11-01)
++++++++++++++++++

Major Changes
-------------

**Updates**

- Start Modularization of HtmlToDocx class.
- Add Typing hint for few relevant methods.

**Fixes**

- Fixed skip table was not working correctly.
- Fixed bug on styles parsing when style contains multiple colon.
- `PR #40 <https://github.com/dfop02/html4docx/issues/40>`_ Fixed styles was only being applied to span tag.

**New Features**

- Add built-in save for save docx
- Able to save in memory (BytesIO)
- Support to Python 3.14


1.0.10 (2025-08-20)
+++++++++++++++++++

**Updates**

- Update tests for all new scenarios. | `Dfop02 <https://github.com/dfop02>`_ and `hxzrx <https://github.com/hxzrx>`_

**Fixes**

- Fix rowspan and colspan for complex tables | `hxzrx <https://github.com/hxzrx>`_ from `PR #33 <https://github.com/dfop02/html4docx/pull/33>`_

**New Features**

- Add support for border with more complex values and keywords | `Dfop02 <https://github.com/dfop02>`_ from `Issue #31 <https://github.com/dfop02/html4docx/issues/31>`_


1.0.9 (2025-07-18)
++++++++++++++++++

**Updates**

- Starting modularize project with metadata. | `Dfop02 <https://github.com/dfop02>`_
- Update tests, removing useless tests and separating by modules. | `Dfop02 <https://github.com/dfop02>`_

**Fixes**

- Merge missing ``Release/1.0.8`` features. | `Dfop02 <https://github.com/dfop02>`_

**New Features**

- Add support for rowspan and colspan in tables. | `Dfop02 <https://github.com/dfop02>`_ from `Issue #25 <https://github.com/dfop02/html4docx/issues/25>`_
- Add support for 'vertical-align' in table cells. | `Dfop02 <https://github.com/dfop02>`_
- Add support for metadata | `Dfop02 <https://github.com/dfop02>`_


1.0.8 (2025-07-04)
++++++++++++++++++

**Updates**

- Add tests for image without paragraph. | `Dfop02 <https://github.com/dfop02>`_
- Add tests for bookmark without paragraph. | `Dfop02 <https://github.com/dfop02>`_
- Add tests for local image. | `Dfop02 <https://github.com/dfop02>`_
- Add tests for unbalanced table. | `Dfop02 <https://github.com/dfop02>`_

**Fixes**

- Fix crash when there is bookmark without paragraph. | `Dfop02 <https://github.com/dfop02>`_ from `Issue #21 <https://github.com/dfop02/html4docx/issues/21>`_
- Fix crash when there is image without paragraph. | `Dfop02 <https://github.com/dfop02>`_ from `Issue #19 <https://github.com/dfop02/html4docx/issues/19>`_

**New Features**

None


1.0.7 (2025-06-17)
++++++++++++++++++

**Updates**

- Add tests for inline images. | `Dfop02 <https://github.com/dfop02>`_
- Add tests for Bold, Italic, Underline and Strike. | `Dfop02 <https://github.com/dfop02>`_
- Add tests for Ordered and Unordered Lists. | `TaylorN15 <https://github.com/TaylorN15>`_ from `PR #16 <https://github.com/dfop02/html4docx/pull/16>`_
- Update Docs (Include Known Issues and Project Guidelines). | `Dfop02 <https://github.com/dfop02>`_
- Refactor ``utils.py`` file. | `Dfop02 <https://github.com/dfop02>`_

**Fixes**

- Fix Ordered and Unordered Lists. | `TaylorN15 <https://github.com/TaylorN15>`_ from `PR #16 <https://github.com/dfop02/html4docx/pull/16>`_

**New Features**

- Being able to use inline images on same paragraph. | `Dfop02 <https://github.com/dfop02>`_
- Limit 5s timeout to fetch any image from web. | `Dfop02 <https://github.com/dfop02>`_


1.0.6 (2025-05-02)
++++++++++++++++++

**Updates**

- Fix Changelog bad formating.
- Update ``README.md`` with latest changes.
- Add funding to project.
- Add ``CONTRIBUTING.md`` to project.
- Add pull request template to project.
- Update tests for table style to assert that is working fine.
- Save ``tests.docx`` on Github Actions to make it easier to help debugging issues across multiple builds. | `gionn <https://github.com/gionn>`_

**Fixes**

- Fix ``table_style`` not working. | `Dfop02 <https://github.com/dfop02>`_


1.0.5 (2025-02-23)
++++++++++++++++++

**Updates**

- Refactory functions to be more readable and performatic, moving common functions to utils.
- Add tests for table cells new features.

**Fixes**

- Fix a bug when using colors by name, when some colors exists but was not available. E.g.: magenta | `Dfop02 <https://github.com/dfop02>`_
- Fix background-color not working, always returning black. | `Dfop02 <https://github.com/dfop02>`_

**New Features**

- Add support to table cells style (border, background-color, width, height, margin) | `Dfop02 <https://github.com/dfop02>`_
- Add support to "in", "rem", "em", "mm" and "pc" units | `Dfop02 <https://github.com/dfop02>`_


1.0.4 (2024-08-11)
++++++++++++++++++

**Updates**

- Create Changelog HISTORY.
- Update README.
- Add Github Action Workflow to publish in pypi.
- Change default VERSION tag, removing the "v" from new releases.

**New Features**

- Support to internal links (Anchor) | `Dfop02 <https://github.com/dfop02>`_


1.0.3 (2024-02-27)
++++++++++++++++++

- Adapt font_size when text, ex.: small, medium, etc. | `Dfop02 <https://github.com/dfop02>`_
- Fix error for image weight and height when no digits | `Dfop02 <https://github.com/dfop02>`_


1.0.2 (2024-02-20)
++++++++++++++++++

- Support px, cm, pt and % for style margin-left to paragraphs | `Dfop02 <https://github.com/dfop02>`_
- Fix 'style lookup by style_id is deprecated.' | `Dfop02 <https://github.com/dfop02>`_
- Fix bug when any style has ``!important`` | `Dfop02 <https://github.com/dfop02>`_
- Refactory Tests to be more consistent and less 'human validation' | `Dfop02 <https://github.com/dfop02>`_
- Support to color by name | `Dfop02 <https://github.com/dfop02>`_


1.0.1 (2024-02-05)
++++++++++++++++++

- Fix README.


1.0.0 (2024-02-05)
+++++++++++++++++++

- Initial Release!

**Fixes**

- Handle missing run for leading br tag | `dashingdove <https://github.com/dashingdove>`_ from `PR #53 <https://github.com/pqzx/html2docx/pull/53>`_
- Fix base64 images | `djplaner <https://github.com/djplaner>`_ from `Issue #28 <https://github.com/pqzx/html2docx/issues/28#issuecomment-1052736896>`_
- Handle img tag without src attribute | `johnjor <https://github.com/johnjor>`_ from `PR #63 <https://github.com/pqzx/html2docx/pull/63>`_

**New Features**

- Add Witdh/Height style to images | `maifeeulasad <https://github.com/maifeeulasad>`_ from `PR #29 <https://github.com/pqzx/html2docx/pull/29>`_
- Improve performance on large tables | `dashingdove <https://github.com/dashingdove>`_ from `PR #58 <https://github.com/pqzx/html2docx/pull/58>`_
- Support for HTML Pagination | `Evilran <https://github.com/Evilran>`_ from `PR #39 <https://github.com/pqzx/html2docx/pull/39>`_
- Support Table style | `Evilran <https://github.com/Evilran>`_ from `PR #39 <https://github.com/pqzx/html2docx/pull/39>`_
- Support alternative encoding | `HebaElwazzan <https://github.com/HebaElwazzan>`_ from `PR #59 <https://github.com/pqzx/html2docx/pull/59>`_
