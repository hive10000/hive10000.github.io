# Hive10000 site source

This folder is a working copy of the site source so that any session with the repo can rebuild the site.
The Hive 10000 project in Claude holds the same files under site-source/. Keep the two in step: after any change here, write the changed file back to the project.

Files
- src.html: the home page source. Images are placeholders like {{IMG:hero-estimate}}.
- build_pages.py: builds index.html, the six product pages, the guides (guides/index.html and one page per article), robots.txt, sitemap.xml and CNAME into dist/.
- articles/: one file per guide. Each starts with a <!--META {json} META--> block (order, slug, kicker, h1, title, desc, card, date, product, cta), then the body HTML. A <!--SOURCES--> line marks where the sources list starts. The product field is a product slug from build_pages.py; the build takes the price and the Buy link from there, so an article never states a price. Added 2026-11-30.

How to build
1. Make an empty folder outside the repo.
2. Copy into it: _source/src.html, _source/build_pages.py, the _source/articles/ folder, the repo's assets/ folder and prompts-sample.pdf.
3. Run: python3 build_pages.py
4. Compare dist/ with the repo root. Copy only the files that should change. Do not hand-edit the built HTML.
5. Commit, push to main, then fetch the live pages and check them.

Checked 2026-11-29: a build from these two files reproduced every HTML file, robots.txt, CNAME and the assets in the repo byte for byte. sitemap.xml differed only in the lastmod date.

Folders that start with an underscore are left out of the published site by GitHub Pages (Jekyll default). Not confirmed by fetching the live site.
