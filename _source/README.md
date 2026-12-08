# Hive10000 site source

This folder is a working copy of the site source so that any session with the repo can rebuild the site.
The Hive 10000 project in Claude holds the same files under site-source/. Keep the two in step: after any change here, write the changed file back to the project.

Files
- src.html: the home page source. Images are placeholders like {{IMG:hero-estimate}}.
- build_pages.py: builds index.html, the six product pages, the guides (guides/index.html and one page per article), the free download pages, robots.txt, sitemap.xml and CNAME into dist/, and copies assets/ and downloads/.
- articles/: one file per guide. Each starts with a <!--META {json} META--> block (order, slug, kicker, h1, title, desc, card, date, product, cta), then the body HTML. A <!--SOURCES--> line marks where the sources list starts. The product field is a product slug from build_pages.py; the build takes the price and the Buy link from there, so an article never states a price. Added 2026-11-30.

- free/: one file per free download page. Same META block as an article plus file, fileline, img, imgw, imgh and alt. The body has an intro (shown beside the picture), a <!--BODY--> line, the main text, a <!--SOURCES--> line and the sources. The build writes /<slug>.html, adds a card on the home page and the guides index, a line on the guides for the same product, and a sitemap entry. The Buy box on the page takes its price and link from the product list in build_pages.py. Added 2026-12-01.
- make_free_co_form.py: writes Change_Order_Form_Free.xlsx (needs openpyxl). The built file is kept in the repo at downloads/Change_Order_Form_Free.xlsx and is served at /downloads/. Its picture, assets/free-change-order-form.jpg, is page 2 of the workbook printed to PDF by LibreOffice (the Example sheet), cropped and resized to 1000 px wide.
- test_free_co_form.py: tests that workbook. Recalculates it in LibreOffice, checks the Example sheet against the expected values and 30 random sets of inputs against exact decimal arithmetic, and checks that each sheet prints on one page. Run it after any change to make_free_co_form.py: python3 test_free_co_form.py <file.xlsx> <empty work folder>
- make_gumroad_thumbs.py: writes the seven square Gumroad thumbnails (1200 x 1200 JPEG, one per product) into assets/ as gumroad-thumb-*.jpg (needs Python Playwright and the Inter font). Run from the repo root: python3 _source/make_gumroad_thumbs.py assets assets. The pictures are not used by any page; they sit in assets/ so the owner can open them by address and upload them to Gumroad. They state the product name and file type and no price. Added 2026-12-08.
- check_site.py: the standing checks, run on a folder of built pages (the repo root or dist/): python3 check_site.py <folder>. It checks that tags balance, every Gumroad link is one of the 7 approved /l/ addresses, every Buy button goes to one, each price box matches its Buy link, no internal link, anchor, image or download is missing, the AI line and the not-advice line are on every page, there is no em dash, no "built by" wording, no owner name and no visible Surplus text, the JSON-LD parses, and sitemap.xml lists exactly the pages that exist. It prints FAILS: 0 when everything passes. Added 2026-12-02.

How to build
1. Make an empty folder outside the repo.
2. Copy into it: _source/src.html, _source/build_pages.py, the _source/articles/ and _source/free/ folders, the repo's assets/ and downloads/ folders and prompts-sample.pdf.
3. Run: python3 build_pages.py
4. Compare dist/ with the repo root. Copy only the files that should change. Do not hand-edit the built HTML.
5. Commit, push to main, then fetch the live pages and check them.

Checked 2026-11-29: a build from these two files reproduced every HTML file, robots.txt, CNAME and the assets in the repo byte for byte. sitemap.xml differed only in the lastmod date.

Folders that start with an underscore are left out of the published site by GitHub Pages (Jekyll default). Not confirmed by fetching the live site.

Checked 2026-12-01: before any change, a build from _source reproduced the deployed site byte for byte except the sitemap dates. After the changes of that day every older page equals the deployed page once three additions are removed: the small-phone header rule in the style block, the footer link to the free form, and the free-form card or line on the home page, the guides index and the change order guide.

Checked 2026-12-02: before any change, a build from _source reproduced the deployed site byte for byte except the sitemap dates. After guide 4 was added, each of the 12 older pages equals the deployed page once the link to the new guide is removed.

Checked 2026-12-03: before any change, a build from _source reproduced the deployed site byte for byte except the sitemap dates. After guide 5 was added, each of the 13 older pages equals the deployed page once the one link or card for the new guide is removed (on the Job Costing Tracker page, a new Guides block holding that link).

Changed 2026-12-03 (second commit of the day): the home page no longer depends on its script to show text. The five hero elements lost their rv (fade in on scroll) classes, so the headline shows as soon as the HTML arrives. A second, home-only style and script pair after the shared style block shows every rv element when scripts are off, and after 3 seconds when the page script at the bottom has not run. build_pages.py takes only the first style block for the other pages, so they did not change.

Checked 2026-12-04: before any change, a build from _source reproduced the deployed site byte for byte except the sitemap dates. After guide 6 (projected cost at completion) was added, each of the 14 older pages equals the deployed page once the one link or card for the new guide is removed; on guide 5 one sentence linking forward to guide 6 was also added.

Checked 2026-12-05: before any change, a build from _source reproduced the deployed site byte for byte except the sitemap dates. After guide 7 (AR aging for a subcontractor) was added, each of the 15 older pages equals the deployed page once the one link or card for the new guide is removed (on the Invoice & Payment Tracker page, a new Guides block holding that link). Second change the same day, in src.html: the first sentence of the Invoice & Payment Tracker description now reads "See exactly who owes you and how late they are, with a reminder ahead of a lien-notice date you set." It replaced "See exactly who owes you, how late they are and when your lien-notice window closes." because the column counts days from the invoice date and lien deadlines are set by state law, often from the work dates. Only index.html and invoice-payment-tracker-template.html show that change.

Checked 2026-12-06: before any change, a build from _source reproduced the deployed site byte for byte except the sitemap dates. After guide 8 (tracking retainage invoice by invoice) was added, each of the 16 older pages equals the deployed page once the one link or card for the new guide is removed; on guide 7 one sentence linking forward to guide 8 was also added, at the end of its section on keeping retainage out of the buckets.

Checked 2026-12-07: before any change, a build from _source reproduced the deployed site byte for byte except the sitemap dates. After guide 9 (a weekly crew schedule that shows overtime before payroll does) was added, each of the 11 older pages that changed equals the deployed page once the one link or card for the new guide is removed (on the Weekly Crew Schedule page, a new Guides block holding that link). The other six pages did not change.

Checked 2026-12-08: before any change, a build from _source reproduced the deployed site byte for byte except the sitemap dates. Two wording fixes in src.html that day: in the Office Pack description on the home page, "five connected Excel templates" became "five Excel templates" (the workbooks are five separate files and no page describes data passing between them); and the refund answer, which the home page, the five template pages and the prompt book page all share, now says "Tell us which product and what went wrong" where it said "which template", because the prompt book is not a template. Each of the seven changed pages equals the deployed page once those two phrases are put back. The seven gumroad-thumb-*.jpg files were added to assets/ the same day.
