# Regnestykket

Webshop selling Danish Excel models at regnestykket.dk (Shopify). Side business, aiming for 1–2 hours of weekly operations after launch.
Source: "Regnestykket projektoversigt.pdf", status as of 2 December 2026. **The shop is live** (password off, public). The owner confirmed on 2 Dec 2026 that this is intended. Shopify Payments test mode was turned off on 2 Dec 2026, so the shop takes real payments. The first real order is still to come.

**Open at end of 2 Dec 2026, most urgent first:**
1. Click Shopify's verification email in regnestykkett@gmail.com. The sender email is "Unverified" until then.
2. Update the rule-based models to 2027 rates, or change the FAQ answer "Er satserne opdaterede?" (see "Rates checked").

## Strategy

- Edge: finance background + Danish rules (moms, skat, boliglån) that foreign templates don't cover.
- Launch 8–10 models, watch sales for 6–8 weeks, build on the segments that work, bundle them.
- Two model types: **regelbaseret** (rule-based, must be checked every January) and **evergreen** (no rules to maintain). Keep rule-based models to 10–15.
- No investment or tax advice: every model is a calculation tool with a disclaimer (forbehold).

## Models (12, all live)

| Model | File | Segment | Type | Price |
|---|---|---|---|---|
| Gældsafvikling | Gaeldsafvikling_DK.xlsx | Lån og gæld + Privatøkonomi | Evergreen | 99 kr. |
| Lønomkostningsberegner | Loenomkostningsberegner_DK.xlsx | Løn og ansatte + Virksomhed | Regelbaseret (ATP, AUB, Barsel.dk, FIB) | 129 kr. |
| Udlejningsberegner | Udlejningsberegner_DK.xlsx | Udlejning + Privatøkonomi | Regelbaseret (bundfradrag) | 129 kr. |
| Barselsbudget | Barselsbudget_DK.xlsx | Familie + Privatøkonomi | Regelbaseret (dagpenge, børneydelse) | 99 kr. |
| Likviditetsbudget | Likviditetsbudget_DK.xlsx | Virksomhed | Evergreen (momsfrister) | 149 kr. |
| Driftsbudget med budgetopfølgning | Driftsbudget_DK.xlsx | Virksomhed | Evergreen | 149 kr. |
| Etableringsbudget | Etableringsbudget_DK.xlsx | Virksomhed | Evergreen | 99 kr. |
| Momsregnskab | Momsregnskab_DK.xlsx | Virksomhed | Evergreen | 129 kr. |
| Skatteopsparing for selvstændige | Skatteopsparing_DK.xlsx | Virksomhed | Regelbaseret – 2027-satser | 129 kr. |
| Husholdningsbudget | Husholdningsbudget_DK.xlsx | Privatøkonomi | Evergreen | 79 kr. |
| Boligkøbsberegner | Boligkoebsberegner_DK.xlsx | Privatøkonomi | Regelbaseret (tinglysning, ejendomsskat) | 129 kr. |
| Eje eller leje | Eje_eller_leje_DK.xlsx | Privatøkonomi | Evergreen | 99 kr. |

Prices lowered on 2 Dec 2026 (old: 249/249/149/199/199/129/199/149, in table order). No compare-at ("før-pris") price, because of the 30-day lowest-price rule.

**Fixed 2 Dec 2026:** the Momsregnskab product delivered the Likviditetsbudget file. It now has Momsregnskab_DK.xlsx (53 kB) as its only asset, and Likviditetsbudget kept its own file. Every product now has its own file. Digital Products' "Add asset → File" needs the OS file picker, so the owner uploads files; Claude can't (the admin's CSP blocks localhost fetches, and the browser pane has no popups or file paste). Removing an asset under "Manage assets" only detaches it from that product.

All 8 original model files are in `models/` (since 2 Dec 2026), next to the 4 new ones.

**4 new models (built 2 Dec 2026, in `models/`, built with Excel COM):**
- Build scripts in `models/kilde/`: `xlbuild.ps1` (shared helpers and design), `build-gaeldsafvikling.ps1`, `build-loenomkostning.ps1`, `build-udlejning.ps1`, `build-barselsbudget.ps1`. `test-models.ps1` switches inputs to other branches and reports formula errors (all 0 on 2 Dec 2026).
- Script tips: save .ps1 as UTF-8 **with BOM** (Windows PowerShell 5.1); write numbers with `.Formula = "$n"`, not `.Value2`; don't use `$Input` as a name; PowerShell variables are case-insensitive (`$P` = `$p`).
- Unverified 2027 rates are inputs on each model's Satser sheet with a note: Løn (AES and arbejdsskadeforsikring are estimates), Barsel (børneydelse 2027 from a secondary source), Udlejning (whether room rental lowers ejendomsværdiskat is marked "skøn"). Check before activating.
- Checked in Excel by the owner on 2 Dec 2026.
- **Shopify status:** created as **Draft** on 2 Dec 2026 via CSV import (`produkter-nye.csv`; texts in `produkter-nye.md`), SKUs DK-09 to DK-12, with covers. Prices are proposals. The owner attached each .xlsx under Digital Products on 2 Dec 2026 (checked: one asset each, matching file and size). Set **Active** on 2 Dec 2026 with the owner's go-ahead (prices 99/129/129/99 kr.); checked on the storefront.

**Shared design:** Danish language, dark blue `#1F3A5F`, yellow input cells with blue text, and sheets for Vejledning (guide), example figures and forbehold (disclaimer). Tested in LibreOffice and checked in Excel by the owner (2 Dec 2026).

### Rates checked 2 Dec 2026 (models not yet updated)

The tax reform agreement of 12 Nov 2026 (government + DF) is **agreed but not passed** by Folketinget. Re-check status before launch and every January.

- **Skatteopsparing (2027):** Do **not** set mellemskat and toptopskat to 0 %. Neither disappears in 2027.
  - Mellemskat 7,5 %. The threshold is 659.900 kr. under current law, or 673.900 kr. under the agreement. Under the agreement it's 780.900 kr. in 2028 and gone from 2029.
  - Toptopskat 5 % over 2.668.200 kr. in 2027, abolished from 2028.
  - Topskat 7,5 % over 800.500 kr. Under the agreement it rises to 15 % from 2029.
  - Bundskat 12,01 %. Personfradrag 55.700 kr. (These two come from secondary sources and still need checking on skat.dk.) All thresholds are after AM-bidrag.
  - Kommuneskat: there's no official 2027 average yet. About 25 % is a fair placeholder, but keep it as an input with a note to use your own municipality's rate.
- **Driftsbudget:** Selskabsskat is 22 % today. The agreement cuts it to 21,5 % (2027), 20 % (2028) and 19 % (2029). The bill is expected Feb 2027. Make it an input defaulting to 22 % with a note.
- **Boligkøbsberegner and Eje eller leje:** The interest deduction = kommune + kirkeskat (~25–26 %) + an 8 % nedslag on the first 50.000 kr. (100.000 kr. for couples) of negative net capital income. That gives about 33 % below the limit and about 25 % above it, so the figures are roughly right but depend on kommuneskat. The finance bill draft proposed a cap of 150.000 / 300.000 kr. from 2028, which isn't relevant for 2027.
- **Boligkøbsberegner:**
  - Tinglysning pant 1,25 % + 1.825 kr. (confirmed on skat.dk, from 1.1.2026).
  - Skøde 0,6 % + 1.850 kr. (confirmed for 2026). The 0,6 % is rounded up to the nearest 100 kr. and is never less than based on the public property value. Check that the model does this.
  - Ejendomsværdiskat 5,1 ‰ up to 9.007.000 kr. and 1,4 % above it (2026 and 2027). The threshold applies to the base **after** the 20 % rabat, which is 11.259.000 kr. of valuation. Check that the model has the 1,4 % band and compares the threshold against 80 % of the valuation.

## The business

- Enkeltmandsvirksomhed with CVR, not VAT-registered. The threshold is 50.000 kr. per calendar year; register when expecting to exceed it.
- Sells to Denmark only.
- Check the employment contract for rules on secondary employment (bibeskæftigelse).

## The shop

- **Platform:** Shopify Basic, theme Horizon.
- **Domain:** regnestykket.dk, bought at Simply.com, DNS via the Shopify template, TLS active.
- **Payment:** Shopify Payments (card, Apple Pay, Google Pay, Shop Pay). MobilePay also shows at checkout.
- **Delivery:** The Shopify Digital Products app emails a download link. Tested and working.
- **Collections:** Virksomhed (tag `Selvstændig`) and Privatøkonomi (tag `Privatøkonomi`). Added 2 Dec 2026, each with its own cover (`kollektion-*.png` in Files): Lån og gæld, Løn og ansatte, Udlejning, Familie (smart, tag = the collection name). Handles: `lan-og-gaeld`, `lon-og-ansatte`, `udlejning`, `familie`. Since 2 Dec 2026 all six collections are in the front page's "Find den rigtige model" section (order: Virksomhed, Privatøkonomi, Løn og ansatte, Lån og gæld, Udlejning, Familie; 3 columns on desktop, 2 on mobile). They aren't in the menus.
- **Product import:** Products → Import accepts a CSV with `Image Src` URLs (GitHub raw links work) and `Status` = draft. The file field is inside an `s-internal-drop-zone` shadow root; Claude can fill it from JavaScript with a `File` built from a string (no fetch needed).
- **Right of withdrawal (fortrydelsesret):**
  - A consent checkbox in the cart (app). It blocks "Gå til betaling" when unticked.
  - The app's error message is Danish since 2 Dec 2026: "Sæt kryds for at acceptere handelsbetingelserne, før du går til betaling."
  - Dynamic payment buttons are hidden on the product page and, since 2 Dec 2026, in the cart too (Theme settings → Cart → "Accelerated checkout buttons" off).
  - **Remaining gap:** the checkout's own "Hurtig betaling" buttons and a direct /checkout link still skip the cart checkbox, and on Basic the checkout can't get its own consent box. The consent confirmation in the order email is then the only safeguard.
  - Consent confirmation in the order confirmation (forbrugeraftalelovens § 18, stk. 2, nr. 13, litra b).
- **Policies** (updated 2 Dec 2026, all Danish, all linked in the footer). The drafts are in the Claude doc "Regnestykket – handelsbetingelser og privatlivspolitik"; that doc still has [brackets], but the live versions are filled in. Shopify return rules are turned off.
  - Seller details used everywhere: Casper Højgaard, Regnestykket, Langøgade 17, st., 2100 København Ø, CVR 46924274, regnestykkett@gmail.com (double t; the shop mailbox since 2 Dec 2026, replacing regnestykket@gmail.com).
  - Where the email lives: Settings → General → Store email (also the sender email in Settings → Notifications), the Privacy policy (§1, §7), Terms (§1, §4, §6, §9), Shipping policy, Contact information, and the Kontakt page text (Online Store → Pages). The refund policy has none. Staff order notifications still go to the staff login (personal Gmail). The sender email showed "Unverified" on 2 Dec 2026; the owner must click Shopify's confirmation mail. Because it's a Gmail address, Shopify always sends from store+…@shopifyemail.com anyway; a domain address (kontakt@regnestykket.dk) would fix that.
  - Terms (shown as "Servicevilkår"): §3 now says "en af de betalingsmetoder, der vises i kassen, fx betalingskort, MobilePay, Apple Pay eller Google Pay".
  - Privacy policy: the Danish draft, last updated 2. december 2026.
  - Shipping policy (Leveringspolitik): digital delivery, no shipping, Denmark only.
  - Refund policy and contact information: Danish.
- **Google Search Console** (set up 2 Dec 2026):
  - URL-prefix property `https://regnestykket.dk/`, owned by the owner's **personal** Gmail, not the shop mailbox. Add regnestykkett@gmail.com as an owner under Settings → Users if the shop account should have access.
  - Verified with an HTML meta tag (`google-site-verification`) on the first line inside `<head>` in `layout/theme.liquid`. **A Horizon theme update can overwrite theme.liquid. If Search Console reports lost verification, re-add the tag** (Search Console → Settings → Ownership verification shows it).
  - `sitemap.xml` submitted 2 Dec 2026. Data in the Performance report takes a few days to appear.
- **Product SEO titles** (2 Dec 2026, via Products → bulk editor, columns "Title tag" / "Description tag"): built around search words ("skabelon", "beregner", the question). Shopify appends " – Regnestykket". The Skatteopsparing meta description no longer mentions 2027 rates. The other descriptions are unchanged.
- **Payment methods** (Settings → Payments, 2 Dec 2026): Visa, Mastercard, American Express, Maestro, Apple Pay, Google Pay, Shop Pay, MobilePay. Deactivated on 2 Dec 2026: PayPal (setup never completed), Klarna and UnionPay. Checkout now offers card and MobilePay, plus the fast-pay buttons. "Managed payment methods" is still on, so Shopify may add new methods automatically; check now and then.
- **Test order #1001:** completed with a test card (14 Nov, 199 kr., Paid, Fulfilled); payment, order confirmation and download work. Archived on 2 Dec 2026. Shopify offers no "Cancel" for a fulfilled order, so it isn't cancelled or refunded. It's marked as a test order ("No payment was processed").

## Before launch

1. **Front page** (checked on the storefront 2 Dec 2026):
   - Done 2 Dec 2026, all in Danish and saved on the live Horizon theme:
     - Front page order: hero (heading, body text, button), "Find den rigtige model" (collection list, moved above Produkter on 2 Dec 2026), Produkter, "Sådan virker det" (3 steps), "Ofte stillede spørgsmål" (9 questions).
     - Menus: main menu Forside / Modeller / Kontakt; footer menu Søg.
     - Footer newsletter text: "Tilmeld dig nyhedsbrevet" / "Få besked, når der kommer nye modeller."
     - Texts are in `Forside-tekster.md`.
   - Still to do:
     - **Cover images uploaded 2 Dec 2026** (in `billeder/`, 2000×2000 PNG, branded illustrations with example figures, not screenshots). Checked on the storefront: each product has its own cover as image 1, and both collections have theirs instead of the clothing placeholders.
       - To regenerate: edit `billeder/kilde/covers.json` and run `billeder/kilde/covers.ps1 -Json <json> -OutDir <folder>` in Windows PowerShell (System.Drawing, Segoe UI). Yellow cells are inputs; row type 2 / `calcCol` marks calculated values.
     - **Screenshots added 2 Dec 2026:** every product has 2–3 Excel screenshots after the cover (35 in all), with Danish alt text ("<Model> i Excel – <titel>: <undertekst>"). Checked on the storefront.
       - Files: `billeder/skaermbilleder/<model>-2..4.png` (2000×2000, a sheet area on a branded canvas with a heading).
       - To regenerate: edit `models/kilde/screenshots.json` (file, sheet, range, title, subtitle) and run `models/kilde/screenshots.ps1` in Windows PowerShell (`-Only <prefix>` for one model). It uses Excel COM with Danish separators. The clipboard sometimes fails; rerun the failed models with `-Only`. Keep crops to about 8 columns, because wider sheets become unreadable.
       - To attach them: Products → Import `produkter-skaermbilleder.csv` (Handle, Title, Image Src, Image Position, Image Alt Text; the cover's CDN URL is position 1). Tick "Overwrite products with matching handles" and untick "Publish new products".
         - Tested on a draft copy first: only the images change. Price, description, SKU, status, SEO and the variant id (and so the Digital Products file) stay. The preview shows price 0,00 and status Active anyway; ignore that.
         - A re-import replaces all images with those in the CSV. Shopify stores the files with a suffix (`etableringsbudget-2_<uuid>.png`).
     - FAQ decisions (2 Dec 2026): reuse answer now matches terms §8 (own use, household or own business, no sharing/reselling). No promise of free January updates. Keep "Lavet til Microsoft Excel" in descriptions, terms and FAQ, and the owner has checked the models in Excel (2 Dec 2026).
     - The FAQ "Er satserne opdaterede?" says the models use 2027 rates and that rates are editable. Neither is verified: the models still have the old rates (see "Rates checked" above). Update the models or the answer before promoting.
   - Fixed 2 Dec 2026 after a full storefront review (desktop and mobile):
     - English theme texts replaced with Danish in the theme editor:
       - Cart: title "Indkøbskurv"; "Andre modeller" / "Se alle".
       - Product pages: "Andre modeller".
       - Contact page: title "Kontakt", button "Send besked", plus a short intro text.
       - 404 page: "Siden findes ikke", "Linket kan være forkert, eller siden er fjernet.", button "Se modellerne", heading "Se vores modeller".
     - Cart tax note (Theme content, 3 "Duties and taxes included…" variants): "Ingen moms – Regnestykket er ikke momsregistreret. Filen leveres digitalt."
     - Front page SEO title "Regnestykket – Excel-modeller bygget til danske regler" and meta description (Online Store → Preferences).
     - Hero image alt text.
     - Vendor changed from "My Store" to Regnestykket on all 8 products.
2. ~~Test all models in Excel, add screenshots~~ Done 2 Dec 2026.
3. ~~Policies~~ Done 2 Dec 2026. Still worth having a lawyer or forbrug.dk/datatilsynet.dk check the texts.
4. Check the tax rates listed above.
5. ~~Archive test order #1001, turn off test mode, remove password~~ Done 2 Dec 2026.

## Later

- Danish download email (currently "Your downloads are ready").
- Shorter product titles (e.g. "Boligkøbsberegner").
- Email on the domain, e.g. kontakt@regnestykket.dk, instead of private Gmail.
- Email authentication for the domain so mail doesn't land in spam.
- **Blog "Guides"** (`/blogs/guides`, created 2 Dec 2026). The default blog "News" is still there, empty.
  - 4 articles, **published (Visible) 2 Dec 2026**. "Guides" is in the main menu (Forside / Modeller / Guides / Kontakt). Indexing was requested for all 4 in Search Console on 2 Dec 2026. Each has an excerpt, meta description and handle.
  - Looks (fixed 2 Dec 2026): Custom CSS on the theme editor's "Blog post" section (Default blog post template) sets article h2 to 1.5rem and hides the image block when it only holds Horizon's placeholder (`.image-block:has(.placeholder-image)`). A real article image still shows. A theme update may reset section CSS; re-add it if headings grow again. Source HTML is in `blog/`; the drafts are in the Claude doc "Regnestykket – artikler til bloggen (udkast)".
  - Covers (on all 4 articles since 2 Dec 2026): 1600×900, made by `billeder/kilde/blog-covers.ps1 -Json billeder/kilde/blog-covers.json -OutDir <folder>`. Local copies in `billeder/blog/`. In Shopify Files they're named `guide-*.png`, because `likviditetsbudget.png` and `eje-eller-leje.png` already exist as product covers.
  - The blog listing (Default blog template → "Blog posts" section) has Custom CSS that keeps card images at 16:9 instead of a fixed 320 px height that cropped the covers.
  - Articles (handle → model):
    - `hvor-meget-skal-jeg-spare-op-til-skat-som-selvstaendig` → Skatteopsparing
    - `hvad-koster-tinglysning` → Boligkøbsberegner. The article states that the rates apply from 1 Jan 2026; update it if they change in 2027.
    - `eje-eller-leje` → Eje eller leje. The interest-deduction value (~33 % / 25 %) is written as approximate.
    - `saadan-laver-du-et-likviditetsbudget` → Likviditetsbudget. No exact deadlines; it points to skat.dk.
  - Author shows as "My Store Admin" (the staff account name). It can't be typed freely; rename the staff account if it should say Regnestykket.
  - Admin quirks: on a *new* post the Blog dropdown doesn't open, so save first, then change the blog. The content editor's "Show HTML" view accepts pasted HTML.
- **GitHub repo** (account `casperbigomhojgaard-cpu`, remote `https://github.com/casperbigomhojgaard-cpu/regnestykket`, branch `main`):
  - **This project folder is the repo** since 2 Dec 2026. **Save everything here: commit and push after every change** (the owner's standing instruction, 2 Dec 2026). The Git Credential Manager sign-in is stored, so Claude can push from its shell. `.gitignore` skips Excel lock files and `.claude/settings.local.json`.
  - The repo is **public**. The owner chose on 2 Dec 2026 to keep everything in it anyway, including the paid .xlsx models, which anyone can download while it stays public. Making it private is the owner's call (GitHub → Settings → Danger Zone); after that, "Upload from URL" with raw links stops working.
  - `C:\Users\cbh\regnestykket-filer` is the old clone (images only); it's no longer needed.
  - To add images to Shopify while the repo is public: commit and push, then Shopify → Content → Files → "…" → "Upload from URL" with `https://raw.githubusercontent.com/casperbigomhojgaard-cpu/regnestykket/main/<path>`. The file keeps its name, so avoid names already in Files. `produkter/` and `blog/*.png` hold the images uploaded that way.
  - `docs/` holds the original project overview PDF. `billeder/regnestykket_hero.jpg` is the front-page hero, downloaded from Shopify Files.
  - `shopify/` is a copy of the live shop's public content: blog articles as published, the contact page, the 5 policies, `produkter.json` and `kollektioner.json` (active products only). Refresh it with `shopify/eksport.ps1` (it pauses between requests because of rate limits). Theme settings and section Custom CSS are not exported.
- More Google articles answering what customers search for, linking to the models.
- Next models: Debitorstyring, Løn vs. udbytte, Lånesammenligning. (Lønomkostningsberegner, Gældsafvikling, Barselsbudget and Udlejningsberegner were built 2 Dec 2026.)
- Later segments: expats (English), private investors, private landlords.

## Front page texts

- **Annoncebjælke:** Excel-modeller bygget til danske regler – download med det samme
- **Hero-overskrift:** Få regnestykket til at gå op
- **Hero-tekst:** Excel-modeller til din virksomhed og din privatøkonomi. Bygget til danske regler – moms, skat og boliglån – så du får overblikket uden at starte fra et tomt regneark.
- **Knap:** Se modellerne
