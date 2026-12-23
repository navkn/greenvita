# GreenVita Agro Tech shop

Live site: https://navkn.github.io/greenvita/

| To change | Do this |
|---|---|
| Prices, names, show or hide a product | Open `/admin.html` on the site, edit, press Save, upload the file to the `data` folder here |
| Colours, headings, phone number, order sheet link | Same page, under "Shop details" |
| A product photo | Upload the photo to `assets/img/p`, then set its path in `/admin.html` > More. Upload a small copy too, with `-s` before `.webp` |
| YouTube videos on a product | `/admin.html` > More > paste the YouTube links |
| Films on the front page | `homeFilms` in `data/site.json` |
| A kit film | Replace the `.mp4` and `.jpg` with the kit's name in `assets/kits` |
| Words in a product film | `data/how.json` |
| Customer feedback | `/admin.html` > Customer feedback. Files live in `assets/feedback`, the list in `data/reviews.json` |
| Our promise, customer numbers | `/admin.html` > Shop details, or `about` in `data/site.json` |
| Where orders go | `orders.sheetUrl` in `data/site.json`. Empty means orders go by WhatsApp |

The order script for Google Sheets is in `setup/orders-apps-script.gs`, with the steps at the top of the file.

## Pictures and films

Every drawing and film is made by code in this folder (`assets/draw.js`, `assets/films.js`), and every 3D pack by `assets/pack3d.js` from the front photo in `assets/img/t`. No paid AI service is used. A new product shows its photo until a 3D picture (`assets/img/t`, listed in `data/packs.json`) and a film (`data/how.json`) are added.
