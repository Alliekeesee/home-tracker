# Home Tracker

A one-tap household tracker with NFC tag links, a shopping list, pet pages with a sitter link, storage bins, an emergency page, car care and appliances, plus a private view for bills, birthdays and a home inventory with photos. A morning email lists what is due. The page is hosted here on GitHub Pages. Everything it logs is saved in a Google Sheet, never in this repository.

## Set up

1. Turn on **Settings > Pages**, deploy from branch `main`, folder `/ (root)`.
2. Make a blank Google Sheet, open **Extensions > Apps Script**, and paste in `apps-script.gs`.
3. Run `setup` once and allow access.
4. **Deploy > New deployment > Web app**. Execute as **Me**, who has access **Anyone**.
5. Paste the web app address into cell B1 of the **Setup** tab, then open the link in B5 on each phone.

Never commit the web app address, household code or passcode.

## Tag links

`?log=<item id>` logs an item. Copy the links from **More > NFC tag links** in the page.
