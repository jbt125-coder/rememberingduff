# Remembering David Anthony Tyler III

`index.html` is the page. `Code.gs` is the Google Apps Script that saves its stories, photos and obituary in your own Google Sheet and Drive.

## Connect the page (one time)

1. Go to script.google.com and choose **New project**. (On a phone, use the browser, not the Sheets app. The script makes its own sheet, called "Memorial page".)
2. Delete what is there, paste in all of `Code.gs`, and save.
3. Open **Project Settings** (the cog on the left). Under **Script properties**, add a property named `PASSCODE` whose value is the family passcode. Never put the passcode in this repository, because anyone can read it.
4. Go back to the editor, choose `setup` in the menu at the top, and press **Run**. Allow access when Google asks. Google may warn that the app is not verified; it is your own script, so choose **Advanced**, then continue.
5. Choose **Deploy > New deployment > Web app**. Set **Execute as** to *Me* and **Who has access** to *Anyone*. Deploy, then copy the link ending in `/exec`.
6. In `index.html`, paste that link between the quotes after `var API_URL =`.

If you change `Code.gs` later, use **Deploy > Manage deployments > Edit > New version** so the link stays the same.

## Put it online

In this repository on GitHub: **Settings > Pages > Deploy from a branch > main**.

## Editing

Press the cog at the top right and enter the passcode.

- **Photos**: add several at once, write captions, change the order, delete.
- **Obituary**: his name, dates, portrait, obituary and service details.
- **Waiting** and **On the page**: approve, edit or remove stories, add or change a story's photo, and check **Family member** to pin a story to the top. Family stories go by their number first, then newest first.

To change how long each photo stays up, edit `SLIDE_SECONDS` in `index.html`.
