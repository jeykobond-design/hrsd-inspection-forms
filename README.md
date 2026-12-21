# HRSD Pipeline Inspection Forms — test copy for GitHub Pages

This is a **test copy** of the inspection forms phone app. The app opens on a start screen where you choose the **Daily field inspection report** or the **Pipeline inspection forms**. Use it to try the app on a phone before IT installs the SharePoint version: installing it on the home screen, working offline, readings, calculations, photos and PDF reports.

How it differs from the SharePoint version:
- **Tests and photos are saved on the device only.** Nothing is sent to SharePoint, and other people can't see your tests. To move a test, use **Save site file** and then **Open site file**.
- **HRSD segment IDs have been removed from the pipe table** because GitHub Pages sites are public. Nominal and minimum thicknesses still come from diameter, material and class. The facility / segment ID lookup does nothing in this copy.
- Use made-up or practice data here, not real inspection results, because the site is public.

## Put it on GitHub Pages

1. Sign in at github.com. Then click **+**, choose **New repository**, name it `hrsd-inspection-forms` and click **Create repository**.
2. On the new repository page, click **uploading an existing file**.
   - Click **choose your files**, open this folder and select **all** the files with Ctrl+A (Windows) or Cmd+A (Mac). There are no subfolders.
   - Then click **Commit changes**. You should see about 30 files at the top level of the repository.
   - The file `.nojekyll` is hidden on some computers. If it doesn't upload, the site still works.
3. Go to **Settings**, then **Pages**. Under **Build and deployment**, set **Source** to *Deploy from a branch*, **Branch** to `main` and the folder to `/ (root)`. Click **Save**.
4. Wait 1–2 minutes. The Pages screen then shows the address, for example `https://<your-user-name>.github.io/hrsd-inspection-forms/`.

## Install it on a phone

1. Open the address on the phone:
   - iPhone: use **Safari**.
   - Android: use **Chrome**.
2. Wait a few seconds for the app to finish saving itself. The bottom bar will say "Test copy — …".
3. Add it to the home screen:
   - iPhone: tap **Share**, then **Add to Home Screen**.
   - Android: tap **⋮**, then **Install app** (or **Add to Home screen**).
4. Open **HRSD FI** from the home screen.

## Things to try

- **Offline:** turn on airplane mode, then open the app from its icon. Fill in a test, add photos and make a tech memo PDF.
- **Keeping work:** close the app and reopen it, still in airplane mode. The test is still in **Test database / find site**.
- **Results:** check the calculations against your workbook.

## Updating

Upload changed files to the repository again. Phones get the new version the next time the app is opened with a connection.
