# Marian Curriculum Monitoring

The online Curriculum Monitoring and Teacher File Audit tool for Marian Roman Catholic Secondary School.

**Address:** https://marianrcs.github.io/CMTool/

- **The website** (this repository) is hosted free on GitHub Pages.
- **The data** is stored in the school's Google Sheet. An Apps Script attached to the Sheet saves submissions and creates the PDF reports.
- **Signing in:** staff enter one shared **school access code** and stay signed in on that device for 30 days. The code is kept only in the **Settings** tab of the Sheet. Never write the code in this repository, because it's public.

No audit data is stored in this repository. The code is public, but the data is not.

```
index.html            the tool
config.js             the Apps Script link that connects the site to the Sheet
manifest.webmanifest  lets staff add the tool to a phone or tablet home screen
sw.js                 keeps the tool loading on a weak connection
icons/                crest, app icons and favicon
og-image.png          preview picture shown when the link is shared
apps-script/Code.gs   copy of the Apps Script code (paste this into the Sheet)
```

---

## Setting it up

### Before you start: one Google account for the school

The school doesn't have its own email domain, so use one Gmail account that belongs to the school rather than to a person, for example `marian.monitoring@gmail.com`. It owns the Google Sheet and the Apps Script. If someone leaves, the tool stays with the school. Keep the password with the Principal or SMT.

### 1. Google Sheet and Apps Script

1. Signed in as the school account, create a new Google Sheet called **Marian Curriculum Monitoring**.
2. Go to **Extensions > Apps Script**. Delete everything in `Code.gs` and paste in the contents of `apps-script/Code.gs`.
3. Check `SITE_URL` at the top is `https://marianrcs.github.io/CMTool/`.
4. Click **Save**. Choose `setup` from the function list and click **Run**.
5. Google asks for permission. Click **Review permissions**, choose the school account, then **Advanced > Go to project (unsafe) > Allow**. "Unsafe" only means Google hasn't reviewed this private script. It needs Sheets, Drive (for the PDFs) and external requests (to fetch the crest for the PDFs).
6. Open the **Settings** tab and type the school access code in cell **B2**.
7. In the **Lists** tab, add your teachers and the people who do audits.

### 2. Deploy Apps Script

1. In Apps Script, click **Deploy > New deployment**. Click the gear icon next to "Select type" and choose **Web app**.
   - Execute as: **Me**
   - Who has access: **Anyone**
2. Click **Deploy** and copy the **Web app URL** (it ends in `/exec`).

"Anyone" is needed so the website can reach the script. It does not open the data: every request needs a pass that is only given out after the correct school access code is entered.

### 3. Connect the website

1. In GitHub, open `config.js`, click the pencil icon and paste the Web app URL between the quote marks:
   ```js
   apiUrl: 'https://script.google.com/macros/s/AKfycb.../exec'
   ```
2. Click **Commit changes**.
3. If GitHub Pages isn't on yet: **Settings > Pages > Deploy from a branch**, branch `main`, folder `/ (root)`, then save.

### 4. Test

1. Open https://marianrcs.github.io/CMTool/. The "Preview mode" banner should be gone and the sign-in screen should show.
2. Enter the school access code and click **Continue**. Try a wrong code too, to check it's refused.
3. Submit a test audit. Then check the Sheet, the Follow-ups tab and the "Marian Curriculum Monitoring Reports" folder in Drive.
4. Delete the test rows afterwards.

On a phone or tablet, staff can add the tool to their home screen ("Add to Home Screen" on iPhone and iPad, "Install app" on Android and Chrome). It then opens full screen with the crest as its icon.

---

## The school access code

- Staff enter the code once on each device (phone, tablet or laptop) and stay signed in there for **30 days**, or until they click **Sign out**.
- Capital letters don't matter when typing the code.
- **To change the code:** in the Sheet, use **Curriculum Monitoring > Set school access code**, or type the new code in cell **B2** of the Settings tab. Everyone is signed out straight away and needs the new code. Change it each term and whenever a staff member leaves.
- If many wrong codes are tried in a short time, entry pauses for 15 minutes, so nobody can sit and guess it.
- Share the code in person, on the staff WhatsApp group or in a staff meeting. Don't put it on the website, in GitHub or on a public notice board.
- A shared code can't tell people apart, so teachers' and monitors' names come from what is chosen in each form.

## PDF reports

PDFs are saved in the "Marian Curriculum Monitoring Reports" folder in the school account's Drive and kept private. Staff download them through the tool, which checks the school access code first. To give SMT direct access to the folder, share it with them from Drive.

---

## Making changes later

- **Website changes:** edit the files on GitHub. Changes go live within a couple of minutes. If staff still see the old version, they can refresh the page.
- **Apps Script changes:** paste the new code, then **Deploy > Manage deployments > Edit (pencil) > Version: New version > Deploy**. The URL stays the same, so `config.js` does not change.
- **Teachers, subjects and monitors:** edit the **Lists** tab in the Sheet. No code changes are needed.

## Changing the address or using a custom domain

The address appears in two places. Update both:

1. `SITE_URL` in Apps Script `SETTINGS` (redeploy as a new version afterwards)
2. The `og:image` line near the top of `index.html`

**Custom domain** (for example `monitoring.marian.co.za`):

1. Whoever manages the domain adds a DNS **CNAME** record: name `monitoring`, value `marianrcs.github.io`.
2. In GitHub, go to **Settings > Pages > Custom domain**, enter the domain, save, then tick **Enforce HTTPS** once it becomes available.
3. Update the two places above. For a custom domain the site sits at the root, so `SITE_URL` becomes `https://monitoring.marian.co.za/`.
