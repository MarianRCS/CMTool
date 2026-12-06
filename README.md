# Marian Curriculum Monitoring

The online Curriculum Monitoring and Teacher File Audit tool for Marian Roman Catholic Secondary School.

- **The website** (this repository) is hosted free on GitHub Pages.
- **The data** is stored in the school's Google Sheet. An Apps Script attached to the Sheet saves submissions and creates the PDF reports.
- **Access:** staff sign in with their own Google account (Gmail, or any email registered as a Google account). Only addresses on the **Staff access** tab of the Sheet are let in. Apps Script checks every request.

No audit data is stored in this repository. The code is public, but the data is not.

```
index.html            the tool
config.js             the two settings that connect the site to Google
manifest.webmanifest  lets staff add the tool to a phone or tablet home screen
sw.js                 keeps the tool loading on a weak connection
icons/                crest, app icons and favicon
og-image.png          preview picture shown when the link is shared
apps-script/Code.gs   copy of the Apps Script code (paste this into the Sheet)
```

---

## Setting it up

### Before you start: one Google account for the school

The school doesn't have its own email domain, so create one Gmail account that belongs to the school rather than to a person, for example `marian.monitoring@gmail.com`. Use it to own the Google Sheet, the Apps Script and the Google Cloud project. Ideally the MarianRCS GitHub account uses this email too. If someone leaves, the tool stays with the school. Keep the password with the Principal or SMT.

The GitHub repository is [MarianRCS/CMTool](https://github.com/MarianRCS/CMTool), so the tool's address is **https://marianrcs.github.io/CMTool/**. If that ever changes, see the last section.

### 1. Google Sheet and Apps Script

1. Signed in as the school account, create a new Google Sheet called **Marian Curriculum Monitoring**.
2. Go to **Extensions > Apps Script**. Replace everything in `Code.gs` with the contents of `apps-script/Code.gs`.
3. At the top, check `SETTINGS`:
   - `SITE_URL`: the GitHub Pages address, ending with `/`
   - `CLIENT_ID`: leave this for now (step 2)
   - `ALLOWED_DOMAINS` and `ALLOWED_EMAILS`: leave empty. Access is managed in the Sheet.
4. Save. Choose `setup` from the function list and click **Run**. Allow the permissions Google asks for (Sheets, Drive and external requests).
5. In the **Lists** tab, add your teachers and the people who do audits.
6. In the **Staff access** tab, add every person who should use the tool (see "Managing staff access" below). The school account is added automatically.

### 2. Google sign-in client ID (one time, about 10 minutes)

1. Go to [console.cloud.google.com](https://console.cloud.google.com), signed in as the school account.
2. Create a project called **Marian Curriculum Monitoring**.
3. Open **APIs and Services > OAuth consent screen** (also called **Google Auth Platform**).
   - App name: Marian Curriculum Monitoring
   - Audience / user type: **External** (Internal is only available to organisations with their own domain)
   - Support and contact email: the school account
   - Scopes: none needed. The tool only uses basic sign-in (name and email).
   - When it's saved, go to **Audience** and click **Publish app** so it's "In production". Basic sign-in does not need Google's verification. If you leave it in "Testing", only people added as test users (up to 100) can sign in.
4. Go to **Clients** (or **Credentials**) > **Create client** > **Web application**.
   - Name: Marian monitoring website
   - **Authorised JavaScript origins**: `https://marianrcs.github.io`
     (only the part before `/CMTool`, with no slash at the end; add a custom domain here too if you use one)
   - Redirect URIs: leave empty
5. Copy the **Client ID**. It ends in `.apps.googleusercontent.com`.
6. Paste it into `CLIENT_ID` in Apps Script `SETTINGS`, and save.

Publishing the app doesn't open the tool to the public. Anyone can see the Google sign-in button, but only people on the Staff access list get past it.

### 3. Deploy Apps Script

1. In Apps Script, click **Deploy > New deployment > Web app**.
   - Execute as: **Me**
   - Who has access: **Anyone**
2. Click **Deploy** and copy the **Web app URL** (it ends in `/exec`).

"Anyone" is needed so the website can reach the script. It does not open the data. Every request must carry a valid Google sign-in from an allowed account, or it is refused.

### 4. GitHub Pages

1. Open the repository [MarianRCS/CMTool](https://github.com/MarianRCS/CMTool). It must be **public** for free GitHub Pages (Settings > General > Danger Zone > Change visibility).
2. Upload every file in this folder: **Add file > Upload files**, drag them in, then **Commit changes**. Keep the `icons` and `apps-script` folders as folders.
3. Edit `config.js` on GitHub (pencil icon) and paste in:
   - `apiUrl`: the Web app URL from step 3
   - `clientId`: the Client ID from step 2
4. Go to **Settings > Pages**. Under **Build and deployment**, choose **Deploy from a branch**, branch `main`, folder `/ (root)`, and save.
5. After a minute or two the address appears at the top of the Pages settings.

### 5. Test

Open the address, sign in with an account on the Staff access list, and submit a test audit. Then try an account that isn't on the list and check that it's refused. Then check the Sheet, the Follow-ups tab and the "Marian Curriculum Monitoring Reports" folder in Drive. Delete the test rows afterwards.

On a phone or tablet, staff can add the tool to their home screen ("Add to Home Screen" on iPhone and iPad, "Install app" on Android and Chrome). It then opens full screen with the crest as its icon.

---

## Managing staff access

The **Staff access** tab in the Sheet decides who can sign in.

| Google account email | Name | Role | Active (Yes/No) | Notes |
|---|---|---|---|---|
| a.adams@gmail.com | Ms A. Adams | Teacher | Yes | |
| e.fortuin@outlook.com | Mrs E. Fortuin | Departmental Head | Yes | |

- **Adding someone:** type the exact email address they sign in to Google with. Changes apply within a few seconds.
- **Someone leaves:** set Active to **No**. Their audits stay in the Sheet, but they can no longer sign in.
- **Staff without a Google account:** anyone can create one free with their existing email address (Outlook, Yahoo, work email, and so on). Go to [accounts.google.com/signup](https://accounts.google.com/signup), choose "Use my current email address instead", then add that address to the list.
- The Role column is for your records for now. It can later be used to limit what teachers see.

## PDF reports

PDFs are saved in the "Marian Curriculum Monitoring Reports" folder in the school account's Drive and kept private. Staff download them through the tool, which checks the staff list first. To give SMT direct access to the folder, share it with their Google accounts from Drive.

---

## Making changes later

- **Website changes:** edit the files on GitHub. Changes go live within a couple of minutes. If staff still see the old version, they can refresh the page.
- **Apps Script changes:** paste the new code, then **Deploy > Manage deployments > Edit (pencil) > Version: New version > Deploy**. The URL stays the same, so `config.js` does not change.
- **Teachers, subjects and monitors:** edit the **Lists** tab in the Sheet. No code changes are needed.

## Using a different account name, repository name or a custom domain

The address appears in three places. Update all three:

1. `SITE_URL` in Apps Script `SETTINGS` (redeploy as a new version afterwards)
2. The `og:image` line near the top of `index.html`
3. **Authorised JavaScript origins** for the client ID in Google Cloud

**Custom domain** (for example `monitoring.marian.co.za`):

1. Whoever manages the school's domain adds a DNS **CNAME** record: name `monitoring`, value `marianrcs.github.io`.
2. In GitHub, go to **Settings > Pages > Custom domain**, enter `monitoring.marian.co.za`, save, then tick **Enforce HTTPS** once it becomes available.
3. Update the three places above. For a custom domain the site sits at the root, so `SITE_URL` becomes `https://monitoring.marian.co.za/`.
