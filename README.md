# Marian Teacher Administration Tool

The online Teacher Administration Tool for Marian Roman Catholic Secondary School:

- **Period Register:** each teacher's daily register (7 periods): class, subject, topic done, time in and out, and absent or late learners.
- **Class Attendance:** the weekly register per class (T, U, E, P), filled in automatically from the period registers.
- **Classes:** teachers add classes and learner names once; classes are shared.
- **Curriculum monitoring:** Teacher File Audit, Lesson Plan and Learner Books checks, sign-off and PDF reports.

**Address:** https://marianrcs.github.io/CMTool/

- **The website** (this repository) is hosted free on GitHub Pages.
- **The data** is stored in two Google Sheets owned by the school account:
  - **Marian Teacher Administration Tool**: curriculum monitoring (audits, follow-ups, sign-off, dashboard) and the settings. The Apps Script is attached to this one.
  - **Marian Registers [year]**: period registers, class attendance, classes and learners. `setup` creates it automatically, next to the first Sheet in Drive.
- One website, one access code and one Apps Script serve both. Keeping the registers separate means they can be shared with the office without opening the audits, and a fresh register Sheet can be started each year.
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

1. Signed in as the school account, create a new Google Sheet called **Marian Teacher Administration Tool**.
2. Go to **Extensions > Apps Script**. Delete everything in `Code.gs` and paste in the contents of `apps-script/Code.gs`.
3. Check `SITE_URL` at the top is `https://marianrcs.github.io/CMTool/`.
4. Click **Save**. Choose `setup` from the function list and click **Run**.
5. Google asks for permission. Click **Review permissions**, choose the school account, then **Advanced > Go to project (unsafe) > Allow**. "Unsafe" only means Google hasn't reviewed this private script. It needs Sheets and Drive (to save the PDF reports).
6. Open the **Settings** tab and type the school access code in cell **B2**. Fill in the **District** (B4) and **Principal** (B5): they appear on the printed period registers.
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
3. Submit a test audit. Then check the Sheet, the Follow-ups tab and the "Marian Teacher Administration Reports" folder in Drive.
4. Delete the test rows afterwards.

On a phone or tablet, staff can add the tool to their home screen ("Add to Home Screen" on iPhone and iPad, "Install app" on Android and Chrome). It then opens full screen with the crest as its icon.

---

## Period Register and Class Attendance

**For teachers (every day):**
1. Open **Period Register**, type your name (it's remembered on that device) and check the date.
2. For each period, choose the class, type the subject and topic, and tap **Now** for time in and time out.
3. All learners start as present. Tap a learner once for **Absent**, twice for **Late**, three times to go back to present.
4. Tick the confirmation box (your signature) and click **Save period**. Saved periods can be opened and updated later.
5. For a free period, tick **No class this period** and save.

**First time with a class:** choose **+ Add a new class...**, type its name (for example 10A), then type or paste the learners' names, one per line. Classes are shared, so the next teacher of 10A sees the same list. Learners who leave can be removed on the **Classes** tab; they stay in past registers.

**For Departmental Heads and the Principal:** on the Period Register, click **View and print day register** for a teacher and date, type your name and click **Verify this register**. If the teacher changes a period afterwards, that period needs verifying again.

**Class Attendance (weekly):** choose a class and week. Each day shows **T** (late), **U** (unexcused absence), **E** (excused absence) or **P** (present), with weekly totals. A day counts as absent when the learner missed the first period recorded that day, or every period. A red dot means the learner was present but missed some periods. When a note or reason is received, click the **U** to change it to **E**.

**Where the data goes:** the **Marian Registers** Sheet, with tabs **Classes**, **Learners**, **Period Register** and **Attendance Log**. Its link is in **Settings!B6** of the main Sheet. The Attendance Log only records absent and late learners, which keeps the Sheet small.

**Sharing:** share the Marian Registers Sheet (view only) with whoever needs the raw attendance data, such as the office. They won't see the audits.

**New school year:** in the main Sheet, clear **Settings!B6** and run `setup` again. A new "Marian Registers [year]" Sheet is created and the old one stays as the record for that year. Teachers then add their classes and learners for the new year.

## The school access code

- Staff enter the code once on each device (phone, tablet or laptop) and stay signed in there for **30 days**, or until they click **Sign out**.
- Capital letters don't matter when typing the code.
- **To change the code:** in the Sheet, use **Teacher Administration > Set school access code**, or type the new code in cell **B2** of the Settings tab. Everyone is signed out straight away and needs the new code. Change it each term and whenever a staff member leaves.
- If many wrong codes are tried in a short time, entry pauses for 15 minutes, so nobody can sit and guess it.
- Share the code in person, on the staff WhatsApp group or in a staff meeting. Don't put it on the website, in GitHub or on a public notice board.
- A shared code can't tell people apart, so teachers' and monitors' names come from what is chosen in each form.

## PDF reports

PDFs are saved in the "Marian Teacher Administration Reports" folder in the school account's Drive and kept private. Staff download them through the tool, which checks the school access code first. To give SMT direct access to the folder, share it with them from Drive.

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
