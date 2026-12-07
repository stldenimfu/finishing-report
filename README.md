# Production Reports – Finishing, Dyeing & Warping, Weaving

Staff sign in, type the day's figures on a phone or computer, and anyone signed in can download the month's PowerPoint (same design as the Report Builder) or an Excel copy of the data.

The data is stored in Firebase (Google), not in this repository. Only people you add can sign in.

## One-time setup

### 1. Firebase project
1. Go to https://console.firebase.google.com and click **Add project**. Name it `finishing-report` and turn Google Analytics off.
2. On the project page, click the **</>** (Web) icon. Name the app `finishing` and click **Register app**.
3. Copy the block that starts `const firebaseConfig = {` and ends with `};`. You need it in step 3.

### 2. Sign-in and database
1. Click **Build › Authentication › Get started**, choose **Email/Password**, switch it on and click **Save**.
2. Open the **Users** tab, click **Add user**, and add yourself and each staff member (email + password).
3. Click **Build › Realtime Database › Create database**, choose **Singapore (asia-southeast1)** and **Start in locked mode**.
4. Open the **Rules** tab and delete everything in it. Paste the contents of `database.rules.json` and replace both `YOUR-EMAIL@example.com` with your own sign-in email. Click **Publish**. This lets everyone signed in enter data, while only you can change Settings.
5. Open the **Data** tab and click the **⋮** menu › **Import JSON**. Choose `finishing-data-import.json` (sent separately – do not put it on GitHub). This loads the settings, Jan–Oct 2026 monthly figures and November's daily data.

### 3. GitHub
1. Create a new repository called `finishing-report` (Public).
2. Click **uploading an existing file**, then drag in **all files and folders** from this zip (`index.html`, `app.js`, `book.js`, `core.js`, `config.js`, `style.css`, `lib`, `img`). Click **Commit changes**.
3. Open `config.js` and click the pencil icon. Replace `null` with the block you copied, from `{` to `}`:
   `window.FIREBASE_CONFIG = { apiKey: "…", authDomain: "…", databaseURL: "…", projectId: "…", … };`
   Check `databaseURL` is there. If not, copy it from the top of the Realtime Database **Data** tab. Click **Commit changes**.
4. Go to **Settings › Pages**, set **Branch** to `main` and the folder to `/ (root)`, and click **Save**.
5. After a minute the site is live at `https://<your-github-name>.github.io/finishing-report/`.

### 4. Allow the site to sign in
In Firebase, go to **Authentication › Settings › Authorized domains › Add domain** and enter `<your-github-name>.github.io`.

## Every day
**Daily entry** tab: pick the date and type:
- production
- downtime hours by cause (for each machine)
- processing yards
- Desize and Stenter downtime
- chemicals (kg)
- remarks

Then press **Save day**. A day can be opened and corrected at any time.

## Month end
- **Month** tab: shows which days are missing (tap a day to open it). Type the changeovers and remarks, the rejection yards, any manual KPI and the key challenges, then press **Save month items**.
- **Report** tab: pick the month and press **Download PowerPoint**. **Download Excel** gives a copy of the data, which also works on the Report Builder page.
- **Settings** tab (you only): targets, chemical prices, chemical standards, changeover and KPI standards.

## Departments and access (administrator)
- Pick the department at the top right. For a department marked "(not set up)", open **Settings** and press **Create**. Then set machine names, targets and standards.
- **Settings › Users and departments:** tick which departments each person may enter data for. Everyone signed in can view and download reports.
- **Past months** tab: type monthly totals for months that weren't entered day by day, so trend and year-to-date slides are complete.

## Data safety (version 8)
- **Review and save**: every save opens a check screen; changed boxes are highlighted with the old value.
- **Two people on one day**: only the boxes you changed are saved. If someone else changed the *same* box after you opened the day, nothing is saved and you are told who did it. Different boxes are merged.
- **History**: the History button on Daily entry shows every change and can restore an earlier version.
- **Month check and final submit** (Month tab): missing days, >24 h downtime, days without production; the administrator locks the month after the final check. Locked months cannot be changed by anyone (enforced by the database rules) until unlocked.
- **Backup** (Settings): downloads everything for the department as one file.
