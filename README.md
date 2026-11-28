# Harness Wire Comparison: phone app and WhatsApp assistant

This folder has three things:

| Folder | What it is |
|---|---|
| `web/` | The app itself (the same page as the PC version, adapted to phones). Published as an **installable web app** for Android and iPhone. |
| `package.json`, `capacitor.config.json`, `assets/`, `keystore/`, `.github/workflows/build-app.yml` | Turn `web/` into an **Android APK**, built for free by GitHub. |
| `whatsapp-bot/` | The **WhatsApp assistant**: send it the wire-list Excel files, it replies with the analysis and the Excel reports. Runs on Render. |

Wire lists, drawings and results stay on the phone in the app. Only the WhatsApp assistant sends files to a server (WhatsApp, then your Render server): check with IT that this is allowed for your wire lists before using it with real data.

---

## Part 1. Put the code on GitHub (10 minutes, once)

1. Create a free account on **github.com**.
2. Click **New repository**. Name: `harness-wire-app`. Choose **Public** (needed for the free web app address; the code contains no wire lists, drawings or company data). Click **Create repository**.
3. On the new repository page click **uploading an existing file**, then drag **all the files and folders** of this folder (unzipped) into the page, and click **Commit changes**.
   - Check that the folder `.github/workflows` was uploaded (some computers hide folders starting with a dot). If it is missing: **Add file > Create new file**, type the name `.github/workflows/build-app.yml`, paste the content of that file, **Commit changes**.
4. **Settings > Pages > Source: GitHub Actions**.
5. **Actions** tab: if asked, click **I understand my workflows, enable them**. Open **Build app > Run workflow**. It takes about 5 minutes.

## Part 2. Install the app

**Web app (Android and iPhone)**: after the build, the address is shown in **Settings > Pages**, it looks like `https://YOUR-NAME.github.io/harness-wire-app/`.
- Android (Chrome): open the address, tap **Install app** at the top (or the menu ⋮ > **Install app**).
- iPhone (Safari): open the address, tap **Share** > **Add to Home Screen**.
- After the first opening it works **without internet**.

**Android APK**: on the phone open the repository page > **Releases** > the latest **Harness Wire app** > `Harness-Wire.apk`. Open the downloaded file and allow "install unknown apps" for your browser when Android asks. Every new build installs over the old one and keeps your data.

In the app, the save and Excel buttons open the phone's **share sheet**: save to Files or Drive, or send directly by WhatsApp or e-mail.

To update the app later: replace `web/index.html` on GitHub (**Add file > Upload files**) and the build runs again by itself.

An App Store version for iPhone is not included: it needs an Apple developer account ($99/year) and a Mac. The web app gives the same features on iPhone.

## Part 3. The WhatsApp assistant

See [`whatsapp-bot/README.md`](whatsapp-bot/README.md).
