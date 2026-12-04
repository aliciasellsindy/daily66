# My Daily 66 (phone app) - setup

Static web app. Taps are stored on the phone first, then sent to the existing My Daily 66 Apps Script
(`/exec`) by background `fetch()`. No Google sign-in on the phone.

## Files to publish (GitHub Pages, repo `daily66`, branch main, folder /)
index.html, manifest.webmanifest, sw.js, apple-touch-icon.png, icon-192.png, icon-512.png, favicon-32.png, .nojekyll
(README-SETUP.md and apps-script-additions.gs are harmless to publish but not needed.)
All paths are relative, so it works at https://aliciasellsindy.github.io/daily66/ .
NEVER publish the sync code. It is not in any of these files.

## Alicia - one-time steps
A. GitHub (2 min): github.com > New repository > name `daily66`, Public, no README > Create.
   (The Cursor agent then pushes the files and turns on Pages.)
B. Script update (5 min, laptop):
   1. Open the My Daily 66 v2 script, open Code.gs.
   2. Select all (Cmd+A), delete, paste the whole contents of the READY file Keys gives you
      (it already contains your sync code). Save (Cmd+S).
   3. Deploy > Manage deployments > pencil > Version: **New version** > Deploy.
      Keep "Who has access: Anyone". The /exec URL stays the same.
C. Phone: Safari > open https://aliciasellsindy.github.io/daily66/ > Share > Add to Home Screen.
   Open it from the Home Screen icon, paste the sync code once, tap Save and connect. Done.

## Check from a computer after step B (read-only)
curl -sL "<EXEC_URL>?api=ping&t=<SYNC_CODE>"   ->  {"ok":true,"today":"YYYY-MM-DD"}
