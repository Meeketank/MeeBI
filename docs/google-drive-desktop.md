# Google Drive on the start screen and in the desktop app

## What it does

- **Start screen list.** Once someone signs in with Google, the start screen lists every MeeBI
  workbook in their Drive, newest first. It shows who changed each file and when, whether it is
  shared or view only, and who has it open right now. One click opens a workbook, with no file
  chooser. The list checks Drive again every 15 seconds while the start screen is showing, and
  whenever MeeBI comes back into view, so a file saved on another device appears by itself.
- **Desktop app.** The Windows app gets the same Google sign-in, the same list, and the same live
  sync as the website. A workbook saved to Drive on the website opens in the app, and the other way
  round. While a workbook is open, edits travel both ways within a couple of seconds.

## Which files are listed

MeeBI asks Google only for `drive.file`. With that permission MeeBI sees only the files it created,
plus the files someone opened with it (through **Browse Drive…**, or from a shared link). That covers
every workbook saved from MeeBI, on any device signed in to the same Google account. A `.meebi` file
uploaded to Drive by hand appears in the list after it has been opened once with **Browse Drive…**.

Seeing every file in Drive would need a "restricted" Google permission. Google allows that only after
a yearly paid security review, and people are rightly wary of apps that can read their whole Drive.

## How the desktop sign-in works (src-tauri/src/google.rs)

Google does not let an app's own window host its sign-in page, so the app uses Google's flow for
installed apps:

1. MeeBI listens on `127.0.0.1` on a random free port, for this one sign-in only.
2. The person's web browser opens Google's page, where their account, passkeys and 2-step
   verification already are.
3. Google sends the browser back to that local address with a one-time code. MeeBI checks a random
   `state` value, so no other page can finish the sign-in.
4. MeeBI swaps the code for tokens using PKCE (S256), which proves it is the same program that
   started the sign-in.

The long-lived refresh token is stored in **Windows Credential Manager**, which Windows encrypts for
the signed-in Windows user. It is never written to a workbook or to the page's storage. The page
only ever receives the access token, which lasts one hour, and the app renews it quietly before it
runs out, with no window and no click. **Disconnect** revokes the sign-in with Google and removes it
from the computer.

## Setting it up (one time)

1. In the Google Cloud project that already holds the website's OAuth client, open
   **APIs & Services > Credentials > Create credentials > OAuth client ID** and choose
   **Desktop app**. It must be the **same project**: Drive ties `drive.file` access to the
   project, which is how a file saved on the website is open to the app.
2. In the GitHub repository settings, add:
   - variable `GOOGLE_DESKTOP_CLIENT_ID`: the new client ID
   - secret `GOOGLE_DESKTOP_CLIENT_SECRET`: its client secret (Google issues one to desktop
     clients and says it cannot be kept secret in an installed app; it is kept out of the logs
     anyway)
   - optional variable `VITE_GOOGLE_API_KEY`: the website's Picker API key, so **Browse Drive…**
     works in the app too. If that key has website restrictions, add `https://tauri.localhost`.
3. Build the app as usual (`.github/workflows/desktop.yml`). The values are compiled in through
   `MEEBI_GOOGLE_DESKTOP_CLIENT_ID` and `MEEBI_GOOGLE_DESKTOP_CLIENT_SECRET`. A build without them
   still works; it hides Google Drive, as before.

No redirect URI needs to be registered: Google accepts any `127.0.0.1` port for desktop clients.
