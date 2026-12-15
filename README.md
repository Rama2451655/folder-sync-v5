# Folder Sync Lite

A minimal Android app that uploads files from a local phone folder into a
SharePoint/OneDrive folder you've been sent a **share link** to — using only
the `User.Read` and `Files.ReadWrite` Microsoft Graph scopes.

## Why this might skip the admin-approval screen

Microsoft's default policy lets any user self-approve "low impact" scopes
like `Files.ReadWrite` (your own files + anything explicitly shared with
you). This app never asks for `Sites.ReadWrite.All` or `Files.ReadWrite.All`
— the scopes that get auto-blocked for unverified apps. Instead, it resolves
your share link through Graph's `/shares/{id}/driveItem` endpoint, which is
designed to work with the smaller `Files.ReadWrite` scope.

## The one thing this CANNOT fix

If Triovision's admin has switched tenant-wide **User consent = "Do not
allow"**, every third-party app — this one included — will still stop at
"Need admin approval" on first sign-in, no matter how small the scopes are.
That's a company-wide switch, not something fixable from inside an app. If
you hit that screen with this app too, it confirms the tenant is locked
down completely, and only an admin clicking "Grant admin consent" once (for
this app's Client ID) will unlock it — that's a 30-second action for them
regardless.

## Setup — do this once

### 1. App registration — already done, client ID is filled in
Your app `foldersync` is registered with:
- Client ID: `8fbd7beb-945c-4e8b-b7b8-c83c950f890d`
- Tenant ID: `64399442-0117-4b7a-bf35-aa468eb0b5bf`
- Supported account types: **My organization only** (single-tenant)

Both are already filled into `auth_config.json`, and the authority is set
to your tenant specifically (not `common`), to match "My organization
only." That's correct for this use case — only Triovision accounts should
be able to sign in anyway.

**One thing to double check** — go to this app's **API permissions** page
in Entra and confirm these two Microsoft Graph delegated permissions are
listed:
- `User.Read`
- `Files.ReadWrite`

Add them if missing (Add a permission → Microsoft Graph → Delegated
permissions). Do NOT add any `.All` scopes — that reintroduces the
admin-approval block this whole project is built to avoid.

### 2. Get your app's signature hash
MSAL needs your debug keystore's signature hash for the redirect URI. Run:
```
keytool -exportcert -alias androiddebugkey -keystore ~/.android/debug.keystore \
  -storepass android | openssl sha1 -binary | openssl base64
```
Copy the output (looks like `Abc123XyZ...=`).

### 3. Fill in the one remaining placeholder — the signature hash
Replace `REPLACE_WITH_YOUR_SIGNATURE_HASH` in both places (they must match exactly):
- `app/src/main/res/raw/auth_config.json` → the `redirect_uri` value
- `app/src/main/AndroidManifest.xml` → the `android:path` in the `BrowserTabActivity` intent-filter

Then back in Entra, under this app's **Authentication → Add a platform →
Android**: enter package name `com.trio.foldersynclite` and the same
signature hash from step 2.

The redirect URI format is always:
```
msauth://com.trio.foldersynclite/<signature-hash-url-encoded>
```

### 4. Build it
**Option A — Android Studio:** open the project folder and click Run. The
APK lands in `app/build/outputs/apk/debug/`.

**Option B — GitHub Actions (no Android Studio needed):**
1. Fill in `client_id` and `redirect_uri` in `auth_config.json` and the
   `android:path` in `AndroidManifest.xml` (steps above) *before* pushing,
   since this workflow builds exactly what's committed.
2. Push this folder to a new GitHub repo.
3. Go to the repo's **Actions** tab → you'll see "Build debug APK" run
   automatically, or click **Run workflow** to trigger it manually.
4. Once it finishes (green check), open the run → scroll to **Artifacts**
   → download `FolderSyncLite-debug-apk` → unzip it to get `app-debug.apk`.
5. Transfer that APK to your phone and install it (you'll need to allow
   "install unknown apps" for whatever app you use to open it).

Note: this repo has no `gradlew` wrapper jar committed, so the workflow
installs and runs Gradle directly rather than via `./gradlew`. If you build
locally in Android Studio instead, it generates the wrapper for you
automatically — no action needed there.

## Using the app
1. Tap **Sign in with company account** — use your Triovision email. After
   the first time, the app signs you in silently on later opens (no
   browser screen), as long as the token hasn't expired.
2. Choose a **destination**:
   - **My OneDrive** — type a path inside your own OneDrive, e.g.
     `Documents/PhotosSync`. The folder must already exist in OneDrive.
   - **SharePoint link** — paste a share link, e.g.
     `https://triovision-my.sharepoint.com/:f:/g/personal/proslideplanning_triovisioninternational_com/IgDzfVIABULPQaXfQ4ZlnGmkASfBtA6YPRN8cjjVxo2h9GI`
3. Tap **Pick local folder to sync** and choose the phone's **source**
   folder with your files/photos.
4. Tap **Sync now**. The app:
   - Lists what's already in the destination folder
   - Skips any local file whose **name and file size** both already match
     something there (duplicate)
   - Uploads only the files that are actually new

## Finding duplicates already sitting in the destination
Tap **Find duplicates in destination (anytime)** — this doesn't touch your
local folder at all, it just scans whatever destination is currently
selected (OneDrive path or SharePoint link) and reports files inside it
that duplicate each other, e.g. leftover `photo(1).jpg` copies from past
syncs. It groups by content hash when available (so a renamed copy is
still caught), and falls back to matching name+size otherwise.

## Known limitations of this minimal version
- Does not walk subfolders — only uploads files directly inside the picked
  source folder, and only checks duplicates one folder level deep (not
  recursively).
- Duplicate detection compares name + size, not file content. Two
  different files that happen to share both a name and an exact byte size
  would be (incorrectly) treated as duplicates — rare, but possible. A
  content-hash comparison (quickXorHash) can be added if you need it to be
  exact.
- Simple upload only works reliably under ~4 MB per file; large videos need
  Graph's "upload session" API instead (ask if you want this added).
- No automatic/background sync — it's a manual "tap to sync" button, not a
  continuous watcher.
- Single account only (`account_mode: SINGLE` in auth_config.json).
- The OneDrive destination path must already exist; this version doesn't
  auto-create missing folders (ask if you want that added too).

## If you still get "Need admin approval" after all this
That confirms the block is coming from Triovision's tenant-wide consent
policy, not from this app's permission choices. Send your IT/Global Admin
this app's Client ID and ask them to click "Grant admin consent" once —
after that, every Triovision employee can use it without seeing the screen
again.
