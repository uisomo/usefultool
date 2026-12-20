# TestFlight / GitHub Pages guide

## A. GitHub Pages (web version, 5 minutes, free)

1. Merge this branch into `main` (the Pages workflow only deploys from `main`).
2. GitHub repo -> **Settings -> Pages -> Build and deployment -> Source: GitHub Actions**.
3. The `Deploy guide to GitHub Pages` workflow runs on its own (or run it from the Actions tab).
4. Open `https://<your-user>.github.io/usefultool/` on the iPhone in Safari. Optional: Share -> Add to Home Screen.

## B. TestFlight (native iOS app)

The iOS project in `ios-app/` is the web app wrapped with Capacitor. The workflow
`.github/workflows/testflight.yml` builds it on a cloud Mac and uploads it to TestFlight.
You do not need a Mac yourself, but you do need the following one-time setup.

### One-time setup (you, ~30 min)

1. **Apple Developer Program** membership (US$99/year): https://developer.apple.com/programs/
2. **Bundle ID**: Certificates, Identifiers & Profiles -> Identifiers -> `+` -> App IDs -> App.
   Use `com.uisomo.machiaruki` (or change `appId` in `ios-app/capacitor.config.json`
   and `PRODUCT_BUNDLE_IDENTIFIER` in `ios-app/ios/App/App.xcodeproj/project.pbxproj` to match).
3. **App record**: App Store Connect -> Apps -> `+` New App, pick that bundle ID.
4. **API key**: App Store Connect -> Users and Access -> Integrations -> App Store Connect API ->
   generate a key with the **Admin** role. Download the `.p8` file (only possible once) and note the
   Key ID and Issuer ID.
5. Find your **Team ID** (developer.apple.com -> Membership details).
6. In the GitHub repo -> Settings -> Secrets and variables -> Actions, add:

   | Secret | Value |
   |---|---|
   | `APPLE_TEAM_ID` | 10-character Team ID |
   | `ASC_KEY_ID` | API Key ID |
   | `ASC_ISSUER_ID` | Issuer ID (a UUID) |
   | `ASC_KEY_P8` | full text of the `.p8` file, including the BEGIN/END lines |

### Each release

1. GitHub -> Actions -> **Build and upload to TestFlight** -> Run workflow.
2. After ~10-15 minutes the build appears in App Store Connect -> TestFlight (it shows
   "Processing" for a few more minutes). The build number is the workflow run number.
3. Add yourself under Internal Testing (up to 100 people on your App Store Connect team, no review).
   Install the TestFlight app on the iPhone and accept the invite.

### Updating the app content

The app shown in TestFlight is a copy of `location-audio-story/*.html`. After editing those files,
just run the workflow again: it copies the latest files in before building.

## What is different in the native wrapper

- Works the same: GPS triggering, filters, planner, Wikipedia, Google Places, typed/AI chat, speech output.
- **Push-to-talk mic does not work** inside the wrapped app (iOS web views have no Web Speech
  recognition). The app tells the user to tap the text box and use the keyboard's dictation mic instead.
- **Background behaviour is not solved yet.** Background audio mode is declared, but the web view's
  geolocation is not guaranteed to keep running with the screen off. The app still keeps the screen awake while
  guiding. True screen-off tracking needs a native location plugin (next step: add
  `@capacitor-community/background-geolocation` and feed fixes into `onFix`).
- The app icon is Capacitor's placeholder; replace `ios/App/App/Assets.xcassets/AppIcon.appiconset/AppIcon-512@2x.png`
  with a 1024x1024 PNG.

## Not verified

The workflow and Xcode project were prepared on Linux and have **not** been built: the first run may
need small fixes (typically a signing or bundle-ID mismatch). Open the failed run's log and send it over.
