# AAM RTI Excel Exporter (Android App)

An Android WebView app for Medical Officers / CHOs that loads `https://aam.mohfw.gov.in/` with a permanent **Download Data** bar at the bottom of the screen. Once you log in and navigate to **View Report -> Daily Entry Report**, tap **Download Data** to save the RTI Excel workbook directly to your phone's **Downloads** folder.

## How to Build the `.apk`

### Option A: Zero-Setup Cloud Build via GitHub Actions (Recommended)
1. Create a new private or public repository on GitHub.
2. Upload all files from this folder to the repository.
3. Open the **Actions** tab on GitHub -> select **Build Android APK** -> download the **`AAM-RTI-Exporter-APK`** artifact (`app-debug.apk`).
4. Install `app-debug.apk` on any Android phone (Android 7.0+).

### Option B: Build Locally with Android Studio
1. Open this folder in **Android Studio**.
2. Wait for Gradle sync to finish.
3. Click **Build -> Build Bundle(s) / APK(s) -> Build APK(s)**.
4. Find the compiled `.apk` in `app/build/outputs/apk/debug/app-debug.apk`.
