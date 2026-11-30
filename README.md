# Arrangement Android project

This is an Android Studio / GitHub Actions project for the Arrangement teacher substitution planner.

## Build APK on GitHub using a phone
1. Create or open your GitHub repository.
2. Upload the **contents** of this ZIP (not the ZIP file itself) to the repository's `main` branch. Keep the `.github` folder.
3. Open the **Actions** tab and select **Build Arrangement APK**.
4. Wait for the green check mark.
5. Open the completed workflow run and download the `Arrangement-APK` artifact.
6. Extract the downloaded ZIP and install `app-debug.apk` on your Android phone.

## Current features
- Reads the `Tr_seperate` sheet (also accepts the sheet name with a trailing space).
- Select weekday 1–6 and manually select absent teachers from the imported teacher pool.
- Exclude present teachers from substitute allocation.
- Uses only teachers who have a blank period in the selected day's row; prevents double booking.
- Prefers teachers who have previously taught the class.
- Applies first-period restriction for Anita LIB and Pradeep, and a first-substitution preference for the seven special teachers described in the supplied rules.
- Exports the allocation to PDF and CSV (CSV opens in Excel).

## Important limitations
This is a first working version, not a complete implementation of every optimization in the supplied PDF. In particular, it does not yet implement a guaranteed equal-workload solver, full PGT/TGT class restrictions, Sunita's XI B/XII B preference, continuous-period constraints, or the optional period-count override controls. Review the generated allocation before using it operationally. CSV is Excel-compatible but is not a native `.xlsx` workbook.

The source workbook should contain a sheet named `Tr_seperate` or `Tr_seperate `, with teacher name in column A, day number in column C, and periods 1–8 in columns D–K.
