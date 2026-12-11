# Fleet Mileage

Fleet Mileage is a phone-first odometer log for a vehicle fleet that also works offline. It mirrors the layout and formulas of a "Fleet Mileage Analysis" workbook, which has Dashboard, Settings and Log sheets. It runs in one of two modes.

- **Local mode** is the default. All data stays in the browser on this device, and you can import or export the .xlsx workbook.
- **Google Sheets mode** connects the app to your own Google Sheet through `apps-script/Code.gs`, a Google Apps Script web app. Drivers submit mileage from a shared link or QR code. The fleet admin unlocks the live dashboard, history and fleet management with a PIN.

## Connect a Google Sheet
1. Open the workbook in Google Sheets and choose **File › Save as Google Sheets**.
2. Go to **Extensions › Apps Script** and paste in [`apps-script/Code.gs`](apps-script/Code.gs). **Change `ADMIN_PIN`**; `DRIVER_CODE` is optional. Then save.
3. Choose **Deploy › New deployment › Web app**. Set Execute as to *Me* and Who has access to *Anyone*, then deploy and authorise.
4. In the app, open **Setup**, paste the Web app URL (it ends in `/exec`), tap **Connect** and unlock with your PIN.
5. Share the **Driver link** or QR code with drivers.

## How it works
- The app calls the script with POST requests sent as `text/plain` JSON, so the browser sends no CORS preflight request.
- Every write is protected by LockService, so readings submitted at the same moment can't overwrite each other.
- Before changing or deleting a row, the script checks that the row is still the one you picked.
- Too many wrong admin PINs lock admin for 10 minutes.
- If a phone has no signal, the reading waits on the phone and syncs once it's back online.

The repo holds no fleet data. Bundled libraries: SheetJS CE (Apache-2.0) and qrcode-generator (MIT).

