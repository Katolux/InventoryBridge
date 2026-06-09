# Running On A Tablet

V1 runs as a local Flask server on a Windows computer. The Android tablet uses a browser to access that
server over the same Wi-Fi network.

## Windows Computer

For a pilot installation, double-click `InventoryBridge.exe`. The app starts the local server and opens
the browser automatically. No Python or VS Code installation is needed.

When running from the project folder during development:

```powershell
.\start_inventorybridge.bat
```

The launcher uses the packaged executable when available and otherwise uses the project virtual
environment.

## Android Tablet

1. Connect the tablet to the same Wi-Fi network as the Windows computer.
2. Open InventoryBridge on the Windows computer.
3. Scan the QR code shown under `Tablet / Handy Verbindung`, or enter the displayed URL.

The address is detected again whenever the home page is loaded. If no suitable private-network
address is available, the app shows a warning instead of a QR code.

For manual troubleshooting, find the Windows computer IP address with:

```powershell
ipconfig
```

3. On the tablet, open:

```text
http://COMPUTER_IP_ADDRESS:5000
```

For example:

```text
http://192.168.1.25:5000
```

The Windows firewall may ask whether Python can accept local network connections. Allow access on the
private network if you want the tablet to reach the app.

## Cloud Drive Files

For V1, OneDrive and Google Drive files should first be downloaded or synced locally on the Windows
computer. Then upload the local Excel workbook through the app.

Direct OneDrive, Google Drive, or other cloud-drive integration is out of V1 scope.

## Workbook Safety

The uploaded workbook is stored as the immutable source file for the session. Exports are written as
new workbook copies under `data/exports/`.

For a packaged installation, `data/`, `instance/`, and `data/inventorybridge.log` are created beside
the executable so pilot files remain visible and easy to back up.
