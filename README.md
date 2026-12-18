# NovaBill Universal 1.0
Offline Windows Forms (.NET Framework 4.8, Windows 10/11) from Novacraft Technology. No browser, activation, server or subscription. Single Windows user, one running instance. This is an initial desktop build.

## Installation aur pehla bill
1. NovaBill-Universal-Setup.exe se current Windows user ke liye install karein. Desktop shortcut se open karein.
2. Business & columns mein name, address, GSTIN (GST billing ke liye), prefix aur template select karein. Extra columns comma se alag karein. Template badalne par fields aur formula reset hote hain. Logo aur terms optional hain. Save business dabayein.
3. New bill mein item, Qty, Rate daalein. Medical mein batch, expiry, MRP, packing aur HSN milenge. Jewellery mein Net total grams, Rate per gram aur Making poori line ke charges hain. Default formula Net * Rate + Making hai. Making nahi hai to 0 daalein. Normal line ke liye Qty * Rate use karein. Formula ke field names case-sensitive hain. Decimal ke liye dot use karein.
4. GST tick karne par GST % bharna hai. Rate manually check karein. Inclusive tabhi tick karein jab entered price mein tax shamil hai. CGST + SGST ya IGST khud select karein. Untick karne par tax calculation bhi band hoti hai. Discount percentage tax se pehle apply hota hai.
5. Cash, UPI, Card, Bank mein Paid blank ka matlab full payment hai. Credit par blank ka matlab zero hai. Partial ke liye actual amount likhein. Preview se check karein. F8 ya Save bill se record save hoga aur preview khulega. Preview alone does not save. Hold ek draft per company rakhta hai. Resume us slot ko khali karta hai.
6. History & dues mein search, date filter, GST summary, CSV, payment, cancellation aur reprint hain. Copy to new bill se quotation ko sale banayein. Returns alag entries hain. Original outstanding automatically adjust nahi hota. Record payment cumulative paid amount update karta hai, separate payment ledger nahi hai.
7. Purchase stock badhata hai. Sale stock ghatati hai. Stock identity uses item plus Batch, IMEI, Serial, Barcode, Size and Colour if present. Stock quantities use Qty, not jewellery weight. Negative stock is allowed. Review last rate and tax before selling from stock. Expiry and serial fields are descriptive and not validated.
8. Backup ko external drive mein rakhein. Restore sab companies replace karta hai. Pehle automatic safety copy local folder mein banti hai. Data path is %LOCALAPPDATA%\Novacraft\NovaBill\NovaBill.sqlite. Local database and backups are not encrypted. Protect them and never commit business data.
9. Windows Settings > Apps > Installed apps > NovaBill Universal > Uninstall. Close the app first. Uninstall preserves business data.

## Printing
PDFsharp packages a 2480 x 3508 image in a single A4 PDF. Text is rasterized. Print A4 uses the same image fitted to the printer area. Up to 33 short lines. Long fields can reduce capacity. Split manually if the app refuses overflow. Rates, tax setup and business-specific invoice requirements need review before live use. No tax filing, cloud sync, staff permissions, thermal layouts or regulatory certification.

## Build
Install NSIS 3 in the default location and .NET Framework 4.8. From Windows PowerShell run .\build.ps1. It downloads and checks PDFsharp 1.50.5147. Windows provides winsqlite3.dll. The installer and program are unsigned. Run NovaBill.exe --test from a writable folder with an interactive desktop for sample data and a sample PDF in the working directory. This mode uses an isolated temporary database. Close any running instance first.

Initial verification used Mono with a virtual X display and a local SQLite library mapping. Windows setup, uninstall and printer drivers require device testing.
