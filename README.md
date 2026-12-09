# OfflinePDF — 100% Oflayn PDF va Rasm Muharriri

Windows uchun yaratilgan, internetsiz (100% oflayn) ishlaydigan yengil va sodda PDF vositalar to‘plami.

## Imkoniyatlari
- **Images to PDF:** JPG, PNG, WebP, BMP, TIFF rasmlarni bitta yoki alohida PDF faylga aylantirish (A4, Portrait/Landscape, Margin sozlamalari bilan).
- **PDF to Images:** PDF sahifalarini yuqori sifatli rasmlarga ajratish.
- **Merge & Split PDF:** PDF fayllarni birlashtirish yoki kerakli sahifalarni kesib olish.
- **Rotate & Organize:** Sahifalarni aylantirish, o‘rnini almashtirish va o‘chirish.
- **Compress PDF:** PDF fayl hajmini kichraytirish.
- **Protect / Unlock:** PDF faylga parol qo‘yish yoki paroldan ochish.

## Yuklab olish (Windows)
Python o‘rnatmasdan to‘g‘ridan-to‘g‘ri ishlatish uchun o‘ng tomondagi **[Releases](../../releases)** bo‘limidan `OfflinePDF.exe` faylini yuklab oling.

## Manba kodidan `.exe` yasash
```bash
pip install -r requirements.txt
pyinstaller --noconsole --onefile --name "OfflinePDF" app.py
```
