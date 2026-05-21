# JTM Mobile — Android APK

Desktop `JTM.py` dasturining mobil versiyasi (Flet). Barcha asosiy funksiyalar, Word eksport va maxfiy familya bo'yicha baho tuzatish saqlangan.

## O'rnatish (kompyuterda)

**Eng oson:** `APK_tayyorlash.bat` faylini ikki marta bosing (JTM.py nusxalaydi va APK yig'adi).

Yoki qo'lda:

```powershell
cd c:\Users\user\Desktop\JTM_mobile
copy ..\JTM.py JTM.py
pip install -r requirements.txt
python build_assets.py
```

`JTM.py` va `normativlar_bundle.py` APK ichiga kirishi uchun `JTM_mobile` papkasida bo'lishi shart.

## Sinov (telefon yoki emulyator)

```powershell
flet run main.py
```

## APK yig'ish

1. [Flutter SDK](https://flutter.dev) o'rnating (Flet APK uchun kerak).
2. Android Studio + SDK o'rnating.
3. Quyidagilarni bajaring:

```powershell
cd c:\Users\user\Desktop\JTM_mobile
pip install flet
python build_assets.py
flet build apk
```

APK joyi: `build/apk/` papkasida.

## Imkoniyatlar

| Funksiya | Mobil |
|----------|-------|
| Parol bilan kirish | Ha |
| Mashq tanlash / +/- | Ha |
| Ball, baho, guruh hisobi | Ha |
| Word / Excel / HTML eksport | Ha |
| JSON saqlash / yuklash | Ha |
| Maxfiy familya (`force_fix`) | Ha (eksport va statistikada) |
| Qator tahriri | Ro'yxat → Tahrirlash |
| Orqaga (undo) | Ha |

## Eslatma

- Birinchi marta `build_assets.py` ishga tushiring — normativlar bazasi APK ga qo'shiladi.
- Word fayl eksportdan keyin telefon "Ulashish" oynasini ochishi mumkin.
