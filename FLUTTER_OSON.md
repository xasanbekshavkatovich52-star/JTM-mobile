# Flutter — eng oson o‘rnatish (Windows)

3 ta usul. **1-usul** eng tez (ZIP allaqachon yuklangan bo‘lsa).

---

## 1-usul — BIR BOSISH (tavsiya)

1. `JTM_mobile` papkasida **`OSON_FLUTTER.bat`** ni ikki marta bosing.
2. Skript Flutter ni `C:\flutter` ga ko‘chiradi va PATH ga qo‘shadi.
3. Yangi **PowerShell** oching → `flutter --version` yozing.

Keyin Android Studio o‘rnating (2-usul, 2-qadam) va:

```powershell
flutter doctor
flutter doctor --android-licenses
```

---

## 2-usul — PATH siz sinash (1 daqiqa)

ZIP ochilgan papkada:

**`flutter_console.bat`** faylini ikki marta bosing.

Qora oyna ochiladi — unda Flutter tayyor. Yozing:

```
flutter doctor
```

Bu vaqtinchalik; doimiy uchun 1-usul yoki 3-usul qadam 2 kerak.

---

## 3-usul — Chocolatey (agar yoqilgan bo‘lsa)

Administrator PowerShell:

```powershell
choco install flutter -y
```

Keyin yangi terminal: `flutter doctor`

---

## Android (APK uchun — bitta dastur)

1. https://developer.android.com/studio — yuklab o‘rnating.
2. **Standard** → Finish.
3. Birinchi ochishda SDK yuklanishini kuting.
4. PowerShell:

```powershell
flutter doctor --android-licenses
```

(Hamma savolga `y`)

---

## Git (ba’zan kerak bo‘ladi)

PowerShell (oddiy):

```powershell
winget install Git.Git
```

---

## Hammasi tayyor bo‘lsa

```powershell
cd C:\Users\user\Desktop\JTM_mobile
.\BUILD_APK.ps1
```

---

## Qisqa eslatma

| Nima | Qayerda |
|------|---------|
| Flutter SDK | `C:\flutter` |
| Sizning dastur | `Desktop\JTM_mobile` |
| APK skripti | `BUILD_APK.ps1` (JTM_mobile ichida) |

**Xato:** `BUILD_APK.ps1` ni Flutter (`Downloads\...\flutter`) papkasida ishga tushirmang!
