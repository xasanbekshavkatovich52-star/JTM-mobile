# Flutter ZIP — keyingi qadamlar (Windows)

## 1. ZIP ni ochish (muhim)

1. `flutter_windows_....zip` ni **o‘ng tugma → Extract All** (yoki 7-Zip).
2. Quyidagicha joyga chiqaring (bo‘shliqsiz yo‘l yaxshi):

```
C:\flutter
```

Natija: `C:\flutter\bin\flutter.bat` fayli bo‘lishi kerak.

**Noto‘g‘ri:** `C:\Users\user\Downloads\flutter\flutter\bin` (ikki marta `flutter` papka).
**To‘g‘ri:** `C:\flutter\bin\flutter.bat`

---

## 2. PATH ga qo‘shish

1. **Win + R** → `sysdm.cpl` → Enter  
2. **Advanced** → **Environment Variables**  
3. **User variables** → `Path` → **Edit** → **New**  
4. Qo‘shing: `C:\flutter\bin`  
5. **OK** → barcha oynalarni yoping.

**Yangi PowerShell** oching (eskisini yoping) va tekshiring:

```powershell
flutter --version
```

Versiya chiqsa — PATH to‘g‘ri.

---

## 3. Android Studio (APK uchun)

1. Yuklab oling: https://developer.android.com/studio  
2. O‘rnating → **Standard** installation.  
3. Android Studio oching → **More Actions** → **SDK Manager**:
   - **Android SDK Platform** (masalan API 34) — belgilang
   - **Android SDK Build-Tools**
   - **Android SDK Command-line Tools** — belgilang
4. **Apply** → yuklab olinadi.

SDK joyi odatda: `C:\Users\user\AppData\Local\Android\Sdk`

---

## 4. Flutter tekshiruvi

PowerShell:

```powershell
flutter doctor
```

Qizil bo‘lsa, ko‘rsatmalarga amal qiling. Ko‘pincha:

```powershell
flutter doctor --android-licenses
```

Har savolga `y` (yes) bosing.

Yana:

```powershell
flutter doctor
```

**Flutter** va **Android toolchain** yashil/oq bo‘lsa — APK yig‘ishga tayyorsiz.

---

## 5. JTM APK yig‘ish

```powershell
cd c:\Users\user\Desktop\JTM_mobile
python setup_assets.py
python -m pip install flet python-docx openpyxl
.\BUILD_APK.ps1
```

Tayyor fayl: `c:\Users\user\Desktop\JTM_mobile\JTM_Mobile.apk`

---

## Tez-tez muammolar

| Muammo | Yechim |
|--------|--------|
| `flutter` topilmadi | PATH ga `C:\flutter\bin` qo‘shing, yangi terminal |
| Android licenses | `flutter doctor --android-licenses` |
| cmdline-tools yo‘q | SDK Manager → Command-line Tools o‘rnating |
| Gradle xato | Internet yoqilgan bo‘lsin, `flutter doctor` qayta |
