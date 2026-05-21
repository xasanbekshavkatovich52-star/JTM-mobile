# APK ni GitHub orqali yig'ish (Flutter kompyuterda kerak emas)

## Nima uchun?
Windows da `flutter` PATH muammosi bo'lsa, APK **bulutda** yig'iladi.

## Qadamlar

### 1. GitHub hisob
https://github.com — ro'yxatdan o'ting (bepul).

### 2. Yangi repository
- **New repository** → nom: `jtm-mobile` → Create
- **Upload files** → `JTM_mobile` ichidagi barcha fayllarni yuklang:
  - `main.py`, `engine.py`, `exports.py`, `ui_theme.py`
  - `JTM.py`, `normativlar_bundle.py` (bo'lsa)
  - `assets/` papka (rasmlar)
  - `pyproject.toml`, `requirements.txt`
  - `.github/workflows/build-apk.yml`

### 3. APK yig'ish
- Repo → **Actions** → **Build JTM APK** → **Run workflow** → Run
- 10–25 daqiqa kuting (yashil ✅)

### 4. Yuklab olish
- Ish tugagach → **Artifacts** → `JTM_Mobile_apk` → `.apk` fayl

Telefonga o'tkazing va o'rnating.

## Eslatma
- Birinchi marta xato chiqsa, **Actions** logini ko'ring
- `JTM.py` / `normativlar_bundle.py` repo da bo'lishi kerak

## WSL haqida
GitHub Actions = Linux server. **WSL o'rnatish shart emas.**
