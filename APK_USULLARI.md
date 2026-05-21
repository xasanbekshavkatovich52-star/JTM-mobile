# APK yig'ish usullari (taqqoslash)

## 1. Windows + Flutter (hozirgi loyiha)
- **Kerak:** Flutter, Android SDK, `flet build apk`
- **Qiyinlik:** O'rtacha (PATH, SDK)
- **Tavsiya:** Bir marta sozlasangiz, keyin oson

## 2. WSL (Linux Windows ichida)
- **Mumkin:** Ha
- **Osonroqmi?** ❌ Ko'pincha **qiyinroq**
- **Sababi:** WSL ichida yana Flutter + Android SDK + Java o'rnatasiz
- USB/emulyator ham qo'shimcha sozlash kerak
- Flet rasmiy: Windows da Windows Flutter, WSL emas

## 3. Linux (VirtualBox / boshqa kompyuter)
- Xuddi WSL kabi: Flutter + Android SDK kerak
- Linux da ba'zan `flet build apk` yaxshi ishlaydi, lekin SDK baribir kerak

## 4. macOS
- Flutter + Android SDK (Xcode iOS uchun alohida)
- Windows foydalanuvchi uchun yangi qurilma kerak

## 5. GitHub Actions (bulutda yig'ish) ⭐ ENG OSON (kompyuteringizda Flutter shart emas)
- Kod GitHub ga yuklanadi
- Server Linux da APK yig'iladi
- Siz faqat tayyor `.apk` ni yuklab olasiz
- Bepul (limit bilan)

## 6. PWA / Web (APK emas)
- `flet run --web` — brauzerda ishlaydi
- Telefonga "Asosiy ekranga qo'shish"
- Play Store / to'liq APK emas

## Xulosa
| Usul | Flutter kompyuterda? | Osonlik |
|------|---------------------|---------|
| Windows tuzatish | Ha | ⭐⭐⭐ |
| WSL | Ha (Linuxda) | ⭐ |
| GitHub Actions | Yo'q | ⭐⭐⭐⭐ |
| Web/PWA | Yo'q | ⭐⭐⭐⭐⭐ |

**WSL** — "boshqa OS" emas, aslida Linux; Flutter muammosini **ko'chiradi**, yo'qotmaydi.
