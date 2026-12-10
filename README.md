# Ombor hisob-kitob dasturi (Flask + SQLite)

## Imkoniyatlar

- **Login** — har bir xodim o'z login/paroli bilan kiradi; administrator foydalanuvchilarni boshqaradi.
- **Excel'dan import** — mahsulotlar `.xlsx` fayldan yuklanadi (mavjudlari yangilanadi, yangilari qo'shiladi).
- **Yangi mahsulot** qo'shish, tahrirlash, o'chirish/arxivlash.
- **Kunlik sotuv** — har kuni sotuvlar yoziladi; eski (o'tgan) sanadagi sotuvlarni ham kiritish mumkin.
- **Kirim** — omborga yangi tovar kelganda qoldiq oshadi.
- **Ombor qoldig'i** — har bir mahsulotdan qancha qolgani, kam qolgan/tugaganlari, ombor qiymati; Excel'ga yuklash.
- **Oylik hisobot** — eng ko'p sotilgan mahsulotlar (miqdor yoki summa bo'yicha), foyda, kunlik savdo,
  yil bo'yicha har oyning eng ko'p sotilgan mahsuloti; Excel'ga yuklash.

## Ishga tushirish

```bash
pip install -r requirements.txt
python app.py
```

Brauzerda oching: <http://127.0.0.1:5000>

Birinchi kirish: **login `admin`**, **parol `admin123`**. Tizim darhol yangi parol o'rnatishni so'raydi.

Boshqa kompyuterlardan (bir tarmoqda) kirish uchun: `HOST=0.0.0.0 python app.py`
(Windows PowerShell: `$env:HOST="0.0.0.0"; python app.py`).

Doimiy ishlatish uchun `waitress` tavsiya etiladi:
`pip install waitress` → `waitress-serve --port=5000 app:app`

## Excel fayl formati

Birinchi qatorda ustun nomlari (tartibi muhim emas):

| Kod | Nomi | Birligi | Kirim narxi | Sotish narxi | Qoldiq | Min. qoldiq |
|-----|------|---------|-------------|--------------|--------|-------------|

Kamida **Nomi** ustuni kerak. Dastur ichidagi «Shablonni yuklab olish» tugmasi tayyor namuna beradi.
Mahsulot kodi (kod bo'lmasa — nomi) bo'yicha taqqoslanadi.

## Muhim eslatmalar

- Ma'lumotlar `ombor.db` faylida saqlanadi — **zaxira nusxa** uchun shu faylni nusxalang.
- `secret.key` — sessiya kaliti; uni boshqalarga bermang.
- Sotuv kiritilganda qoldiq avtomatik kamayadi. Eski sotuvni faqat hisobot uchun kiritsangiz,
  «Ombor qoldig'idan ayirish» belgisini olib tashlang.
- Sotuv/kirimni o'chirsangiz, qoldiq qayta to'g'rilanadi.
