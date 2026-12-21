# HESABLA — Riyaziyyat tətbiqi

Samir Balakişiyev · WhatsApp 055 795 86 25

Sayt: https://samirbalakishiyev.github.io/hesabla/

## Necə işləyir
- İlk dəfə açan hər kəs qeydiyyatdan keçir: ad, soyad, telefon (bir dəfə).
- 5 gün pulsuz. Sonra hesab bloklanır: "1 aylıq abunə haqqı 5 AZN" + WhatsApp düyməsi.
- Müəllim paneli: "Samir Balakişiyev" yazısındakı **S** hərfinə toxunun → şifrə (bir dəfə).
- "💳 Ödəniş edib" → 1, 2, 4 və ya 6 ay. Müddət həmin gündən hesablanır, bitəndə yenidən bloklanır.
- Bir nömrə maksimum 2 cihazda. 3-cü cihaz üçün paneldə "📱 +1 cihaz" basılır.
- Rəylər ("✓ Oxudum"), Elan lövhəsi ("Oxudum" basan şagirddə elan gizlənir), İrəliləyiş (eyni nömrə ilə başqa cihazda nəticələr geri gəlir).

## Google Cədvəl (bir dəfəlik quraşdırma)
1. Google Drive → Yeni → Google Cədvəl. Adı: "HESABLA".
2. Uzantılar → Apps Script. Oradakı kodu silin, `Kod.gs` faylının hamısını yapışdırın (şifrə yazılmış nüsxə Samir müəllimə ayrıca göndərilib). 💾 Yadda saxlayın.
3. Yerləşdir (Deploy) → Yeni yerləşdirmə → Növ: Veb tətbiq. İcra edən: Mən. Giriş: Hər kəs.
4. "Yerləşdir" → icazələri verin → çıxan Veb tətbiq URL-ini (…/exec) kopyalayın.
5. Bu URL `index.html`-də `SHEET_URL` kimi yazılır.

Kod.gs dəyişəndə: Yerləşdir → Yerləşdirmələri idarə et → ✏️ → Versiya: Yeni versiya → Yerləşdir (URL dəyişmir).
