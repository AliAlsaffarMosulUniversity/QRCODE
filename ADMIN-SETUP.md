# تفعيل لوحة الإدارة (Firebase)

1. https://console.firebase.google.com ← Add project ← اسم مثل `library-guide-mosul` (Analytics غير لازم).
2. Build ← Firestore Database ← Create database ← Production mode ← أقرب موقع.
3. Firestore ← Rules ← الصق محتوى ملف `firestore.rules` ← Publish.
4. Build ← Authentication ← Get started ← Sign-in method ← Google ← Enable.
5. Authentication ← Settings ← Authorized domains ← Add domain: `alialsaffarmosuluniversity.github.io`
6. Project settings (⚙️) ← Your apps ← Web (`</>`) ← سجّل التطبيق ← انسخ القيم الأربعة: apiKey, authDomain, projectId, appId.
7. ضعها في `index.html` داخل `const FB={...}`. (مفتاح apiKey ليس سريًا؛ الحماية في قواعد Firestore.)

لإضافة أدمن جديد: عدّل البريد في `firestore.rules` (ثم Publish) وفي `FB.admins` داخل `index.html`.
