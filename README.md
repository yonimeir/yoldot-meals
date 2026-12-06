# ארוחות ליולדות — מחולל גיליון Google Sheets

דף אינטרנט קצר ומינימליסטי למנהלות וליולדות, שיוצר בלחיצת כפתור גיליון Google Sheets נקי ומסודר ב-Drive של היוזמה.

## קישורים חיים
- **מסך מנהלות:** https://yonimeir.github.io/yoldot-meals/
- **שאלון ליולדת (ללא גישה לגיליון):** https://yonimeir.github.io/yoldot-meals/?mode=mother

## מבנה הפרויקט
- `index.html` — ממשק הווב הסטטי שמתארח ב-GitHub Pages.
- `apps-script/Code.gs` — קוד הגיבוי של Google Apps Script (שיוצר את הגיליון ב-Drive, מושך פרשת שבוע וחגים מ-Hebcal, ושולח התראה למנהלת במייל כשממלאת היולדת).

## עדכון עתידי
ערכו את `index.html` ובצעו `git push` — האתר ב-GitHub Pages מתעדכן אוטומטית תוך כדקה.
