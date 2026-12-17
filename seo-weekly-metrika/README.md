# seo-weekly-metrika

Еженедельная выгрузка органического SEO-трафика (визиты) из Яндекс.Метрики по psbank.ru в Google Sheets.

Каждый понедельник в 09:00 МСК крон запускает ym_seo_weekly.py:
- тянет данные из Метрики (counter 18882175) за все недели с 01.06.2026 до последнего закрытого воскресенья;
- разбивает по 5 источникам (org, yan, goo, бренд, не-бренд) × 3 уровням URL (уровень 1, уровень 2, страницы входа) = 15 срезов;
- складывает в ~/Job/PSB/Site/ym_seo_weekly.xlsx;
- полностью пересобирает Google Sheet с актуальным списком URL, отсортированным по сумме визитов.

Атрибуция: CROSS_DEVICE_LAST_SIGNIFICANT (= «Последний значимый переход» в UI Метрики).
Бренд-словарь: псб, psb (contains). Бренд/не-бренд — только по Яндексу.
Время прогона: ~15 мин на 28 недель.

Токен Метрики читается из ~/.config/psb_seo_weekly/metrika_token.txt или env METRIKA_TOKEN.
OAuth Google Sheets: ~/.config/psb_seo_weekly/oauth_credentials.json (Desktop app из Google Cloud Console).

Запуск: python3 ym_seo_weekly.py
Крон: 0 9 * * 1 cd $HOME/Job/PSB/Site && /usr/bin/python3 ym_seo_weekly.py >> $HOME/Job/PSB/Site/cron.log 2>&1

Google Sheet: https://docs.google.com/spreadsheets/d/17_vYRTEOOHzG0ku8mHAXcGjNm7NJgRhTh1i0K3a6D2U/edit
