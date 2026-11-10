# AutoCalc Expert

Дефектовочный акт СТО голосом — прямо в браузере, без Telegram.

- Лендинг: https://avtomaster24bot-lab.github.io/autocalc-landing/
- Сервис: https://avtomaster24bot-lab.github.io/autocalc-landing/app/

## Как работает

1. Шаблон — встроенный дефектовочный акт (`app/template.xlsx`) или свой `.xlsx`.
2. Шапка — организация, дата, гос. номер, авто, VIN, одометр, № заказа.
3. Диктовка — микрофон браузера (Web Speech API, `ru-RU`) или текст.
4. Проверка — работы и запчасти в двух колонках, правка и удаление каждой позиции.
5. Excel — `Akt_<№>.xlsx`, 4 листа: База / +12% / +20% / +32%, итоги формулами.

Всё считается в браузере (`app/parser.js`, `app/filler.js`, ExcelJS 4.4.0 с CDN), ключи и сервер не нужны.

## Необязательный ИИ

`supabase/functions/autocalc-ai` — Edge Function. Если в секретах Supabase задан
`AGNES_API_KEY` (разбор текста, `agnes-2.5-flash`) и/или `GROQ_API_KEY`
(Whisper large-v3-turbo для аудио + Llama), сайт сам начнёт их использовать.
Без ключей работает локальный разбор.

## Проверка

```bash
npm i exceljs@4.4.0
node tests/run.js
```
