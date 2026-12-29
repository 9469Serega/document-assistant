# Document Assistant

Skill для ChatGPT, який перевіряє, чи оформлено курсову або дипломну роботу за шаблоном. Також готує заготовки та виправляє форматування. Шаблони побудовано за правилами Херсонського державного університету.

## Що таке Skill

Skill — це папка з інструкцією, яку ChatGPT підключає, коли запит відповідає її опису. Завдяки цьому завдання щоразу виконується за однаковими правилами.

| Файл | Призначення |
| --- | --- |
| [SKILL.md](document-assistant/SKILL.md) | Назва, опис і порядок роботи |
| [scripts/compare.py](document-assistant/scripts/compare.py) | Точне порівняння двох DOCX |
| [assets](document-assistant/assets) | Шаблони [курсової](document-assistant/assets/Coursework.docx) та [дипломної](document-assistant/assets/Diploma.docx) |
| [references/khdu.md](document-assistant/references/khdu.md) | Вимоги ХДУ з посиланнями на документи |
| [agents/openai.yaml](document-assistant/agents/openai.yaml) | Назва та іконка в інтерфейсі |

Принципи створення: одне чітке завдання, конкретний опис із прикладами запитів, окремі файли для довідки та коду, перевірка на прикладах.

## Як користуватися

1. Завантажте проєкт через **Code → Download ZIP** і розпакуйте.
2. У ChatGPT відкрийте **Plugins → Skills → Add → Upload from your computer** і додайте папку `document-assistant` або її архів. Доступність залежить від тарифу ([довідка OpenAI](https://help.openai.com/en/articles/20001066-skills)).
3. Додайте роботу до чату й напишіть запит.

Якщо розділ Skills недоступний, додайте до звичайного чату архів папки `document-assistant` разом із роботою й напишіть: «Розпакуй архів, прочитай SKILL.md і виконай його інструкцію».

| Завдання | Приклад запиту |
| --- | --- |
| Аналіз | Перевір Example_errors.docx за шаблоном курсової |
| Підготовка | Підготуй заготовку курсової на тему «…» |
| Форматування | Виправ оформлення в копії та покажи зміни |

## Приклад

[Example_errors.docx](examples/Example_errors.docx) містить сім відхилень, [Example_fixed.docx](examples/Example_fixed.docx) — виправлена версія.

| Місце | У роботі | За шаблоном |
| --- | --- | --- |
| Структура | Немає заголовка | ВИСНОВКИ |
| Сторінка | Ліве поле 20 мм | 40 мм |
| Вступ, абзац 1 | Arial, 12 пт | Times New Roman, 14 пт |
| Вступ, абзац 2 | Відступ 0 мм, інтервал 1 | 12,5 мм, інтервал 1,5 |
| Підрозділ 2.1 | Ліворуч | За шириною |

## Запуск без ChatGPT

Потрібен Python 3.9 або новіший, додаткові пакети не потрібні. У Windows замість `python3` використовуйте `py -3`.

```bash
python3 document-assistant/scripts/compare.py document-assistant/assets/Coursework.docx examples/Example_errors.docx
python3 -m unittest discover -s tests
```

Перша команда порівнює роботу із шаблоном, друга запускає 20 тестів.

## Обмеження

Skill перевіряє оформлення, а не зміст чи авторство. Титул, номери сторінок, таблиці, рисунки та список джерел перегляньте у Word. Шаблони навчальні, тому остаточні вимоги звірте з методичкою кафедри.
