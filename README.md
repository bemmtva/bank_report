Сверка данных: RpaBank vs Pindodo




Скрипт парсит два текстовых отчёта, сохраняет их в Excel и проводит сверку между ними.




--Как запустить

**Без Python (exe):**
```

После сборки файл появится в папке dist/. Переместите его в главную папку проекта перед запуском.

dist/main.exe
Перед запуском убедитесь, что файлы лежат по следующим путям:

RPA/RpaBank_report.txt
PINDODO/Pindodo_report.txt


С Python:
bashpip install -r requirements.txt
python main.py
```


--Результат
После запуска появятся три файла:

output_rpabank.xlsx — распарсенный отчёт RpaBank
output_pindodo.xlsx — распарсенный отчёт Pindodo
reconciliation.xlsx — результат сверки на трёх листах:

Успешные — записи, которые есть в обоих отчётах
RpaBank_неуспешные — только в RpaBank
Pindodo_неуспешные — только в Pindodo



--Библиотеки

pandas : обработка данных и экспорт в Excel
openpyxl : движок для записи xlsx
loguru : логирование


--Особенности

В файле RpaBank столбцы Local DateTime + Transaction ID склеены, как и Amount + Currency + Card Number - скрипт разбирает их через регулярные выражения
В файле Pindodo каждая транзакция записана вертикально (ключ-значение), скрипт собирает их в строки таблицы
Некоторые названия полей в Pindodo обрезаны из-за ширины колонки — скрипт склеивает их автоматически.
 (Electronic Commerce Security Level Indica 212                                                 
      tor        )
Логи сохраняются в app.log


--Примечание

.exe файл собран под Windows. На macOS и Linux используйте запуск через Python.