# Contract Generator

Генератор трудовых договоров `.docx` из шаблонов на основе `.properties` файла.

## Требования

- Java 17+
- Maven 3.x

## Сборка

```bash
mvn package
```

Результат: `target/generator-1.0-SNAPSHOT.jar`

## Использование

```bash
java -jar target/generator-1.0-SNAPSHOT.jar /path/to/client/Client_Name.properties
```

### Структура папки клиента

```
client/
├── Ivan_Ivanov.properties      # данные для подстановки
├── sign.png                    # подпись (150×50 pt)
├── contract_1.docx             # результат из template_1.docx
└── contract_2.docx             # результат из template_2.docx
```

### Пример `.properties`

```properties
# Сотрудник
first-name=Ivan
last-name=Ivanov
dateOfBirth=15 May 1990
employee-email=ivan.ivanov@example.com
phone=+79001234567
addrHomeCountry=Russia, Moscow

# Паспорт
travelDocNum=45 1234567
issuedDate=10 January 2020
passportAuthority=MVD 77001
expirationDate=10 January 2030

# Договор
contract-date=Penza, March 1, 2026
contract-number=010326-1
position=Java Developer
salary=150000
country=Russian Federation
```

Если указан `income`, но не указан `salary`, то `salary = income`.

## Шаблоны

Обрабатываются только файлы `templates/template_*.docx`.

### Плейсхолдеры

- `${key}` — точное совпадение ключа
- `${ key }` — допускаются пробелы внутри скобок
- `${key_with_underscores}` — автоматически поддерживается для ключей с дефисами

### Подпись

В шаблоне вставьте `[SIGNATURE]` в место подписи. Генератор заменит его на изображение `sign.png` (150×50 px) или на линию `_________________`, если файл не найден.

Подпись ищется в двух местах (по порядку):
1. `<папка_properties>/<first-name>_<last-name>/sign.png`
2. `<папка_properties>/sign.png` (fallback)

Если файл не найден или пуст — вместо подписи вставляется линия `_________________`, а в консоль выводится предупреждение.

Обрабатываются: основной текст, таблицы, колонтитулы.

## Регенерация template_2.docx

```bash
mvn package
java -cp target/generator-1.0-SNAPSHOT.jar TemplateCreator
```

Создаёт `templates/template_2.docx` из `templates/contract_1.docx`, заменяя данные сотрудника и договора на плейсхолдеры. Данные работодателя (включая подпись) остаются в шаблоне без изменений.

Можно указать свои пути:
```bash
java -cp target/generator-1.0-SNAPSHOT.jar TemplateCreator input.docx output.docx
```
