import org.apache.poi.util.Units;
import org.apache.poi.xwpf.usermodel.*;
import java.io.*;
import java.net.URI;
import java.nio.file.*;
import java.time.LocalDate;
import java.util.*;
import java.util.regex.Matcher;
import java.util.regex.Pattern;

public class ContractGenerator {

    public static void main(String[] args) {
        if (args.length == 0) {
            System.err.println("Использование: java -jar generator.jar <путь_к_файлу.properties>");
            System.exit(1);
        }

        String propsPath = args[0];
        File propsFile = new File(propsPath);
        if (!propsFile.exists()) {
            System.err.println("Ошибка: Файл не найден по пути: " + propsPath);
            System.exit(1);
        }

        // Базовая директория, где лежит файл свойств (папка клиента)
        Path baseDir = propsFile.getAbsoluteFile().getParentFile().toPath();

        // Папка с шаблонами Word — относительно JAR файла
        Path templatesDir = getTemplatesDir();

        try {
            Properties props = new Properties();
            try (InputStream input = new FileInputStream(propsFile)) {
                props.load(input);
            }

            // Если в properties есть income, но нет salary, приравниваем их
            if (props.getProperty("salary") == null && props.getProperty("income") != null) {
                props.setProperty("salary", props.getProperty("income"));
            }

            // Дат договора в properties клиентов нет. Чтобы в шаблонах 4-6
            // не оставалось пустых мест ("valid till ."), подставляем:
            //   start        — сегодняшняя дата
            //   contract-end — start + visa_duration месяцев (по умолчанию 12)
            if (isBlank(props.getProperty("start"))) {
                props.setProperty("start", LocalDate.now().format(DATE_FORMAT));
            }
            if (isBlank(props.getProperty("contract-end"))) {
                props.setProperty("contract-end", defaultContractEnd(props.getProperty("start"), props.getProperty("visa_duration")));
            }

            String firstName = props.getProperty("first-name", "Unknown");
            String lastName = props.getProperty("last-name", "Unknown");

            // Поиск подписи: сначала <First_Last>/sign.png, затем рядом с .properties
            String folderName = firstName + "_" + lastName;
            Path signaturePath = baseDir.resolve(folderName).resolve("sign.png");
            File signatureFile = signaturePath.toFile();

            if (!signatureFile.exists()) {
                Path fallbackPath = baseDir.resolve("sign.png");
                if (fallbackPath.toFile().exists()) {
                    signatureFile = fallbackPath.toFile();
                    System.out.println("Найдена подпись (fallback): " + signatureFile.getAbsolutePath());
                } else {
                    System.out.println("ВНИМАНИЕ: Подпись не найдена:");
                    System.out.println("  " + signaturePath.toAbsolutePath());
                    System.out.println("  " + fallbackPath.toAbsolutePath());
                }
            } else {
                System.out.println("Найдена подпись: " + signatureFile.getAbsolutePath());
            }

            // Проверяем наличие папки с шаблонами — только template_*.docx
            File[] templateFiles = templatesDir.toFile().listFiles((dir, name) -> name.matches("template_.*\\.docx"));
            if (templateFiles == null || templateFiles.length == 0) {
                System.err.println("Ошибка: В папке 'templates' нет файлов template_*.docx!");
                System.err.println("Искали в: " + templatesDir.toAbsolutePath());
                System.exit(1);
            }

            // Сортируем для предсказуемого порядка
            Arrays.sort(templateFiles, Comparator.comparing(File::getName));

            // Проходимся по каждому шаблону в папке
            for (File template : templateFiles) {
                // template_1.docx -> contract_1.docx
                String baseName = template.getName().replace(".docx", "").replaceFirst("^template_", "");
                String docName = "contract_" + baseName + ".docx";
                Path outputPath = baseDir.resolve(docName);

                generateFromTemplate(template, outputPath.toFile(), props, signatureFile);
                System.out.println("Сгенерирован: " + outputPath.toAbsolutePath());
            }

            System.out.println("Готово! Все документы созданы.");

        } catch (Exception e) {
            System.err.println("Произошла ошибка при генерации:");
            e.printStackTrace();
        }
    }

    private static void generateFromTemplate(File templateFile, File outputFile, Properties props, File signatureFile) throws Exception {
        try (XWPFDocument document = new XWPFDocument(new FileInputStream(templateFile))) {

            // 1. Основное тело документа
            processParagraphs(document.getParagraphs(), props, signatureFile);
            processTables(document.getTables(), props, signatureFile);

            // 2. Колонтитулы
            for (XWPFHeader header : document.getHeaderList()) {
                processParagraphs(header.getParagraphs(), props, signatureFile);
                processTables(header.getTables(), props, signatureFile);
            }
            for (XWPFFooter footer : document.getFooterList()) {
                processParagraphs(footer.getParagraphs(), props, signatureFile);
                processTables(footer.getTables(), props, signatureFile);
            }

            // Сохранение
            try (FileOutputStream out = new FileOutputStream(outputFile)) {
                document.write(out);
            }
        }
    }

    private static void processParagraphs(List<XWPFParagraph> paragraphs, Properties props, File signatureFile) throws Exception {
        for (XWPFParagraph p : paragraphs) {
            replaceTextInParagraph(p, props, signatureFile);
        }
    }

    private static void processTables(List<XWPFTable> tables, Properties props, File signatureFile) throws Exception {
        for (XWPFTable table : tables) {
            for (XWPFTableRow row : table.getRows()) {
                for (XWPFTableCell cell : row.getTableCells()) {
                    processParagraphs(cell.getParagraphs(), props, signatureFile);
                    // Рекурсивно обрабатываем вложенные таблицы
                    processTables(cell.getTables(), props, signatureFile);
                }
            }
        }
    }

    private static void replaceTextInParagraph(XWPFParagraph p, Properties props, File signatureFile) throws Exception {
        String paragraphText = p.getText();
        if (paragraphText == null || paragraphText.isEmpty()) return;

        // 1. Обработка текстовых плейсхолдеров (с поддержкой пробелов: ${ key })
        String replacedText = replacePlaceholders(paragraphText, props);

        // 2. Обработка подписи
        boolean hasSignature = replacedText.contains("[SIGNATURE]");
        if (hasSignature) {
            replacedText = replacedText.replace("[SIGNATURE]", "");
        }

        boolean hasReplacement = !replacedText.equals(paragraphText) || hasSignature;

        // 3. Если были замены, перезаписываем абзац
        if (hasReplacement && !p.getRuns().isEmpty()) {
            // Запоминаем форматирование первого run
            XWPFRun firstRun = p.getRuns().get(0);
            boolean isBold = firstRun.isBold();
            boolean isItalic = firstRun.isItalic();
            String fontFamily = firstRun.getFontFamily();
            int fontSize = firstRun.getFontSize();

            // Полностью очищаем абзац от старых runs
            for (int i = p.getRuns().size() - 1; i >= 0; i--) {
                p.removeRun(i);
            }

            // Вставляем очищенный и замененный текст.
            // Символы табуляции (\t) восстанавливаем как <w:tab/>, иначе номер
            // пункта ("1.5", "2.1.") прилипает к тексту.
            if (!replacedText.trim().isEmpty()) {
                String[] parts = replacedText.split("\t", -1);
                for (int i = 0; i < parts.length; i++) {
                    if (i > 0) {
                        p.createRun().addTab();
                    }
                    if (parts[i].isEmpty()) {
                        continue;
                    }
                    XWPFRun newRun = p.createRun();
                    newRun.setText(parts[i]);
                    newRun.setBold(isBold);
                    newRun.setItalic(isItalic);
                    if (fontFamily != null) newRun.setFontFamily(fontFamily);
                    if (fontSize != -1) newRun.setFontSize(fontSize);
                }
            }

            // Если была метка подписи, вставляем картинку
            if (hasSignature) {
                XWPFRun sigRun = p.createRun();
                if (signatureFile.exists() && signatureFile.length() > 0) {
                    try (InputStream picStream = new FileInputStream(signatureFile)) {
                        // Размер в пунктах, конвертируется в EMU (150x50 pt ≈ 5.3x1.8 cm)
                        sigRun.addPicture(picStream, Document.PICTURE_TYPE_PNG, signatureFile.getName(),
                                Units.toEMU(150), Units.toEMU(50));
                        System.out.println("  Подпись вставлена: " + signatureFile.getAbsolutePath());
                    }
                } else {
                    sigRun.setText("_________________");
                    System.out.println("  ВНИМАНИЕ: вместо подписи вставлена линия (файл не найден или пуст)");
                }
            }
        }
    }

    /**
     * Заменяет плейсхолдеры вида ${key}, ${ key }, ${key_with_underscores}.
     */
    private static String replacePlaceholders(String text, Properties props) {
        if (text == null || !text.contains("${")) return text;

        String result = text;
        for (String key : props.stringPropertyNames()) {
            String value = props.getProperty(key);
            if (value == null) continue;

            result = replacePlaceholder(result, key, value);

            // Также поддерживаем вариант с подчёркиваниями
            String underscoreKey = key.replace("-", "_");
            if (!underscoreKey.equals(key)) {
                result = replacePlaceholder(result, underscoreKey, value);
            }
        }
        // Ключей, которых нет в properties (например, inn, snils, contract-end),
        // в готовом договоре быть не должно — вычищаем оставшиеся ${...}
        return UNRESOLVED_PLACEHOLDER.matcher(result).replaceAll("");
    }

    private static final Pattern UNRESOLVED_PLACEHOLDER = Pattern.compile("\\$\\{\\s*[A-Za-z0-9_-]+\\s*\\}");

    private static final java.time.format.DateTimeFormatter DATE_FORMAT =
            java.time.format.DateTimeFormatter.ofPattern("dd-MM-yyyy");

    private static boolean isBlank(String s) {
        return s == null || s.isBlank();
    }

    /** Дата окончания договора: start + visa_duration месяцев (по умолчанию 12). */
    private static String defaultContractEnd(String start, String visaDuration) {
        java.time.LocalDate begin;
        try {
            begin = java.time.LocalDate.parse(start, DATE_FORMAT);
        } catch (Exception e) {
            begin = java.time.LocalDate.now();
        }
        int months = 12;
        try {
            if (!isBlank(visaDuration)) months = Integer.parseInt(visaDuration.trim());
        } catch (NumberFormatException ignored) {
            // оставляем 12 месяцев
        }
        return begin.plusMonths(months).format(DATE_FORMAT);
    }

    private static String replacePlaceholder(String text, String key, String value) {
        // Регулярное выражение: ${key}, ${ key }, ${  key  }
        String regex = "\\$\\{\\s*" + Pattern.quote(key) + "\\s*\\}";
        return text.replaceAll(regex, Matcher.quoteReplacement(value));
    }

    // Определяет папку templates относительно JAR файла
    private static Path getTemplatesDir() {
        try {
            URI uri = ContractGenerator.class.getProtectionDomain().getCodeSource().getLocation().toURI();
            Path jarPath = Paths.get(uri);

            Path baseDir = jarPath.toFile().isDirectory() ? jarPath : jarPath.getParent();

            // Ищем templates в той же папке, где JAR
            Path templatesInJarDir = baseDir.resolve("templates");
            if (Files.exists(templatesInJarDir)) {
                return templatesInJarDir;
            }

            // Пробуем на уровень выше (для target/generator-1.0-SNAPSHOT.jar -> project root)
            Path templatesInParent = baseDir.getParent().resolve("templates");
            if (Files.exists(templatesInParent)) {
                return templatesInParent;
            }

            // Fallback: текущая рабочая директория
            return Paths.get("templates");
        } catch (Exception e) {
            return Paths.get("templates");
        }
    }
}
