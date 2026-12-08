import org.apache.poi.xwpf.usermodel.*;
import java.io.*;
import java.nio.file.*;
import java.util.*;

/**
 * Creates template_2.docx from contract_1.docx by replacing employee and contract
 * data with placeholders. Employer data (including employer signature) stays hardcoded.
 *
 * Usage:
 *   java -cp generator.jar TemplateCreator [input.docx] [output.docx]
 *
 * Defaults:
 *   input:  templates/contract_1.docx
 *   output: templates/template_2.docx
 */
public class TemplateCreator {

    private static final List<String[]> REPLACEMENTS = new ArrayList<>();

    static {
        // Employee info
        REPLACEMENTS.add(new String[]{"Adelia Galimova", "${first-name} ${last-name}"});
        REPLACEMENTS.add(new String[]{"Adelia", "${first-name}"});
        REPLACEMENTS.add(new String[]{"Galimova", "${last-name}"});
        REPLACEMENTS.add(new String[]{"galadelyam@gmail.com", "${employee-email}"});
        REPLACEMENTS.add(new String[]{"2 July 2004", "${dateOfBirth}"});
        REPLACEMENTS.add(new String[]{"77 6584118", "${travelDocNum}"});
        REPLACEMENTS.add(new String[]{"27 June 2025", "${issuedDate}"});
        REPLACEMENTS.add(new String[]{"MVD 16001", "${passportAuthority}"});
        REPLACEMENTS.add(new String[]{"27 June 2035", "${expirationDate}"});

        // Contract details
        REPLACEMENTS.add(new String[]{"Penza, February 9, 2026", "${contract-date}"});
        REPLACEMENTS.add(new String[]{"090226-1", "${contract-number}"});
        REPLACEMENTS.add(new String[]{"Content Manager", "${position}"});
        REPLACEMENTS.add(new String[]{"RUB 450 962", "RUB ${salary}"});
        REPLACEMENTS.add(new String[]{"450 962", "${salary}"});

        // Generic
        REPLACEMENTS.add(new String[]{"Russian Federation", "${country}"});

        // Longest first to avoid partial replacements
        REPLACEMENTS.sort((a, b) -> Integer.compare(b[0].length(), a[0].length()));
    }

    public static void main(String[] args) throws Exception {
        Path input = args.length >= 1 ? Paths.get(args[0]) : Paths.get("templates/contract_1.docx");
        Path output = args.length >= 2 ? Paths.get(args[1]) : Paths.get("templates/template_2.docx");

        if (!Files.exists(input)) {
            System.err.println("Ошибка: входной файл не найден: " + input.toAbsolutePath());
            System.exit(1);
        }

        System.out.println("Создание " + output + " из " + input + "...");
        process(input.toFile(), output.toFile());
        System.out.println("Готово! Создан " + output + " (" + Files.size(output) + " байт)");
    }

    private static void process(File input, File output) throws Exception {
        try (XWPFDocument doc = new XWPFDocument(new FileInputStream(input))) {
            processParagraphs(doc.getParagraphs());
            processTables(doc.getTables());

            for (XWPFHeader header : doc.getHeaderList()) {
                processParagraphs(header.getParagraphs());
                processTables(header.getTables());
            }
            for (XWPFFooter footer : doc.getFooterList()) {
                processParagraphs(footer.getParagraphs());
                processTables(footer.getTables());
            }

            try (FileOutputStream out = new FileOutputStream(output)) {
                doc.write(out);
            }
        }
    }

    private static void processParagraphs(List<XWPFParagraph> paragraphs) {
        for (XWPFParagraph p : paragraphs) {
            processParagraph(p);
        }
    }

    private static void processTables(List<XWPFTable> tables) {
        for (XWPFTable table : tables) {
            for (XWPFTableRow row : table.getRows()) {
                for (XWPFTableCell cell : row.getTableCells()) {
                    processParagraphs(cell.getParagraphs());
                    processTables(cell.getTables());
                }
            }
        }
    }

    private static void processParagraph(XWPFParagraph p) {
        String text = p.getText();
        if (text == null || text.trim().isEmpty()) return;

        String newText = text;

        // Employee signature -> [SIGNATURE]; tolerant to whitespace, tabs and newlines
        newText = newText.replaceAll("Signature:\\s*/\\s*A\\.\\s*Galimova", "Signature: / [SIGNATURE]");
        newText = newText.replaceAll("Подпись:\\s*/\\s*A\\.\\s*Galimova", "Подпись: / [SIGNATURE]");

        for (String[] pair : REPLACEMENTS) {
            newText = newText.replace(pair[0], pair[1]);
        }

        if (!newText.equals(text) && !p.getRuns().isEmpty()) {
            XWPFRun firstRun = p.getRuns().get(0);
            boolean bold = firstRun.isBold();
            boolean italic = firstRun.isItalic();
            String font = firstRun.getFontFamily();
            int size = firstRun.getFontSize();

            for (int i = p.getRuns().size() - 1; i >= 0; i--) {
                p.removeRun(i);
            }

            XWPFRun run = p.createRun();
            run.setText(newText);
            run.setBold(bold);
            run.setItalic(italic);
            if (font != null) run.setFontFamily(font);
            if (size != -1) run.setFontSize(size);
        }
    }
}
