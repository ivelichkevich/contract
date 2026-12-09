# Project: contract (generator)

## Overview
Maven project to generate employment contract `.docx` files from templates using Apache POI. **Needs integration into PS pipeline** — `do.sh` expects `contract_def.pdf` in user directory.

## Build
```bash
cd /home/ihar/projects/java/contract
mvn package
# Output: target/generator-1.0-SNAPSHOT.jar (main class: ContractGenerator)
```

## Usage
```bash
java -jar /home/ihar/projects/java/contract/target/generator-1.0-SNAPSHOT.jar /path/to/client/User_Name.properties
```
- Reads properties from `.properties` file
- Loads `templates/template_*.docx` relative to JAR location
- Outputs `contract_<N>.docx` in same dir as `.properties`
- Looks for signature at `<dir>/<First_Last>/sign.png`
- Placeholders: `${first-name}`, `${last-name}`, `${salary}`, `${position}`, etc. + `[SIGNATURE]` marker
- Supports spaces inside placeholders: `${ key }`
- Processes body, tables, headers and footers
- Date defaults: if `start` is absent, today's date (`dd-MM-yyyy`); if `contract-end` is absent, `start + visa_duration` months (default 12)
- Unknown `${...}` placeholders are removed from the output (never leak literally)

## Templates (in `templates/`)
Templates are the only sources now — the original `c2/c3/c4.docx` drafts were deleted;
edit `template_*.docx` directly.

| File | Notes |
|------|-------|
| `template_1.docx` | Professional Service Agreement |
| `template_2.docx` | Employment Contract (remote work) |
| `template_3.docx` | Employment contract; employer signature is a page-absolute VML image (`margin-top:566pt`) — moved down so it no longer overlaps the text (backup: `template_3.docx.bak`) |
| `template_4.docx` | BONTROMAR LLC (employer fixed) / employee fields as placeholders |
| `template_5.docx` | IE Riabov (employer fixed) / employee fields as placeholders |
| `contract_1.docx`, `contract_2.docx` | Source files, not used directly |


## Integration into PS

`/home/ihar/projects/ps/generate_contract.sh` (called from `do.sh` for `e33g`):
1. Builds all `contract_<N>.docx` via this JAR
2. Converts each to PDF with LibreOffice
3. Randomly picks one generated `contract_<N>.pdf` and hard-links it as `contract.pdf`
   (`ln -f`); `do.sh` therefore finds `contract.pdf` and skips regeneration

The older signing block in `do.sh` (`contract_def.pdf` → `contract13.pdf` / `contract34.pdf`)
is not triggered, because `generate_contract.sh` no longer produces `contract_def.pdf`.

### Required steps:
1. **Build JAR** — `mvn package` in this dir
2. **Add LibreOffice** — for DOCX→PDF conversion:
   ```bash
   sudo apt install libreoffice
   ```
3. **Call from `do.sh`** (already present, around line 1092):
   ```bash
   if ([ "$visa" = "e33g" ] || [ "$visa_new" = "e33g" ]) && [ ! -f contract.pdf ]; then
       ../../generate_contract.sh "$prop_file"
   fi
   ```

## Dependencies
- Java 17+
- Maven 3.x
- Apache POI 5.2.3
- LibreOffice (for PDF conversion in pipeline)

## Source
`src/main/java/ContractGenerator.java` — main generator.
- `main()` — loads props, finds templates, processes each
- `generateFromTemplate()` — POI document processing (body + headers + footers)
- `replaceTextInParagraph()` — handles `${key}` placeholders + `[SIGNATURE]` insertion
- Supports `${key}`, `${ key }` and `${key_with_underscores}` placeholders
- Preserves first run's formatting (bold, italic, font, size)
- Inserts signature image (150×50 px, converted to EMU) or fallback line

`src/main/java/TemplateCreator.java` — regenerates `templates/template_2.docx` from `contract_1.docx`.
- Replaces employee/contract data with placeholders
- Keeps employer data and employer signature hardcoded
- Run: `java -cp target/generator-1.0-SNAPSHOT.jar TemplateCreator`
