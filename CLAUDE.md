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
- Date defaults: if `start` is absent, today's date (`dd-MM-yyyy`); if `contract-end` is absent, `start + visa_duration` months (default 12). These are needed by template_4/5/6
- Unknown `${...}` placeholders are removed from the output (never leak literally)

## Templates (in `templates/`)
| File | Notes |
|------|-------|
| `template_1.docx` | Professional Service Agreement |
| `template_2.docx` | Employment Contract (remote work) |
| `template_3.docx` | Employment contract; employer signature is a page-absolute VML image (`margin-top:566pt`) — moved down so it no longer overlaps the text (backup: `template_3.docx.bak`) |
| `template_4.docx` | from `c2.docx` — BONTROMAR LLC (employer fixed) / employee fields as placeholders |
| `template_5.docx` | from `c3.docx` — IE Riabov (employer fixed) / employee fields as placeholders |
| `template_6.docx` | from `c4.docx` — PandaDoc (client fixed) / contractor fields as placeholders; SOW exhibits (`October 15th, 2022`, USD amounts) intentionally untouched |
| `c2.docx`, `c3.docx`, `c4.docx` | Sources for template_4/5/6 |
| `contract_1.docx`, `contract_2.docx` | Source files, not used directly |


## Integration into PS (TODO)

### Required steps:
1. **Build JAR** — `mvn package` in this dir
2. **Add LibreOffice** — for DOCX→PDF conversion:
   ```bash
   sudo apt install libreoffice
   ```
3. **Create wrapper script** (e.g., `generate_contract.sh` in PS root):
   ```bash
   #!/bin/bash
   PROP_FILE=$1
   USER_DIR=$(dirname "$PROP_FILE")
   cd "$USER_DIR"

   # Generate DOCX (templates loaded relative to JAR, no copying needed)
   java -jar /home/ihar/projects/java/contract/target/generator-1.0-SNAPSHOT.jar "$(basename "$PROP_FILE")"

   # Convert first generated DOCX to PDF as contract_def.pdf
   libreoffice --headless --convert-to pdf Generated_*.docx
   mv Generated_*.pdf contract_def.pdf
   ```
4. **Call from `do.sh`** before contract processing (around line 1086):
   ```bash
   if [ ! -f contract_def.pdf ]; then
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

## Helper scripts
- `extract_templates.py` — extracts text from all templates for inspection
- `make_templates.py` — regenerates `template_4/5/6.docx` from `c2/c3/c4.docx`
  - `python3 make_templates.py` (needs `lxml`); edits raw `word/document.xml` via lxml,
    so images, VML shapes, hyperlinks and tables are preserved (unlike POI)
  - Replacement lists `C2`/`C3`/`C4` at the top of the file map original personal data to
    `${...}` placeholders (employee name, address, phone, e-mail, passport, occupation,
    salary, contract dates); employer data stays hardcoded
  - Employee INN/SNILS are not present in client properties, so those lines become
    `Passport ${travelDocNum} issued ${issuedDate}`
  - Verifies that no original strings remain (`check_leftovers`)
