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
# From user profile directory:
java -jar ../../../java/contract/target/generator-1.0-SNAPSHOT.jar User_Name.properties
```
- Reads properties from `.properties` file
- Loads templates from `templates/*.docx` (relative to JAR or CWD)
- Outputs `Generated_<template>_<lastname>.docx` in same dir as `.properties`
- Looks for signature at `<dir>/<First_Last>/sign.png`
- Placeholders: `${first-name}`, `${last-name}`, `${salary}`, `${position}`, etc. + `[SIGNATURE]` marker

## Templates (in `templates/`)
| File | Size | Notes |
|------|------|-------|
| `c2.docx`, `c3.docx` | ~26K | Main contract templates |
| `c4.docx` | 130K | Complex template |
| `contract_1.docx`, `contract_2.docx` | 59-90K | Variants |
| `template_1-3.docx` | 72-102K | Additional templates |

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
   
   # Generate DOCX
   java -jar ../../../java/contract/target/generator-1.0-SNAPSHOT.jar "$(basename "$PROP_FILE")"
   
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
`src/main/java/ContractGenerator.java` — single file, ~170 lines.
- `main()` — loads props, finds templates, processes each
- `generateFromTemplate()` — POI document processing
- `replaceTextInParagraph()` — handles `${key}` placeholders + `[SIGNATURE]` insertion
- Supports both `${key}` and `${key_with_underscores}` placeholders
- Preserves first run's formatting (bold, italic, font, size)
- Inserts signature image (150×50 EMU) or fallback line