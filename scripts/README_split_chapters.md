# Split Chapters Script - README

Questo documento descrive le funzioni presenti in split_chapters.ps1, la logica di naming dei file capitolo e la conversione automatica da Word a Markdown.

## Scopo

Lo script legge un file sorgente (`.md` o `.docx`), individua i capitoli, crea un file Markdown per ogni capitolo e genera (opzionalmente) un file index.

## Parametri principali

- SourceFile: file di input (`.md` oppure `.docx`).
- DestDir: cartella di output per i file generati.
- BookTitle: titolo libro usato nell'index.
- ChapterNumberPadding: padding del numero capitolo nel contenuto (es. 01, 02).
- ParagraphNumberPadding: padding del numero paragrafo nel contenuto (es. 01, 02).
- ChapterHeaderPattern: regex per riconoscere l'header del capitolo.
- ChapterSplitPattern: regex per dividere il documento in blocchi capitolo.
- NoIndex: se presente, non genera il file index.
- ChapterLevel: valore Livello per il nome file capitolo (default: 02).
- ChapterModule: valore Modulo per il nome file capitolo (default: CH).
- NamingDate: data usata nel nome file (formato YYYY-MM-DD).
- RevisionNumber: revisione minima iniziale (default: 0 => r00).
- AutoConvertWord: abilita conversione automatica per input `.docx`.
- PandocCommand: comando/path per l'eseguibile pandoc.
- ConvertedMarkdownDirectory: cartella per markdown convertiti da Word (default: `DestDir/.converted`).
- KeepConvertedMarkdown: se true mantiene i markdown temporanei convertiti da Word.
- EnablePostProcessing: pulizia automatica del contenuto generato (spazi finali e righe vuote duplicate).
- UseChapterTemplate: se true applica un template ai capitoli generati.
- ChapterTemplatePath: percorso template markdown con placeholder per il rendering del capitolo.

Default corrente:

- Se `UseChapterTemplate` e true e `ChapterTemplatePath` non viene passato, lo script usa automaticamente `Vaults/McOFiction/Notes/Templates/Chapter Template - Fast Drafting Minimal.md`.

Placeholder template supportati:

- `{{FRONTMATTER}}`
- `{{TITLE}}`
- `{{CHAPTER_HEADING}}`
- `{{CHAPTER_NUMBER}}`
- `{{CHAPTER_NUMBER_PADDED}}`
- `{{RAW_TITLE}}`
- `{{SHORT_TITLE}}`
- `{{BOOK_TITLE}}`
- `{{SOURCE_DOCUMENT}}`
- `{{NODE}}`
- `{{LEVEL}}`
- `{{MODULE}}`
- `{{REVISION}}`
- `{{BODY}}`

Template disponibili nel vault:

- `Vaults/McOFiction/Notes/Templates/Chapter Template.md` (base)
- `Vaults/McOFiction/Notes/Templates/Chapter Template - Narrative.md` (narrative card estesa)
- `Vaults/McOFiction/Notes/Templates/Chapter Template - Fast Drafting Minimal.md` (bozza rapida, molto snello)
- `Vaults/McOFiction/Notes/Templates/Chapter Template - Editing Pass Structural.md` (revisione strutturale)

## Naming grammar dei capitoli

Formato file capitolo:

[Livello]_[Modulo]_[TitoloBreve]_[Data]_[Rev].md

Dettagli:

- Livello: ChapterLevel (default 02)
- Modulo: ChapterModule (default CH)
- TitoloBreve: derivato dal titolo capitolo in CamelCase
- Data: NamingDate nel formato YYYY-MM-DD
- Rev: rNN (2 cifre minime), es. r00, r01, r10

Esempio:

02_CH_TheIntrusion_2026-05-27_r00.md

## Funzioni

### New-ParagraphSections

Input:

- Body
- ParagraphNumberPadding

Comportamento:

- Divide il body in paragrafi su righe vuote.
- Salta paragrafi vuoti.
- Salta paragrafi composti solo da marker tipo ^id.
- Rimuove marker finali tipo ^id.
- Restituisce blocchi Markdown con heading, ad esempio:

```markdown
## Paragraph 01
testo paragrafo
```

### Convert-ToChapterShortTitle

Input:

- RawTitle

Comportamento:

- Estrae token alfanumerici.
- Converte in CamelCase.
- Se non trova token validi, usa Untitled.

Esempio:

- "the intrustion" -> "TheIntrustion"
- "chapter-2: the return" -> "Chapter2TheReturn"

### Get-NextChapterRevisionNumber

Input:

- DestinationDirectory
- Level
- Module
- ShortTitle
- Date
- MinimumRevision

Comportamento:

- Cerca file esistenti con stesso prefisso:
  Level_Module_ShortTitle_Date_rNN.md
- Se trova revisioni, usa max + 1.
- Garantisce almeno MinimumRevision.

Risultato pratico:

- Primo file: r00
- Successivo stesso nodo base: r01
- Poi r02, r03, ...

### New-ChapterFileNodeName

Input:

- ShortTitle
- Level
- Module
- Date
- RevisionNumber

Output:

- Nodo filename in formato:
  Level_Module_ShortTitle_YYYY-MM-DD_rNN

## Flusso logico

1. Legge SourceFile.
2. Divide il contenuto in blocchi capitolo.
3. Per ogni capitolo:
   - Estrae numero e titolo.
   - Crea TitoloBreve in CamelCase.
   - Calcola revisione progressiva.
   - Costruisce nome file con grammar standard.
   - Trasforma il body in sezioni paragrafo.
   - Scrive file capitolo.
4. Se NoIndex non e impostato, crea il file index.

## Esempi di esecuzione

Esecuzione base:

pwsh -File ./scripts/split_chapters.ps1 -SourceFile "Alektorophobia_revised.md"

Con cartella custom e data fissa:

pwsh -File ./scripts/split_chapters.ps1 -SourceFile "book.md" -DestDir "Notes/Book" -NamingDate "2026-05-27"

Con revisione minima forzata:

pwsh -File ./scripts/split_chapters.ps1 -SourceFile "book.md" -RevisionNumber 5

Input Word con conversione automatica:

pwsh -File ./scripts/split_chapters.ps1 -SourceFile "book.docx" -DestDir "Notes" -AutoConvertWord true -PandocCommand "pandoc"

Con template e post-processing:

pwsh -File ./scripts/split_chapters.ps1 -SourceFile "book.docx" -DestDir "Notes" -UseChapterTemplate true -ChapterTemplatePath "Vaults/McOFiction/Notes/Templates/Chapter Template.md" -EnablePostProcessing true

Variante fast drafting minimal:

pwsh -File ./scripts/split_chapters.ps1 -SourceFile "book.md" -DestDir "Notes" -UseChapterTemplate true -ChapterTemplatePath "Vaults/McOFiction/Notes/Templates/Chapter Template - Fast Drafting Minimal.md"

Variante editing pass (revisione strutturale):

pwsh -File ./scripts/split_chapters.ps1 -SourceFile "book.md" -DestDir "Notes" -UseChapterTemplate true -ChapterTemplatePath "Vaults/McOFiction/Notes/Templates/Chapter Template - Editing Pass Structural.md"

Senza index:

pwsh -File ./scripts/split_chapters.ps1 -SourceFile "book.md" -NoIndex

## Note operative

- Se DestinationDirectory non esiste, viene creata.
- SourceFile deve esistere, altrimenti lo script termina con errore.
- Se SourceFile e `.docx`, serve Pandoc disponibile.
- Il file index mantiene il formato wiki link usato nel vault.
