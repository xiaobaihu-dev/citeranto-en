# Citeranto-en

This software converts citations in Word documents between Zotero, EndNote, Mendeley and Word's built-in format. Citations stay editable and can be linked to your library. This makes it easier to meet different format requirements and lets co-authors who use different reference managers work on the same paper.

## Installation

You will need [Python](https://www.python.org/downloads/) 3.8 or newer. Citeranto uses only Python's standard library. To install:

**Windows:** download `citeranto-en.zip` from the [latest release](../../releases), unzip it, and double-click `citeranto.exe`. It can also be run directly with Python commands, such as `py citeranto.py` (see [COMMANDS.txt](COMMANDS.txt)).

**macOS, Linux, or with Git:**

```bash
git clone https://github.com/xiaobaihu-dev/citeranto-en.git
cd citeranto-en
python3 citeranto.py
```

(On Windows, type `py` instead of `python3`.)

## Usage

Choose a conversion, select a Word file (.docx) with Zotero, EndNote, Mendeley or Word citations, and click **Run**. Your original file is never changed; the new files are saved in the same folder. The name of the file will be based on your end-conversion software.

### When converting to EndNote

1. Select the Word file and click **Run**. This writes `Draft_EndNote_import.xml`, but no Word file yet.
2. In EndNote, import that file: File > Import > File, Import Option "EndNote generated XML".
3. In EndNote, export the whole library: File > Export, type XML.
4. In Citeranto, select this export under "EndNote export (.xml)" and click **Run** again. This writes `Draft_EndNote.docx`.
5. Open it in Word and click EndNote > Update Citations and Bibliography.

**Result:** the citations are linked to your EndNote library.

**If your EndNote library already has the references:** start at step 3. No import file is written, unless some references are missing; in which case it holds only the missed references.

### When converting to Zotero

1. Select the Word file and click **Run**. This writes `Draft_Zotero.docx`.
2. Open it in Word and click Zotero > Refresh.

**Result:** working Zotero citations that carry their own reference data will be added. You can stop at this step if you don't need them linked to your library.

**To link them to your Zotero library:**

1. In Zotero, import `Draft_Zotero_import.json`: File > Import.
2. Click **Run** again. This writes `Draft_Zotero_2.docx`.
3. Open it in Word and click Zotero > Refresh.

**Result:** the citations are linked, so edits in your Zotero library reach the document.

**If your Zotero library already has every reference,** the first run links them, and no import file is written.

### When converting to Mendeley

1. Select the Word file and click **Run**. This writes `Draft_Mendeley.docx`.
2. Open it in Word and click References > Mendeley Cite.

**Result:** working Mendeley Cite citations that carry their own reference data will be added. You can stop here if you don't need them linked to your library.

**To link them to your Mendeley library:**

1. In Mendeley Reference Manager, import `Draft_Mendeley_import.xml`: Add references > Import library > EndNote XML.
2. In a new, blank Word document, insert all the imported references with Mendeley Cite, and save it.
3. In Citeranto, select this document under "Word file with Mendeley Cite citations" and click **Run** again. This writes `Draft_Mendeley_2.docx`.

**Result:** the citations are linked, so edits in your Mendeley library reach the document.

**If your Mendeley library already has every reference,** do not import anything, or they will be listed twice.

1. In a new, blank Word document, insert these references with Mendeley Cite, and save it.
2. In Citeranto, select your Word file and this document, and click **Run**. The citations are linked at once, and no import file is written.

### When converting to Word's built-in citations

1. Select the Word file and click **Run**. This writes `Draft_Word.docx`.
2. Open it in Word and choose a style: References > Style.

**Result:** Word manages the citations itself. There is nothing to import, and no reference manager is needed. The references are stored in the document and are not linked to any library.

## Demo video

A demo video (about 8 minutes) is in the [latest release](../../releases).

## Privacy

Citeranto runs on your own computer and makes no network connections. It does not upload your document or your library.

## Getting help

If something goes wrong, please open a work ticket: sign in to GitHub, go to the [Issues](../../issues) page of this project, and click **New issue**. When you do, please say which programs and versions you use, and copy the message that Citeranto showed.

Work tickets are public, so please don't attach unpublished work. If a file is needed, a small sample with made-up references that shows the same problem is best.

## How it was made

Citeranto was written with Claude (Anthropic), an AI coding assistant. The author prompted what it should do and tested it in Word with Zotero, EndNote, and Mendeley.

## License

This software is licensed under the [MIT License](LICENSE).

Citeranto is an independent project. It is not affiliated with or endorsed by Zotero, EndNote (Clarivate), Mendeley (Elsevier), or Microsoft. Product names are trademarks of their owners.
