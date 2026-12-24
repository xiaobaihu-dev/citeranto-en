# Tests

```
python tests/run_all.py            # run everything (about a minute)
python tests/run_all.py run_types  # run only some scripts
python tests/run_all.py --update   # accept the current outputs as the expected ones
```

Each `run_*.py` script builds Word documents, EndNote XML exports or a stand-in Zotero database in a
work folder (a temporary folder, or `CS_WORK`), runs `citeranto.py` (or `CS_TOOL`) on them, and prints
what came out. `run_all.py` compares each script's output with `expected/<script>.txt`, after replacing
paths, dates and the version number with placeholders. After a change that is meant to alter the
output, check the differences it shows, then run `--update` and commit the new expected files.

- `run_tagscript.py` needs Node.js; it is skipped without it.
- `run_launch.py` (the double-click launcher) runs on Linux only; elsewhere it is skipped, since the launcher
  would open a real window or message box there. It also checks that `citeranto.exe` holds the icon and was
  built for the current version.
- `run_look.py` checks what the window says about a Word file as soon as it is chosen (`quick_look`).
- `run_alltypes.py` takes one reference of every Zotero item type, every EndNote reference type (the seven of newer
  EndNote versions too) and every Mendeley type, each with every field it has, through every direction (Zotero,
  EndNote and Mendeley Cite, each to the others and back, with Zotero's import of the import file imitated, and to
  Word's own citations), and one Citavi reference of every Citavi type to all four, and prints what changed on each
  way. It also checks which references count as one (in a document, and between a
  document and a library: e-mails of one subject, acts of one name, data set versions, chapters called
  "Introduction" ...), that a citation of several references stays one citation, `tools/mendeley_probe.py` and
  `tools/app_probe.py` (with EndNote and Zotero imitated). Its Mendeley data has what Mendeley Cite gives every
  reference (an empty journal abbreviation), and cases seen with the Mendeley probe: a TV episode that Mendeley
  made a Film, a report number kept as the ISBN, a book's series number as the issue, a name whose particle
  Mendeley gives apart ("van den" + "Berg", which Zotero's import would shorten to "Berg"); and the second run to
  EndNote with the records as EndNote exports them ("All match.").
- `run_mendeley.py` checks to-mendeley: the Mendeley Cite citations, bibliography and add-in settings it writes
  (read back and compared with each other), linking through Mendeley ids, Mendeley Cite citations that fill a
  whole paragraph in every direction, the import file written for what Mendeley keeps, what linking to poorer
  Mendeley data will show (and `--keep-document-data`), "exclude author" that a numbered style never showed, and
  italics in titles (`<i>...</i>`, or none with `--plain-titles`), documents that already list another add-in
  (or an empty list), and the style a document was in (Zotero's stored preferences, Word's own).
  Its Mendeley Cite samples are built from the shapes of documents that Mendeley Cite saved; they hold only
  made-up references.
- `run_sources.py` converts Word's own citations and Citavi citations to Zotero, EndNote and Mendeley Cite; its
  second Word document has the harder cases (volume with pages, hidden title and year, the sources' languages,
  a simple field, a source list in UTF-16, a month given as a number, a person with one name) and a tracked change
  in a citation, which stops the first EndNote run before it writes anything. A third has Word citations side by
  side (a space between them, Word's proofing marks, nothing at all, text between them), which become one citation
  in every direction, and stay apart with `--no-join`.
- `run_toword.py` checks to-word: one Zotero item of every type, every field filled in, through Word's source list
  and back (the Word source type each gets and what it loses), what the converted file holds (fields, source list,
  bibliography content controls, package parts), citation forms, EndNote and Mendeley Cite citations, a document
  that has a source list already, and the uncited sources of a Word document carried to Zotero, EndNote and
  Mendeley (and `--no-uncited`).
- `run_wordtypes.py` takes one Word source of each of Word's 17 source types, every field of Word's format filled in
  with a value that can be traced, to Zotero, EndNote and Mendeley (their import files), and through Zotero back to
  Word's own citations; for each type it lists the values that do not arrive.
- `run_bugs.py` keeps cases of bugs that were fixed, such as a Zotero item merged twice (several addresses for one
  item); `run_misc.py` also checks the warnings about the reference data.
- `run_window.py` drives the window itself on a virtual screen, including the notes that show under the mouse:
  it needs Linux, tkinter and Xvfb (`sudo apt-get install xvfb`), and is skipped otherwise.
- `run_exe.py` compiles `tools/launcher/launcher.c` (the source of `citeranto.exe`) against stand-ins for the
  Windows functions it calls (`exe_shim/`) and checks what it asks Windows to do. It needs a C compiler on
  Linux or macOS. `run_exe_windows.py` runs the real `citeranto.exe` on Windows instead.
- `python tools/launcher/build.py --check` (needs `pip install ziglang==0.17.1`) rebuilds `citeranto.exe` and checks
  that it is the same, byte for byte; the workflow runs it on every push.
- `run_package.py` builds the package for users and checks that it works alone (below).
- The last part of `run_roundtrip.py` uses `mendeley_citations.docx` from
  [Pandoc's tests](https://github.com/jgm/pandoc/tree/main/test/docx). Put it in `tests/samples/` to
  include it; it is skipped otherwise (and the expected output assumes it is skipped).
- `tools/zotero_fields.py` regenerates the `ZOTERO_VARS` table in `citeranto.py` from Zotero's
  [schema.json](https://github.com/zotero/zotero-schema).
- `tools/mendeley_probe.py` checks Mendeley itself, by hand (cases 13 to 35, in EndNote XML only, are rarer types:
  which Mendeley type each EndNote type becomes): `write` makes made-up references in EndNote XML, RIS
  and BibTeX to import into Mendeley Reference Manager; after inserting them all with Mendeley Cite into a Word
  file, `read` that file shows field by field what each format brought through. Delete them in Mendeley afterwards
  (search ZZPROBE).
- `tools/app_probe.py` checks EndNote and Zotero themselves, by hand: `write` makes a Word file citing one
  reference of every Zotero item type (convert it to EndNote), one citing every EndNote reference type (convert it
  to Zotero) and an EndNote XML file with one record of each type number; `read` takes EndNote's XML export or
  Zotero's CSV export, with the import files Citeranto wrote, and the updated Word files, and shows reference by
  reference the type each got and where each value went. The steps are at the top of the file.

## The package

`python tools/package.py` writes the package for users, `citeranto-en.zip`, into `dist/`: the program, its start
files, its README, command list and license. A README link to anything else goes to the repository
(`repository-code` in CITATION.cff). `--check` unpacks the package into a new folder and checks it. Attach it to a
GitHub release under this name: the README links to it in the latest release.
