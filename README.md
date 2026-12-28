# DocToFlare

Turns Word and PDF files into MadCap Flare topics, so you don't have to rebuild headings, lists and tables by hand.

- **`convert_doc.py`** converts one file.
- **`folder_watcher.py`** watches a folder and converts every file you add or update.

## What it converts

| Word | Flare topic |
|---|---|
| Headings 1 to 4 | `h1` to `h4`, with bookmarks |
| Bulleted, numbered and nested lists | Lists that keep their style and numbering |
| Tables, including merged cells | Tables that use your Flare table style |
| JSON and XML samples | Code blocks |
| `Note:` paragraphs | Paragraphs that use your note class |
| Pictures | Saved to a folder, with a marker in the topic |

PDF files give simpler results: headings are estimated, and lists and tables become plain text.

## Set up

You need [Python](https://www.python.org/downloads/) 3.9 or later. Download this project, open a terminal in its folder, and run:

**Mac**

```
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
```

**Windows** (Command Prompt)

```
py -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
```

The last line installs three libraries:

| Library | Why it is needed |
|---|---|
| [python-docx](https://pypi.org/project/python-docx/) | Reads the text, headings, lists, tables and pictures in Word files |
| [PyMuPDF](https://pypi.org/project/PyMuPDF/) | Reads PDF files and extracts their pictures |
| [watchdog](https://pypi.org/project/watchdog/) | Tells the folder watcher when a file is added or changed |

## Use it

**Convert one file.** Try it with the sample:

```
python convert_doc.py samples/sample.docx output/sample.htm
```

**Watch a folder.** Create the folders once, and then start the watcher:

```
mkdir uploads outputs
python folder_watcher.py
```

Copy files into `uploads`, and the topics appear in `outputs`. Press `Ctrl+C` to stop.

Then copy the `.htm` file and its `images` folder into your Flare project.

## Match your Flare styles

Change these two names at the top of `convert_doc.py`:

- **`TABLE_STYLE`**: your table style, such as `TableTopNavigation`
- **`NOTE_CLASS`**: your paragraph class for notes, such as `Note`

## Limitations

- Older `.doc` files must be saved as `.docx` first.
- Italic text is not kept.
- A heading numbered with Word's numbering button becomes a list item.

## License

[GNU AGPL v3.0](LICENSE)

---

DocToFlare is an independent project and is not affiliated with MadCap Software.
