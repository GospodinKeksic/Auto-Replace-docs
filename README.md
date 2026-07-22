#Batch Document Replacer

A simple desktop tool to **batch replace or delete words** across multiple documents in a folder.

Supports:

* `.docx`
* `.odt`
* `.doc` (requires LibreOffice)

Built with Python and a modern UI using `customtkinter`.

---

## Features

*  Scan entire folders (including subfolders)
*  Replace or delete words in bulk
*  Multiple replacement rules at once
*  Optional case-sensitive matching
*  Works with Word and OpenDocument formats
*  Live processing log
*  Fast and lightweight

---

## Requirements

* Python 3.9+
* pip

### Python dependencies:

* customtkinter
* python-docx
* odfpy

### Optional:

* LibreOffice (required for `.doc` files)

---

## Installation

### 1. Clone the repository

```bash
git clone https://github.com/GospodinKeksic/batch-document-replacer.git
cd batch-document-replacer
```

### 2. Install dependencies

```bash
pip install -r requirements.txt
```

### 3. Run the app

```bash
python main.py
```

---

## How it works

* `.docx` files → processed using `python-docx`
* `.odt` files → processed using `odfpy`
* `.doc` files → converted via LibreOffice → processed → converted back

---

## Notes

* `.doc` support depends on LibreOffice being installed
* Formatting is preserved as much as possible, but complex documents may vary
* Always keep backups of important documents before running bulk operations

---

## Roadmap / Ideas

* Drag & drop folder support
* Preview changes before applying
* Regex support
* Export logs
* Undo functionality

---

## Contributing

Pull requests are welcome.
For major changes, open an issue first to discuss what you’d like to change.

---

## Disclaimer

This tool modifies files directly.
Use it responsibly and always test on copies first.
