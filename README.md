# cv

My CV, authored in Markdown and compiled to DOCX and PDF.

## Usage

The build script declares its own dependencies and runs with `uv`:

```bash
./build_cv.py          # build both formats
./build_cv.py docx
./build_cv.py pdf
./build_cv.py watch    # rebuild when cv.md changes
./build_cv.py clean
```

## Files

- `cv.md` — source
- `cv.docx`, `cv.pdf` — generated output
- `build_cv.py` — build CLI

## License

MIT
