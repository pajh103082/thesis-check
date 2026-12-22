# Thesis Check

[中文](README.md)

Drop in a Word file (.docx) before you submit your thesis. It lists figure, table, equation and reference numbers that do not match.

Use it here: https://pajh103082.github.io/thesis-check/?lang=en

The file is read in your browser only and is never uploaded. The page's security settings block outgoing connections. You can also download the files and open `index.html` offline.

## What it checks

- Figures and tables: gaps, repeated numbers, wrong order, mentions of figures that do not exist, figures never mentioned, broken cross-references
- Equations and sections: gaps, repeated numbers, mentions that do not exist. Equations need the chapter in the number, like `(3-5)`. Sections are checked only when the heading numbers are typed by hand
- References: cited but not listed, listed but not cited, gaps, entries listed twice. Supports `[1]`, `[1, 3]`, `[2-5]` and Word's automatic numbering. Author–year styles such as APA only produce "Check" results

It works with Chinese and English theses.

## Limits

- It checks whether a number exists, not whether it is the right one
- It cannot read captions or citations inside pictures, superscript citations, PDF or old .doc files
- A clean result does not mean there are no mistakes. Read through your thesis once more before you submit

## Tests

```
pip install python-docx playwright
playwright install chromium
python tests/run_tests.py
```

Every thesis in `tests` is made up. When you report a problem, paste only the sentence that was judged wrong. Please do not attach your thesis.

## Support

If it helped, you can [buy me a coffee](https://ko-fi.com/sagiriben).

## License

MIT
