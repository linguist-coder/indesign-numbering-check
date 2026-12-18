# InDesign Numbering Check

An ExtendScript for Adobe InDesign that reads the numbering settings of the numbered paragraph styles and paragraphs in a document, and points to the ones that make multi-level heading numbers come out wrong (2.2.2 instead of 1.1.2, sections that start at 3.3 in chapter 3, subsections that show 1.0.1). It changes nothing in the document.

- Video: https://youtu.be/bFUbKAZK9JA
- Written guide: https://www.linguist-coder.com/2026/12/fix-indesign-heading-numbering.html

## Install

1. Download `CheckNumbering.jsx` from the [latest release](https://github.com/linguist-coder/indesign-numbering-check/releases/latest).
2. In InDesign, open the Scripts panel (Window > Utilities > Scripts).
3. Right-click the User folder and choose Reveal in Explorer (Reveal in Finder on macOS).
4. Copy the file into that folder. It appears in the Scripts panel under User.

## Use

Open the document you want to check, then double-click `CheckNumbering.jsx` in the Scripts panel. For headings that show 2.2.2 and 3.3, the alert was:

```text
Style settings (3):
Head1: the Number field contains ^# 2 times. Each of those positions shows this level's number. Change the field to "^1.^2^t" (without the quotes).
Head1: does not restart after a higher level, so numbers keep counting into the next chapter.
Head2: the Number field contains ^# 3 times. Each of those positions shows this level's number. Change the field to "^1.^2.^3^t" (without the quotes).

Numbered paragraph styles (3):
Title: list Heads, level 1, ^#[tab], restart -
Head1: list Heads, level 2, ^#.^#[tab], restart off
Head2: list Heads, level 3, ^#.^#.^#[tab], restart after level 2
```

Warnings come first, then every numbered style with its settings. The alert shows the first 20 lines. A final line says how many more there are.

What it reports:

- A Number field that repeats `^#`.
- A Number field without its own level, or with only spacing in it (an empty chapter field gave 0.1, 0.2 in my tests).
- A level 2 or level 3 style that does not restart after the level above it.
- A placeholder such as `^2` for a level that no style or paragraph in the same list uses.
- Paragraphs whose numbering differs from their style: numbering on or off, list, level, Number field, mode, start value or restart.
- Headings that skip a level within a story (a level 1 heading followed by level 3).
- A paragraph that starts with a table and gets no number.

It reads story text and the cells of top-level tables. It does not read footnotes or tables nested in cells.

Limits:

- The report also lists numbered steps, figure captions and unused styles. Check the style name before you change a restart setting.
- It does not catch every mistake. A typed 0 in a style's Number field (`^1.0.^3`) passes, and so does a subsection style in the wrong list if that list also has level 1 and level 2 styles.

## Tested with

Adobe InDesign 2026 (21.6) and 2027 (22.0) on Windows, on 47 test documents built by [tests/test_check.py](tests/test_check.py) (run through COM with pywin32). Both versions gave the same output: [tests/test-log-id2026.txt](tests/test-log-id2026.txt), [tests/test-log-id2027.txt](tests/test-log-id2027.txt). Each line starting with `shown:` lists the numbers InDesign displayed for that setup. Not tested on macOS, numbering across the documents of a book, the order of text frames that are not threaded, or lists with the option to continue numbers across stories turned off.

## Custom scripts

Need a script for your own InDesign or Illustrator task? See [Work with me](https://www.linguist-coder.com/work-with-me.html).

## License

MIT. See [LICENSE](LICENSE).
