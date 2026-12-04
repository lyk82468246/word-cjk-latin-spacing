# Word CJK–Latin Spacing Normalizer

A small Microsoft Word VBA module that removes **actual whitespace characters between CJK Han characters and Latin letters/digits**, while keeping spaces inside Western text intact.

本项目用于清理 Word 文档中汉字与拉丁字母、阿拉伯数字之间实际存在的空白字符。它不会删除英文单词之间、英文与数字之间的空格，也会保护常见的段首多级标题编号空格。

## Examples

| Before | After |
| --- | --- |
| `采用 Python 3.12 实现` | `采用Python 3.12实现` |
| `使用 Visual Studio 2022 开发` | `使用Visual Studio 2022开发` |
| `支持 Windows 和 Linux 系统` | `支持Windows和Linux系统` |
| `共有 128 个计算单元` | `共有128个计算单元` |
| `2.13 情况说明` | `2.13 情况说明` (preserved) |
| `4.5.1 实施细节` | `4.5.1 实施细节` (preserved) |

## Included macros

- `NormalizeCjkLatinSpacingV2` — process the active document.
- `InspectSelectedUnicode` — show the Unicode code units in the selected text (up to 50 characters), useful for diagnosing visually similar spaces.

## Installation

1. Make a backup copy of the document before running a bulk edit.
2. In Word, press `Alt+F11` to open the VBA editor.
3. Choose **File → Import File...** and select `CjkLatinSpacingTools.bas`.
4. Return to Word and press `Alt+F8`.
5. Run `NormalizeCjkLatinSpacingV2`.

The module source is ASCII-only to avoid code-page corruption of Chinese comments or string literals in the VBA editor. The macro reads document text through VBA's Unicode-aware string functions.

## Rules

- Removes a whitespace run only when its immediate non-whitespace neighbors are one CJK Han character and one supported Latin letter/digit, in either order.
- Keeps whitespace between Latin letters and digits, e.g. `Python 3.12` and `Visual Studio 2022`.
- Preserves the first whitespace after a leading dotted numeric label, e.g. `2.13 Title` and `4.5.1 Title`.
- For a single-level number such as `1 Introduction`, the gap is protected when the paragraph has a non-body outline level (a Word heading level).
- Recognizes these whitespace code points: U+0020, U+00A0, U+2000–U+200B, U+202F, U+205F, U+3000, and U+FEFF.

## Scope and limitations

- The macro processes paragraphs in the active document's main story, including ordinary document paragraphs and table paragraphs. Headers, footers, footnotes, endnotes, and text boxes are not explicitly traversed.
- CJK recognition currently targets Han ideographs (including the common CJK Unified Ideographs and Extension A ranges). Japanese kana and Korean Hangul are not included.
- Western recognition targets ASCII digits/letters and selected Latin-1 / Latin Extended ranges. Greek and Cyrillic are not included.
- A paragraph beginning with a dotted numeric prefix such as `2.13 ...` is treated as a heading-like line for the purpose of preserving the following gap. This is a heuristic; a body paragraph beginning with a dotted decimal may therefore also retain that gap.
- Tabs are not treated as removable whitespace between CJK and Latin characters.
- This edits document text. Always test on a copy first; use Word's Undo command if the result is not what you intended.

## License

No license has been selected yet. Unless a license is added, public visibility on GitHub does not by itself grant permission to reuse, modify, or redistribute the code.
