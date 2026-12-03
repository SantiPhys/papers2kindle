# To Do

Fix the following issues:
- [ ] Some hyperlinks (like references) in PDFs are not preserved in DOCX conversion

## Future: jailbreak kindle + auto collections

Programmatic Kindle collections require a jailbroken device.
The tags are already embedded in every AZW3 file — they'll be ready when you are.

Steps (when ready):
1. Jailbreak the Kindle (follow MobileRead guides for your firmware version)
2. Install KUAL, Python, and [LibrarianSync](https://github.com/barsanuphe/librariansync)
3. Use the Calibre Kindle Collections plugin to generate `collections.json` from the embedded tags
4. Run LibrarianSync on the Kindle to apply collections
