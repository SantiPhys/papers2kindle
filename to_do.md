# List of things to do


## Plan how to organize the files in kindle, and what programs to use

I have sent one of the azw3 files to my kindle using the calibre program (sending by email), and it worked! I added the same credentials to the .env folder. However, two caveats:

- Apparently, if I don't convert the files to epub before sending, it doesn't work (at least from the Calibre GUI). I need you to check if this is true also for the CLI, and, if so, add the conversion to epub (instead of to azw3) before sending the files to kindle.
- Also, as it stands now the papers in kindle are not organized by collection. I need you to check how to do this programmatically with the tags (you mentioned a plugin before?).

Please plan how to do this, and how to do a test sending of a paper to kindle, and then implement it (I will check if it worked from my kindle).

## Avoid re-sending papers I hav already sent to kindle


## Future: jailbreak kindle + LibrarianSync

Programmatic collections require a jailbroken Kindle. Steps (when ready):
1. Jailbreak the device (follow MobileRead guides for your firmware)
2. Install KUAL, Python, and LibrarianSync
3. Use the Calibre Kindle Collections plugin to generate collections.json from tags
4. Run LibrarianSync on the Kindle to apply collections

The tags are already embedded in every AZW3 file — they'll be ready when you are.