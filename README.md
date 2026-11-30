# VBA MalDoc tools

Small VBA macros for pulling information out of malicious Office documents
during triage.

## `Link_finder.vb`

Enumerates every `InlineShape` in the active Word document and prints each
one's link target to the Immediate window — `SourceFullName`, `SourcePath`
and link `Type`. Useful for spotting remote-template injection and linked-OLE
loaders, where the malicious payload is referenced rather than embedded.

### Running it

1. Open the suspect document **in an isolated VM, with macros disabled and
   the network blocked.**
2. `Alt+F11` to open the VBA editor, then `Ctrl+G` for the Immediate window.
3. Paste the contents of `Link_finder.vb` into a module and run
   `Link_Finder`.
4. Link targets print to the Immediate window.

The macro only reads shape metadata — it does not execute document macros.
Opening the document at all is the risky step, which is why step 1 matters.

## Caveats

Written for the Word object model and tested on Office for Windows. It walks
`InlineShapes` only, so floating shapes in the `Shapes` collection are not
covered. For bulk or safer static triage, `oletools` (`oleobj`, `olevba`) is
the better instrument; these macros are for when you are already inside the
document.

## License

MIT — see [LICENSE](LICENSE).
