# office-blood

Packages for the files of Excel and PowerPoint, written in [Blood](https://github.com/anomalyco/blood). A program reads an existing file with them, changes a part of it and keeps everything else byte for byte, or writes a new file.

| Package                        | What it does                                                                                        | State                   |
| ------------------------------ | --------------------------------------------------------------------------------------------------- | ----------------------- |
| [`opc`](packages/opc/)         | The base: the archive, its parts, their types and relations, the XML in them, and changes to a file | Complete                |
| [`xlsx-blood`](packages/xlsx/) | Workbooks: values, formulas, dates and tables, changes to them, and new workbooks                   | Reads, edits and writes |
| [`pptx-blood`](packages/pptx/) | Presentations: templates, texts, pictures, charts, notes, whole slides and new decks                | Reads, edits and writes |
| [`office-blood`](npm/)         | The two above for TypeScript, in Bun, Node, a browser and a Cloudflare Worker                       | Reads, edits and writes |

> [!WARNING]
> Blood is pre-alpha, and its compiler accepts some programs that aren't safe. These packages are tested with damaged and hostile files, also with guard pages around the memory. For files from strangers, run them as a WebAssembly module, which can't reach anything outside of its own memory. The npm package always does.

## Add it to a program

Put the packages that you use into the `package.blood` of your program, with the [release](https://github.com/MaxFabian25/office-blood/releases) that you want as the `tag`:

```text
deps: [
    Dep { name: "xlsx_blood", source: .Git { url: "https://github.com/MaxFabian25/office-blood.git", tag: "v0.1.0", path: "packages/xlsx" }, caps: [] }
    Dep { name: "pptx_blood", source: .Git { url: "https://github.com/MaxFabian25/office-blood.git", tag: "v0.1.0", path: "packages/pptx" }, caps: [] }
    Dep { name: "opc", source: .Git { url: "https://github.com/MaxFabian25/office-blood.git", tag: "v0.1.0", path: "packages/opc" }, caps: [] }
]
```

Then run `blood pkg lock`. In `package.blood` the names have an underscore, because Blood fetches no package with a hyphen in its name. None of the three can reach files, the network or anything else outside of your program, and `caps: []` says so. They are tested with the version of Blood that [workspace.blood](workspace.blood) names.

## Work on it

You need [Bun](https://bun.sh). It downloads the Blood compiler and [Zig](https://ziglang.org), which links the programs, and checks both against pinned checksums.

```bash
bun install
bun run verify
```

`verify` checks the types, runs every example in the documentation, and runs the tests. It fetches 471 public workbooks from [Apache POI](https://github.com/apache/poi) (Apache-2.0) and [calamine](https://github.com/tafia/calamine) (MIT), and 928 public decks from Apache POI, [LibreOffice](https://github.com/LibreOffice/core) (MPL-2.0), [python-pptx](https://github.com/scanny/python-pptx), [ShapeCrawler](https://github.com/ShapeCrawler/ShapeCrawler) and the [Open XML SDK](https://github.com/dotnet/Open-XML-SDK) (all MIT) at fixed commits, about 430 MB, into a cache folder outside of the checkout. They are never part of this repository, because many of them came with bug reports.

The tests of the npm package also need [Node](https://nodejs.org) 24 or newer and Google Chrome.

Linux also needs `git`, `xz` and a C compiler such as `gcc`. A Mac needs Xcode's command line tools. Nothing here builds Rust. Three tests compare with calamine through a finished program from outside of this repository. Without it, two of them are skipped, and the third reads its new workbooks only with `xlsx-blood`.

## Licence

[MIT](LICENSE)
