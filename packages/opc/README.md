# opc

Reads and changes the files of Office: `.xlsx`, `.pptx`, `.docx` and their relatives. Such a file is a ZIP archive of parts, most of them XML, with a list of their types and relations between them. The standard calls this the Open Packaging Conventions.

This package knows nothing about cells or slides. It is the base for packages that do.

```blood
/// The names of the sheets of a workbook, in their order.
fn sheet_names(move file: Vec<u8>) -> Vec<str> fails { opc.Refused } {
    let package = opc.Package.open(move file, opc.Limits {})?
    let spaces = opc.Spaces.new()
    let main = spaces.add("http://schemas.openxmlformats.org/spreadsheetml/2006/main")
    let cursor = package.cursor(package.main_part()?, spaces)?
    let names: Vec<str> = []
    loop {
        match cursor.next()? {
            .Open { space, .. } => if space == main && cursor.name_is("sheet") { names.push(cursor.attribute("name") ?? "") },
            .Text { .. } | .Close { .. } => {},
            .End => return names,
        }
    }
}
```

## What it gives you

| Task                        | Start with                                                                                           |
| --------------------------- | ---------------------------------------------------------------------------------------------------- |
| Open and check a file       | `Package.open`, with `Limits`                                                                        |
| Find a part                 | `Package.main_part`, `Package.relations`, `Package.parts`, `Package.content_type`                    |
| Read a part                 | `Package.bytes` for all of it, `Package.xml` for its text in UTF-8, `Package.cursor` for its tags    |
| Find your way in a part     | `Package.tree` or `Change.tree`, then `Tree.child`, `Tree.follow`, `Tree.attribute` and `Tree.text`  |
| Change some of its XML      | `Cuts.new`, then `remove`, `append`, `replace` and `set_attribute`, and `Cuts.apply` for the result  |
| Change a file               | `Change.of`, then `replace`, `add`, `remove`, `relate`, `relate_once`, `unrelate` and `finish`       |
| Take away many at once      | `Change.remove_all` and `Change.unrelate_all`                                                        |
| Say what you changed        | `Change.finish_with_names`, which gives the file and the names of the parts that are different in it |
| Copy a part                 | `Change.free_name`, `packed`, `content_type`, `add_packed` and `copy_relations`                      |
| Take one from another file  | The same, with `take_relations` in place of `copy_relations`                                         |
| Give a part another type    | `Change.retype`, as when a template becomes a presentation                                           |
| Read what you changed       | `Change.bytes`, `Change.xml`, `Change.relations`, and `Change.before` for the old file               |
| Write a new one             | `Change.fresh` or `Change.fresh_within`, and then the same                                           |
| Reserve room for later      | `Change.reserve` and `most_packed`                                                                   |
| Write a long part in pieces | `Packer`                                                                                             |
| Put a text into XML         | `escape_text`, `push_text` and `escape_attribute`                                                    |

Every public function has a comment with an example. `blood show opc.Package.open` prints one.

## What you can rely on

- **What you don't change stays the same, byte for byte.** That goes for each record with its headers, the order of the parts, and the comment of the archive. A change that changes nothing gives back the same file.
- **The lists stay right.** When you add, relate or remove a part, the package writes the list of types and the relations itself, and leaves the rest of both as it was.
- **The same input gives the same bytes** on every processor and in WebAssembly. New parts are dated 1 January 1980, and the packer is part of this package.
- **A file is never repaired silently.** What can't be read is refused with a sentence that names the part and the place, such as `xl/workbook.xml is damaged at byte 118: </row> closes <c>.` A relation that leads nowhere is refused only when you follow it, because Office opens such files. Line ends, spaces and zeros behind the end of the archive do no harm, up to 65,535 bytes together with the comment, and they stay. A comment that hides the end of a second archive is refused, because other programs would read that one. An entry whose name no part can have, such as `xl//a.bin`, is no part and stays as it is. The file is refused when another program could read that entry in place of a part or a list of relations, as LibreOffice reads `xl//a.xml` for `xl/a.xml`. It is refused too when the name has a control character, goes back a folder with `..` or isn't in UTF-8.
- **Both forms of the standard are one.** Ask for the transitional name of a namespace or a relation, and the strict one is found too. XML that you write yourself needs the names of the form that the file uses, which `Package.is_strict` tells you. The XML can be in UTF-8, UTF-16 or ISO-8859-1.

## Limits

`Limits` has a value for each of these, and `Limits.worker` has smaller ones for a host with 128 MB.

| Limit                                                             | Default   |
| ----------------------------------------------------------------- | --------- |
| The file                                                          | 512 MB    |
| One part, unpacked                                                | 1 GB      |
| All parts, unpacked                                               | 2 GB      |
| All XML parts, unpacked                                           | 2 GB      |
| All lists of relations, unpacked                                  | 2 GB      |
| One list of types or relations                                    | 32 MB     |
| Relations of one part                                             | 250,000   |
| One tag or text                                                   | 16 MB     |
| Parts                                                             | 65,534    |
| Elements inside each other                                        | 256       |
| Elements and attributes of one `Tree`                             | 2 million |
| The lists that `Change.copy_relations` made, packed, all together | 64 MB     |

The type of a part, the kind of a relation and its ID can each have 255 bytes, because one of them can count for thousands of parts. RFC 6838 gives a type no more, and the longest one in 1,418 public files has 84. The longest kind has 92, and the longest ID 79.

Every limit in `Limits` is checked when a change is made, not only when opening a file. A call that would take the finished file past a reader limit (parts, file size, unpacked bytes, XML bytes, total relation bytes, list size, relation count, or tag length) is refused immediately and leaves the change untouched, so whatever `Change.finish` returns opens again under the same limits.

Files above 4 GB, archives in several pieces, and files with a password are refused. So is a DOCTYPE, which Office refuses too.

Besides the packed bytes of its part, a `Cursor` holds one tag or text at a time, up to 1 MB of names, and less than 1 MB for itself, whatever the length of the part. The checksum of a part is known only at its end. So don't act on what a cursor gave before `Step.End`, or read the part with `Package.bytes`, which checks it first.
