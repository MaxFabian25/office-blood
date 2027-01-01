# Goals and design principles

## Goals

**office-blood becomes the leading open source project for its function:** reading, changing and writing Excel and PowerPoint files in Blood.

A damaged file or a wrong result is repaired first. After that, the higher goal goes first.

1. **Somebody else can use it.** Proof: a project outside this account names one of the packages.
2. **Real programs run on it.** Proof: the programs that name one of them.

## Design principles

1. **What a change doesn't touch stays byte for byte.** A change that would lose or break something is refused. We give up some changes.
2. **TypeScript gets the packages on the same day as Blood.** We give up an earlier release for Blood.
3. **It uses what Blood's own team ships.** We give up control of that part.
