# TRSToolGui

A front end for Lawrence Kesteloot's [trs80-tool](https://www.my-trs-80.com/tool/), in the spirit of Matthew Reed's TRSTools.

Open a TRS-80 disk image (DMK, JV1, JV3, DSK, HFE, IMD, SCP, HDV, gzipped or not) and work with it the way TRSTools did: list, view, extract, add, delete and rename files, change attributes, passwords, the disk name and the date, and create new floppy and hard disk images. trs80-tool does all the disk work; TRSToolGui asks it for everything as data (`disk --json`), so each trs80-tool update flows straight through. At startup the GUI asks trs80-tool what it can do (`help --json`) and greys out anything that version can't do. One trs80-tool is kept running in the background, so nothing waits on a program start.

It also exposes trs80-tool features TRSTools never had: a sector map, a granule map, signs of copy protection, imaging artifacts, check and repair, trim, format, hard disk partitions, boot in the emulator, disassembly and assembly. It adds two things of its own, both read-only and both reading the DMK file directly: an analysis of the image (the DOS, model and version from the disk's own bytes, copy-protection signs, damage versus imaging artifacts, and tail tracks), and a hexadecimal listing of chosen tracks (Disk > Track hex dump), sector by sector with the IDAM table decoded, for reading or for handing to something that will not take a `.dmk`.

**TRSToolGui 1.23 needs trs80-tool 5.1.0 or later.** With trs80-tool 5.2.0 it also changes and creates Montezuma Micro CP/M disks, lets you name the layout of a CP/M disk, opens gzipped images, and maps hard disk partitions. With trs80-tool 5.3.0 it copies files straight from one image to another (Disk > Import from another image), and a file that cannot be added no longer stops the rest of a multi-file add. With trs80-tool 5.5.0 it lists the files KILL left behind on a disk (View > Show deleted files), says for each whether its data is still there, views and extracts the ones that are recoverable, and puts them back on the disk (Edit > Unkill). With trs80-tool 5.6.0 it changes NEWDOS 2.1, NEWDOS 3.0 and NEWDOS+ 2.1 disks as well, and disassembles relocatable driver modules such as ULC on TRSDOS 2.8. With trs80-tool 5.7.0 it changes TRSDOS 2.3B, VTOS 3.0 and 4.0, DOSPLUS 4.0, DOSPLUS IV, NEWDOS+ 2.2, NEWDOS/86, NEWDOS/90, DoubleDOS, MultiDOS 2.10 through 6.20, Esoteric and RAPIDOS disks too, offers in File Properties only the attributes trs80-tool changes on the open disk, has trs80-tool convert text files on the way out, shows CP/M Plus date stamps, and makes double-density LDOS 5.3 data disks for the Model I. With trs80-tool 5.8.0 Tools > Assemble has an EDTASM mode for source from EDTASM, EDAS, MRAS and Zeus, Disk properties says whether a disk is a system disk or a data disk and which model it is for, and Lobo MAX-80 and Genie III CP/M disks open. With trs80-tool 5.9.0 it changes TRSDOS 2.3A and 3.0, UltraDOS 4.1 and 4.2, Z'DOS, MultiDOS II and NEWDOS/80 3.0 disks, Super Utility+ data disks, and disks that boot SuperMOVE, the File Transfer Utility or ZIPCOPY, and Disk properties names what such a disk boots. With trs80-tool 5.10.0 it opens and changes MyDOS/80's MNFS disks, folders included (Disk > New folder, Disk > Remove an empty folder), and changes disks made by FFORMAT. With trs80-tool 5.11.0 it writes a file straight to a disk's sectors (Disk > Place a file on raw sectors: a boot loader on cylinder 0, for example), changes SuperDOS 1.3 disks and NEWDOS/80 1.0 disks in DoubleZap's double-density layout, and opens copy-protected JV3 images. With trs80-tool 5.12.0 it assembles source saved by Zeus in its own format (Tools > Assemble) and shows such a file as text in the viewer, and changes DOS500 1.3 disks and more MultiDOS, DOSPLUS, NEWDOS/80, Lifeboat CP/M and TRSDOS 2.x data disks. With trs80-tool 5.13.0 it opens Xenix and TRSDOS-II hard disk images, Xenix file-system floppies and HxC MFM floppy images (all read only), changes Percom MicroDOS disks for the Model I, and Disk properties says what each model's ROM finds in the boot sectors. With trs80-tool 5.14.0 it converts the line ends of a text file (Tools > Line ends of a text file), writes BASIC and assembler source as .txt files (Tools > Convert file(s)), and shows Zeus source files that end with leftover memory. With trs80-tool 5.15.0 it changes files on DOSPLUS 3 and NEWDOS/80 hard disk partitions and copies files byte for byte with `--raw`. With trs80-tool 5.16.1 it changes files on MultiDOS hard disk partitions, opens Memory Merchant Shuffleboard CP/M disks and DMK images from old 64-bit versions of cw2dmk, and reads many more cassette recordings. With trs80-tool 6.0.0 it makes LDOS 5.3 and LS-DOS 6.3 hard disk images that boot (File > New hard disk image), boots hard disk images in the emulator from the partition you pick, and lets trs80-tool choose the TRS-80 model from the disk. With trs80-tool 6.1.0 it opens MMSFORTH disks, showing each block as a file, and the Model III's PFS:File and PFS:Report disks, and opens and changes CP/M disks from LNW Research, the Osborne 1, the TeleVideo 802 and the double-density Zenith H89, and Montezuma Micro's with 1024-byte sectors. With trs80-tool 6.2.0 it opens ARC archives, LBR libraries and squeezed files like a disk (read only, also straight from the disk they are a file of), shows a CMD program's load map in File Properties, and opens and changes NEWDOS/80 hard disk partitions that cover several heads.

Properties works on several selected files at once: Ctrl+A, right-click, Properties changes the protection level or the Invisible and System attributes of every file in one step.

From version 1.17, opening DIR/SYS shows the directory decoded: the GAT, the HIT and every directory entry in hex, each field in its own colour, with a line under it in the same colour saying what the field holds, read by the rules of the disk's own DOS. The file list has a Password column. A file with no password reads (none); a protected file shows its passwords labelled A= (access) and U= (update): A/U=KEY when the two are the same, A=KEY/U=KEY when they differ. A TRS-80 directory keeps only a number worked out from a password, so the string shown is one that works out to the same number, a letter then letters or digits as every TRS-80 password is, one the DOS accepts though perhaps not the one first typed. When the value works out from a password the community knows, that real password is shown instead. File Properties shows the same.

From version 1.23, the file viewer has a Document view for word processor documents, which shows the text with the formatting the file holds (bold, underline, italics, double width, superscripts and subscripts, centering, margins, indents, line spacing, tab stops and page breaks). Copy from it and paste into Word and the formatting comes along, and Save as writes RTF. It reads SuperSCRIPSIT, SCRIPSIT Pro, Scripsit (with SuperScript's print codes), LeScript 1 and 2, Zorlof, Lazy Writer, NewScript, Allwrite and Electric Pencil (with Pencil-Plus format codes). Headers and footers are shown under a label where the file defines them, and footnotes are numbered at the end. The reading is TRSToolGui's own and does not depend on trs80-tool. On Linux and the Mac the view shows bold, italics, underline and strike-through only.

Also from version 1.23, the Sector map has an Edit sector button. The selected 256-byte sector opens as a hex dump, and Write to disk has trs80-tool put the changed bytes back on that one sector with a correct CRC, keeping its place, density and address mark; the floppy is then read again to check the sector and to see that nothing else changed. Sectors with a CRC error, missing sectors, sectors of another size, sectors numbered outside their track's usual numbers and anything trs80-tool names as a sign of copy protection are not offered for editing, because a write there could hide damage or undo the protection. It needs trs80-tool 5.11.0 or later.

From version 1.8.3 more than one image can be open at once, each in its own window: each new window opens down and to the right of the one in front and is kept inside the visible part of the screen, every window names its image in its title bar, and a Window menu lists the open images with the one in front marked. File > Open in a new window opens one without disturbing the window you are in, and opening an image that is already open brings its window forward rather than reading it twice.

TRSToolGui runs on Windows, on Linux (x64) from version 1.3, and on the Mac from version 1.4. The Mac version is new: it was built on Windows without a Mac to try it on, so reports from Mac users are wanted.

From version 1.20 cassette images open too: a .cas or .wav file lists its programs with their speed, their names on the tape and, on a WAV file, where each one starts; a SYSTEM program with a bad checksum is marked. The programs can be viewed, extracted, converted, run in the emulator and copied onto a disk image. Version 1.21 adds a waveform view of a WAV cassette (Tape > Waveform), a Good, BAD or Doubtful verdict on every tape program, a comparison of the copies of a program on one WAV, and, with trs80-tool 5.16.0 or later, a mark at each bit that could not be read. Spanish joins French in Preferences > Language.

From version 1.6 the program's own menus, buttons and dialogs can be French: Preferences has a Language list, and the choice takes effect the next time the program starts. The disk analysis reports, whatever trs80-tool itself prints, the manual and the changelog stay English. Version 1.20 adds Spanish, Dutch and Italian. All four are first translations and have not been through a reviewer who knows both the language and TRS-80 floppies, so a word that reads wrongly is worth [an issue](../../issues).

## Download

Get the zip for your system from [Releases](../../releases).

**Windows:** `TRSToolGui.zip` holds:

| Folder | What |
|---|---|
| `With .NET 10 installed\TRSToolGui.exe` | Small. Needs the [.NET 10 Desktop Runtime](https://dotnet.microsoft.com/download/dotnet/10.0). |
| `No .NET needed\TRSToolGui.exe` | Self-contained, runs on Windows 10 and later. |
| `Source\` | This repository's source. |

**Linux (x64):** `TRSToolGui-linux-x64.zip` holds one self-contained file, `TRSToolGui`, with the license and the manual. Make it runnable once with `chmod +x TRSToolGui`, then run `./TRSToolGui`. It needs GTK 3, which desktop Linux has.

**Mac:** `TRSToolGui-macos-arm64.zip` is for a Mac with Apple Silicon (M1 and later), `TRSToolGui-macos-x64.zip` for a Mac with an Intel processor. Each holds `TRSToolGui.app`, the license and the manual. It needs macOS 14 or later. Unzip it and drag `TRSToolGui.app` to Applications before you start it. The app is not signed with an Apple developer certificate, so the first start is refused: open System Settings > Privacy & Security and click Open Anyway, or run `xattr -dr com.apple.quarantine /Applications/TRSToolGui.app` in Terminal. A trs80-tool downloaded with a browser needs `xattr -d com.apple.quarantine trs80-tool` once.

**trs80-tool is not included.** Download the one for your system from <https://www.my-trs-80.com/tool/>. On Windows, TRSToolGui asks on first start where it is and remembers the answer in `TRSToolGui.cfg` next to `TRSToolGui.exe`. On Linux it looks beside itself and on the PATH first, and keeps its settings in `~/.config/TRSToolGui/TRSToolGui.cfg`. On a Mac it looks in the folder `TRSToolGui.app` is in, on the PATH, and in `/opt/homebrew/bin` and `/usr/local/bin`, and keeps its settings in `~/Library/Application Support/TRSToolGui/TRSToolGui.cfg`.

See `Help\Manual.txt` for every menu and window (its last two sections say what differs on Linux and on the Mac), and `Help\Changelog.txt` for what changed.

## Reporting problems

Report anything that fails, gives a wrong result or looks wrong as an issue at <https://github.com/jdmba/TRSToolGui/issues>, one problem per issue. The form there asks for the two versions (Help > About shows them), your system, the steps, and the text of any error. Every report is read, and fixes are listed in `Help\Changelog.txt` with the number of the issue. If you can't tell whether the fault is in TRSToolGui or in trs80-tool, report it here.

## Building

Needs the .NET 10 SDK. Everything builds on Windows.

```
dotnet build TRSToolGui.vbproj -c Release
dotnet publish Eto\TRSToolGui.Eto.vbproj -c Release
dotnet publish Eto\TRSToolGui.Eto.vbproj -c Release -r osx-arm64
dotnet publish Eto\TRSToolGui.Eto.vbproj -c Release -r osx-x64
```

The second line makes the Linux program; the last two make `TRSToolGui.app` for the two kinds of Mac. `release.bat` builds the two Windows executables, the Linux one, the two Mac apps, and the four download zips. The Mac zips are written by `unixzip.ps1`, which keeps the Unix permission that lets the program inside `TRSToolGui.app` run; a zip made the Windows way loses it.

The source is in three projects. `Core\TRSToolGui.Core.vbproj` is everything that is not a window: the trs80-tool adapter, the disk model, the DMK and assembler-source analysis, the settings, and the few things that differ between operating systems. It targets plain `net10.0`, references no window toolkit, and builds and runs on Windows, Linux and macOS. `TRSToolGui.vbproj` is the Windows Forms program. `Eto\TRSToolGui.Eto.vbproj` is the Linux and Mac program: the same windows written for [Eto.Forms](https://github.com/picoe/Eto), built with its GTK platform for Linux and its Mac platform for macOS. NuGet supplies both. Both programs reference Core.

## License

MIT; see [Help/License.txt](Help/License.txt). TRSToolGui is by Ira Goldklang and Claude AI.

trs80-tool is © Lawrence Kesteloot, MIT License. TRSTools is © 2009–2021 Matthew Reed; TRSToolGui is modelled on it, and the PDRIVE line of its DMK analysis is converted from his source (see the License).
