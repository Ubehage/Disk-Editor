# DiskEditor (1.0.2)

A small, **portable** editor for Windows: it shows disks, volumes and files byte by byte, in hex and
as text, explains the partition tables and the FAT and exFAT file systems it finds, and can change bytes and
write them back.  
DiskEditor is careful by design: it opens everything read-only, writes only after you have seen and
confirmed every change, and refuses to write to the disk Windows runs from unless you allow it.

---

## Screenshots

### A GPT disk: the header explained, its checksums checked

![DiskEditor - the GPT header of a 4 TiB disk, every field named and both CRC32 values OK](./screenshot1.png)

### A FAT32 volume's boot sector

![DiskEditor - the boot sector of a FAT32 volume, with the volume's own sector numbers next to the disk's](./screenshot2.png)

### Writing: every change shown and confirmed first

![DiskEditor - the confirmation before a write, with the sector and the old and new bytes](./screenshot3.png)

---

## Features

- **Disks, volumes and files:** open a whole physical disk, a single volume (with or without a drive
  letter) or any file. Disks of several TB work, and disks with 512-byte and 4096-byte physical sectors.
- **Hex and text view:** 16 bytes a line, the sector boundaries marked, the field under the cursor
  highlighted. Unreadable sectors are shown in red instead of stopping the view.
- **Structure panel:** what the bytes under the cursor mean, field by field, with checks (signatures,
  CRCs) shown as OK or in red:
  - MBR and extended partitions, GPT header and entries (with the backup header).
  - FAT12, FAT16 and FAT32: boot sector, FSInfo, FAT entries, folder entries with long names.
  - exFAT: boot region and its checksum, FAT, allocation bitmap, up-case table, folder entry sets.
  - Double-click a field marked » to jump to what it points at (a partition, the next cluster, a file's
    data).
- **Go to:** a sector, an offset or a cluster; previous and next sector.
- **Cluster map of a file:** where a file's clusters lie on its volume and on the disk, part by part, on
  FAT, exFAT and NTFS volumes. Double-click a line marked » to see its data.
- **Find:** hex bytes, text (ANSI or UTF-16, any language) with or without matching case, forward and
  backward, with progress and Esc to stop. F3 finds the next match.
- **Copy and save:** copy a selection as hex or as text, or save a selection or a range of sectors to a
  file (large ranges with progress; unreadable sectors are saved as zeros and reported).
- **Editing:** in Write mode, type hex digits or text into the view, or fill a selection with a byte
  pattern. Changes stay in memory, marked in the view, with undo and redo, until you write them.
- **Portable:** No installation required. Preferences are saved in the Windows registry for your
  convenience, but no other changes are made to your PC.

---

## Usage

1. **Start DiskEditor.** Disks and volumes need administrator rights: click **Restart as administrator**
   if it asks. Files can be opened without.
2. **Click Open...** and choose a disk, a volume, a file, or a file's cluster map. What the running Windows
   uses is marked **Windows**.
3. **Move around** with the mouse, the arrow keys, Page Up/Down, Home/End and the scroll bar, or with
   **Go to**. The Structure panel follows the cursor.
4. **To change bytes,** tick **Write mode**, type in the hex or the text part (Tab switches between
   them), or right-click a selection and choose **Fill selection...**.
5. **Press Ctrl+S to write.** DiskEditor lists every changed run of bytes with its sector, the old and the
   new bytes. Enter writes, Esc keeps the changes in memory.

### Keys

```
Ctrl+F        Find               F3 / Shift+F3   Next / previous match
Ctrl+C        Copy the selection Ctrl+Shift+S    Save window (selection or sectors to a file)
Ctrl+Z        Undo               Ctrl+Y          Redo
Ctrl+S        Write the changes  Esc             Stop a search or a save
```

---

## Writing: what DiskEditor does to keep your data safe

- **Read-only until you ask.** Write mode is off at every start and is never saved. Disks, volumes and
  files are opened read-only; only a confirmed write opens one for writing, and only for that write.
- **Every write is shown and confirmed:** the disk, volume or file, each sector, and the old and new bytes.
  "Do not ask again" skips that question until DiskEditor is closed, after a warning of its own.
- **Only what you changed is written.** If something else changed one of your bytes on the disk in the
  meantime, nothing is written. Other bytes of the sector are taken as they are on the disk now.
- **Volumes are locked first.** A write inside a volume locks it, so Windows and other programs cannot use
  it while the sectors change. If files are open on it, DiskEditor asks before it dismounts the volume
  (programs with files open on it lose them); otherwise it writes nothing.
- **Every sector is read back** after writing and compared.
- **The Windows disk is protected.** A disk that holds the running Windows is never written, unless you
  choose **Open... > Allow writing to the Windows disk**. That setting shows a warning first, lasts until
  DiskEditor is closed, and every write to that disk is confirmed, even after "Do not ask again". A volume
  Windows is using (such as C:) cannot be locked: DiskEditor then asks whether to write without a lock.
  Windows itself still refuses most writes inside a mounted file system (all but its boot sectors).

**A write cannot be undone.** A wrong byte in a partition table or a file system can make a disk, or
Windows, unusable. Save the sectors to a file before you change them (Ctrl+Shift+S).

---

## Notes

- Windows 10 and 11 only.
- NTFS structures are not explained (an NTFS volume can still be viewed, edited and mapped).
- 4Kn disks (4096-byte logical sectors) should work but have not been tested: none was available.
- Tested on Windows 10 (in a virtual machine for everything that writes).

---

## Recent changes

(1.0.2):
- Keeps Windows' common controls library loaded until DiskEditor has closed, so that closing cannot crash it.

(1.0.1):
- The question windows (write confirmations and warnings) now show DiskEditor's icon instead of the default one.

(1.0.0):
- First release.

---

## License

[MIT License](LICENSE)  
Copyright © Ubehage

---

## Credits

Created by Ubehage  
[GitHub Profile](https://github.com/Ubehage)
