# content - historical

These files generated versions v1.0 to v1.3 of the risk register workbook.

**They are superseded.** As of 18 December 2026 the workbook itself is the
source of truth and is edited directly in Excel. Nothing added to the workbook
by hand since v1.3 is reflected here, and these files are not updated when the
workbook changes.

They are kept because they are the record of how the register was first built,
including the scoring decisions behind every original entry.

Do not run `build_register.py` against the existing workbook. It replaces the
workbook from these files rather than modifying it, which would revert every
manual edit made since v1.3. The script refuses unless passed `--force`.
