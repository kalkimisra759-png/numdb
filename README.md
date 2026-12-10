# numdb

Arranged mobile number database built from "91. Mobile Number Database Part 1".

## Contents

- **15,271,963 unique records** (de-duplicated, serial-numbered)
- Columns: `S.No, Mobile Number, Name, City, State/Circle, Pincode, Address, Email, Operator, Connection Type, Source File`
- Sources: 334 files, 110,976,436 raw rows
- Removed: 84.9M bare number ranges, 10.08M duplicates, 711K invalid numbers
- Missing fields merged from same-person records (phone/email matches)

## Files

The full Excel workbook (**Mobile_Database_Arranged.xlsx**, 822 MB, 15 sheets)
is attached to the [Releases](../../releases) page, because GitHub rejects files
larger than 100 MB in the repository tree.

- `Removed_Summary_Per_File.csv` - per-source-file breakdown (kept / duplicates / bare ranges / invalid)
- `*.py` - the processing pipeline used to build the dataset
