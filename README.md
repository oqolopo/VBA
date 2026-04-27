# VBA

## XLOOKUP user-defined function for older Microsoft Excel versions

This repository includes `XLOOKUP_UDF`, a VBA implementation you can add to older Excel versions that do not have native `XLOOKUP`.

### Install

1. Open Excel and press `ALT + F11` to open the VBA editor.
2. In your workbook, choose **Insert → Module**.
3. Paste the contents of `XLOOKUP.bas` into the module.
4. Save as a macro-enabled workbook (`.xlsm`).

### Usage

```vb
=XLOOKUP_UDF(lookup_value, lookup_array, return_array, [if_not_found], [match_mode], [search_mode])
```

### Arguments

- `lookup_value`: Value to find.
- `lookup_array`: One-dimensional range to search.
- `return_array`: One-dimensional range returning the result.
- `if_not_found` *(optional)*: Value to return when no match is found. Default is `#N/A`.
- `match_mode` *(optional)*:
  - `0` = exact match (default)
  - `-1` = exact match or next smaller item
  - `1` = exact match or next larger item
  - `2` = wildcard match (`*` and `?`)
- `search_mode` *(optional)*:
  - `1` = search first-to-last (default)
  - `-1` = search last-to-first

### Examples

Exact match:

```vb
=XLOOKUP_UDF(A2, $D$2:$D$20, $E$2:$E$20, "Not found")
```

Reverse search (last matching record):

```vb
=XLOOKUP_UDF(A2, $D$2:$D$20, $E$2:$E$20, "Not found", 0, -1)
```

Wildcard search:

```vb
=XLOOKUP_UDF("AB*", $D$2:$D$20, $E$2:$E$20, "Not found", 2)
```
