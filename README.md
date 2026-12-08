# DVI Defect Trace Back

Given a `VISUAL_ID`, finds the defects recorded at operation 1003 (`DR_CODE` = `MI*`) and crops the same
coordinates from the DVI images of every other operation (7597, 7664, 7665, 7666, 7667), so you can see
where in the flow a defect first appears.

## Usage
1. `pip install -r requirements.txt`
2. Set `VISUAL_ID` at the top of `defect_traceback.py` (or pass it as an argument).
3. `python defect_traceback.py` (or `python defect_traceback.py D6EB055800012`)

Output: `Defect_TraceBack_<visual_id>.html` (self-contained). Columns: 1003 first, then newest to oldest.

## Requirements
- Windows login with access to `ATD.ARIES` and the `\\ATDFILE1\DFM_IMAGE` share.
- SQLPathFinder installed at `~\My Programs\SQLPathFinder3` (its Oracle client and TNS config are used).
- Images are copied to a local `image_cache/` first; the share is never modified.

## Options
`--lot`, `--format xlsx`, `--box-px 400`, `--um-per-px 10`, `--flip-x`, `--flip-y`, `--ops`, `--input file.csv|xlsx`, `--sql file.txt`.

Coordinates are assumed to be microns from the image centre, +Y up, 10 um/pixel.
Component-level defects without a measurement position (e.g. MI04) use the component nominal X/Y.

## Products with a rotated 1003 image
For some products (e.g. the `574AAH6V *` and `574AAF6V *` families) the 1003 image is rotated 90 deg clockwise
relative to the other operations (1003 is portrait, the others landscape; checked on DVI002/004/005). The tool
detects this automatically from the image sizes and then:
- converts the 1003 coordinates for the other operations with `(X', Y') = (-Y, X)`, and
- rotates the 1003 crop 90 deg counter-clockwise so every column has the same orientation.

`ROTATED_1003_PRODUCTS` near the top of `defect_traceback.py` can force the rotation for named products
(matching ignores case and extra spaces). Do not use `--flip-x` / `--flip-y` to compensate.
Operations without data for a unit (e.g. 7597, 7667) show "no data".
