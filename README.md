# DVI Defect Trace Back

Given a `VISUAL_ID`, finds the defects recorded at operation 1003 (`DR_CODE` = `MI*`) and crops the same
coordinates from the DVI images of every other operation (7597, 7664, 7665, 7666, 7667), so you can see
where in the flow a defect first appears.

Internal use only. Created and maintained by **Kuo, Chun-Te Daniel** (<chun-te.daniel.kuo@intel.com>).
Questions, bug reports and new product requests: contact the author. The author is also credited in the footer of every report.

## Usage
1. `pip install -r requirements.txt`
2. Set `VISUAL_ID` at the top of `defect_traceback.py` (or pass it as an argument).
3. `python defect_traceback.py` (or `python defect_traceback.py D6EB055800012`)

Output: `Defect_TraceBack_<visual_id>.html` (self-contained). Columns: 1003 first, then newest to oldest.
Rows: each 1003 defect is a block of sub-rows, one per image frame (`FRAME1`, `FRAME6`, ..., then `COLOR`), so the same
frame lines up across all operations. A cell is "–" when an operation has no such image. Every defect-specific image
(e.g. `FRAME6_SI-LGA-B-MI05-CONT-00` at 1003, `FRAME6_PP-LGA-B-MI95-CONT-00` at 7666) is cropped at the 1003
coordinates and labelled with its frame name; several images of the same frame stack in the cell. Images whose size
differs from that operation's main image are skipped (WARN in the log). Those operations have no positions of their
own, so a crop only shows a defect if it is at the 1003 spot. The `xlsx` format has only the main image per operation.

## Requirements
- Windows login with access to `ATD.ARIES` and the `\\ATDFILE1\DFM_IMAGE` share (an expired Windows password gives ORA-01017 / WinError 1330).
- SQLPathFinder installed at `~\My Programs\SQLPathFinder3` (its Oracle client and TNS config are used).
- Images (including the 1003 defect images) are copied to a local `image_cache/` first; the share is never modified. If the share is unreachable, an already cached copy is used.

## Options
`--lot`, `--format xlsx`, `--box-px 400`, `--um-per-px 10`, `--flip-x`, `--flip-y`, `--ops`, `--input file.csv|xlsx`, `--sql file.txt`.

Coordinates are microns from the image centre, +Y up. The 1003 image scale (um/pixel) is fitted automatically from
the defect boxes (`AREA_LEFT/TOP/RIGHT/BOTTOM` centre vs `M_POSITION_X/Y`) when there are at least 3 well-spread
points (e.g. 9.955 um/px for the 8299x11867 `574AAx6V` image; about 10.0 for the others); otherwise `--um-per-px`
(default 10) is used. The fitted value is printed in the log. Use `--no-calibrate` to disable the fit.
The other operations carry no defect boxes, so they always use `--um-per-px`.
Component-level defects without a measurement position (e.g. MI04) use the component nominal X/Y.

## Products with a rotated 1003 image
For some products (e.g. the `574AAH6V *` and `574AAF6V *` families) the 1003 image is rotated 90 deg clockwise
relative to the other operations (1003 is portrait, the others landscape; checked on DVI002/004/005). The tool
detects this automatically from the image sizes and then:
- converts the 1003 coordinates for the other operations with `(X', Y') = (-Y, X)`, and
- rotates the 1003 crop 90 deg counter-clockwise so every column has the same orientation.

`--flip-x` / `--flip-y` are not needed to compensate.
Operations without data for a unit (e.g. 7597, 7667) show "no data". Images that are (nearly) square
cannot be checked this way, so verify those reports visually.
