# Job file contract (`<job>_Pole_Calculator.json`, fileVersion 2)

The only JSON exchanged between Pole Calculator, the O-Calc plugins and AutoMR.
The Fiber Plan import is separate and does not change. Background: [plan](../PLAN-JSON-UNICO.md).

```json
{
  "app": "pole-calculator",
  "fileVersion": 2,
  "appVersion": "1.8.337",
  "saveId": "new unique string on every page save",
  "exportedAt": "2026-12-30T23:40:56.000Z",
  "sourceFile": "job.xlsx",
  "state": {},
  "exports": {
    "autoExisting": { "ready": true, "reason": "", "data": {} },
    "autoProposed": { "ready": true, "reason": "", "data": {} },
    "autoMR": { "ready": false, "reason": "what is missing and in which pole", "data": null }
  },
  "ocalc": {
    "poles": {
      "P1": {
        "runId": "unique string for each run of each pole",
        "writtenAt": "2026-12-30T23:45:00.0000000-06:00",
        "spans": [
          { "To": "P2", "Kind": "F", "Bearing": 90.0, "Overlash": false,
            "Direction": "E", "MsFeet": 18.25, "Ms": "18'3\"", "Available": true, "Reason": null }
        ]
      }
    }
  }
}
```

## Ownership

- The page writes everything except `ocalc`. AutoProposed writes only `ocalc`. AutoExisting and AutoMR never write.
- The page always writes `ocalc` as `{ "poles": {} }` when there is nothing in it, and otherwise carries over exactly what the file on disk holds.
- `saveId` identifies the last **page** save. AutoProposed must leave it unchanged. Therefore a new `ocalc` with the same `saveId` is not a conflict; a different `saveId` that the tab did not read or write is.

## exports

- `data` is the same object as the former separate file: AutoExisting v1 (`format: "AutoExisting"`), compact AutoProposed (`sizes`, `project`, `owner`, `poles`) and AutoMR v3 (`format: "AutoMR"`).
- `ready: true` requires `data`. `ready: false` requires `data: null` and a nonempty `reason`; the reader stops and shows `reason`.
- All three are rebuilt completely on each page save.

## ocalc

- Keys of `poles` are the pole ids of `exports.autoProposed.data.poles[].id`, unchanged. Compare ids case-insensitively, so there is never a second key for one pole.
- An entry is replaced whole when AutoProposed runs on that pole. Entries of other poles stay.
- `spans[]` keeps the field names and meaning of the former Midspans file (PascalCase). `Available: false` is not a zero.
- The page applies a `runId` to a pole once and remembers it in the job, outside Undo. The user may then edit the MS by hand; it stays until a new `runId` arrives.

## Readers

Reject, with a clear message that asks to open the job in Pole Calculator and save it again:
- `app` other than `pole-calculator`, or missing `fileVersion` (all former files);
- a `fileVersion` other than 2 (say that the program or the file needs an update);
- a missing `exports.<block>`.

The page still opens a former `_Pole_Calculator.json` (no `fileVersion`) and saves it in this format. It rejects a `fileVersion` above 2.

## Writing `ocalc` from AutoProposed

1. Read the file immediately before writing, with dates kept as text and decimals as `decimal`.
2. Change only `ocalc.poles[<id>]`. Confirm that everything outside `ocalc` is equal to what was read.
3. Write a temporary file in the same folder, read it back, check that the target on disk did not change since step 1 (else repeat from 1, limited retries), then replace.
4. At the end of the run, read the file again and rewrite any entry of this run that a simultaneous page save removed.
5. Encoding is UTF-8 without BOM. A failure never leaves the job file damaged and is reported to the user.
