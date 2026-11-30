# Generic SharePoint updater

Range-driven Create/Update tool for SharePoint lists and document libraries. The Input worksheet batch-writes list items in chunks of 500. The File Upload worksheet handles documents and their metadata.

## File Upload worksheet

1. Enter the SharePoint site URL and document library display name. For uploads to an existing subfolder, enter its path relative to the library root, for example `Reports/2026`. Leave it blank for the library root.
2. Select **Fetch Fields** to add writable library metadata columns. You can also add columns by display title or internal name. Text, Person and other fields use the cell rules below. For a Person field, enter a work email or site user ID.
3. Fill the table with one file per row:

   - **Create** requires a **Local File Path**, for example `C:\Reports\draft.pdf`. Fill in **New File Name and Extension** to upload under a different name. A blank name uses the local filename. An existing file with the same destination name causes the create to fail.
   - **Update** requires the numeric **ID** shown in the library's ID column. Enter a **Local File Path** to replace the contents. Leave it blank for a metadata-only update. Leave **New File Name and Extension** blank on Update. The file stays in its current folder under its current name.

4. Select **Run File Upload** and review **Outputs**. Both worksheet workflows write their latest results to Outputs in input row order.

**Retain extension** defaults to **Yes**. When you enter a name without an extension, the uploader appends the last extension from the local filename. For example, `report.final.pdf` uploaded as `Approved` becomes `Approved.pdf`. An extension you enter, such as `.txt` in `Approved.txt`, takes precedence. If the local file has no extension, there is nothing to append. Choose **No** to use the supplied name as entered, including a name without an extension. Existing tables can still use the **SharePoint File Name** header.

File contents are sent in one request per file and held in memory during the upload. SharePoint saves file contents and metadata in separate requests. **Partial** means the file write succeeded and a later step failed. If the item ID is shown, retry metadata changes as an **Update** with that ID and a blank **Local File Path**. If the ID is missing, look it up in the library first. After a file request times out, check SharePoint before retrying.

```vb
Dim added As Long: added = GenericUpdater.EnsureFileTableFields(SiteURL, LibraryTitle, Table)
Dim results As Variant: results = GenericUpdater.UpdateFiles(SiteURL, LibraryTitle, Table.Range, "Reports/2026")
'Use RetainExtension:=False to send the supplied name as entered.
Call GenericUpdater.DumpResults(results, Dest)
```

## Files

- `src/GenericUpdater.bas` â€” core API
- `src/mMain.bas` â€” demo macros (`mainRunGenericUpdater`, `mainFetchFields`)
- `Generic Sharepoint Updator.xlsm` â€” workbook with `DataToUpdate` ListObject, `SITE_URL`, `LIST_NAME`, and a `Documentation` sheet for users

## Quick start

1. Set named ranges `SITE_URL` and `LIST_NAME` on `shInput`.
2. Run `mainFetchFields` to ensure `Type`, `ID`, and writable field columns exist on `DataToUpdate`.
3. Fill rows (`Type` = `Create` or `Update`).
4. Run `mainRunGenericUpdater`. Each run clears the output sheet before validation or sign-in. On the Microsoft sign-in page, the updater fills an empty account field when classic Outlook supplies a current email address. You can edit the address before continuing. Results dump to `shOutput!A1`.

```vb
Dim results As Variant: results = GenericUpdater.UpdateList(SiteURL, ListTitle, PatchData)
Call GenericUpdater.DumpResults(results, Dest)

Dim added As Long: added = GenericUpdater.EnsureTableFields(SiteURL, ListTitle, Table)
```

## Reserved columns

| Column | Meaning |
| --- | --- |
| `Type` | `Create` or `Update` (case-insensitive). If the column is missing, every row is treated as `Update`. |
| `ID` | Required for `Update` (positive SharePoint item id). Ignored for `Create`. On successful Create, the new SharePoint Id is written into the results `ID` column. |

All other headers must match a writable list field by **Title** or **InternalName** (case-insensitive). Unknown headers fail **every** row and skip all writes.

## Cell encoding (all field columns)

| Cell value | Meaning |
| --- | --- |
| Empty / blank | **Skip** â€” omit from the payload. Update leaves the existing SharePoint value. Create omits the field. |
| `null` (trim, case-insensitive) | **Clear** â€” send JSON `null` (person/lookup clear `FieldId`; multi-person/multi-choice send empty results). |
| Any other value | Validate and include in the write. |

Safety notes:

- Blank is intentionally non-destructive so unfinished cells do not wipe SharePoint data.
- Required fields cannot be cleared with `null`.
- On **Create**, required fields cannot be blank (they would be omitted).

## Row `Type` behaviour

### Update

- Requires a numeric positive `ID`.
- Duplicate IDs in the same run: the first valid row for an ID is queued. Later rows with that ID fail validation.
- Only non-blank, non-`null` cells are PATCHed; blank cells leave existing values alone.

### Create

- `ID` is ignored (leave blank).
- Uses `BatchItemsCreate`.
- On Success, results `ID` is filled with the new item id.
- Required SharePoint fields must be provided (not blank, not `null`).

## Field type special cases

Values below assume the column was mapped from list schema (e.g. via `EnsureTableFields` / `FieldsFetchSchema`) so `stdSharepointList` transforms apply.

### Text / Note

- Sent as a string.
- If SharePoint reports `MaxLength`, values longer than that fail validation.

### Number / Currency / Integer

- Must be numeric in Excel.
- Sent as a number.

### Boolean

Accepted cell text (case-insensitive): `TRUE` / `FALSE`, `1` / `0`, `Yes` / `No`.

### DateTime

- Excel dates or parseable date strings.
- Transformed to SharePoint datetime format by `stdSharepointList`.

### Choice

- Must exactly match one of the listâ€™s choice values (when choices are returned by schema).
- Match is case-insensitive for dictionary lookup.

### MultiChoice

- Split on `;` or `,`.
- Each non-empty part must be a valid choice (when choices are known).
- Example: `Red;Blue` or `Red,Blue`.

### Person

Accepted cell values:

| Input | Behaviour |
| --- | --- |
| Email, e.g. `alex@contoso.com` | Resolved via SharePoint `ensureuser` to a site user id, then written as `FieldNameId`. |
| Numeric SharePoint user id | Used directly as `FieldNameId`. |

Not accepted by GenericUpdater validation:

- Display name only (no `@`)
- Arbitrary login strings without `@` (unless numeric)

The email must be resolvable in that tenant/site. The uploader resolves distinct addresses in batches of up to 50. Numeric user IDs bypass the lookup. An unresolved email fails its input row, including when it appears in a multi-person field. The result includes the column, email and SharePoint error. Other valid rows are submitted.

Create and Update use the same person resolution path.

### MultiPerson

- Same rules as Person per entry.
- Split on `;` or `,`.
- Example: `alex@contoso.com;sam@contoso.com` or `12;34`.

### Lookup

- Must be a numeric lookup item id (not the lookup display text).
- Written as `FieldNameId`.

### File / read-only / calculated / counter / Id

- Not treated as writable by schema filtering.
- `EnsureTableFields` also skips **Hidden** fields.
- Do not add these as patch columns.

### Clearing complex fields with `null`

| Field type | Wire effect |
| --- | --- |
| Person / Lookup | `FieldNameId: null` |
| MultiPerson | `FieldNameId: { results: [] }` |
| MultiChoice | empty `Collection(Edm.String)` results |
| Date / text / other | JSON `null` |

## Call flow (`UpdateList`)

1. `stdSharepointAuthenticator.Create(SiteURL)`
2. `auth.protEnsureAuthenticated`
3. `stdSharepointList.CreateFromTitle(SiteURL, ListTitle, auth)`
4. `list.FieldsFetchSchema`
5. Verify field names â€” mismatch â†’ fail all rows, no write
6. Validate each row; invalid rows are logged and skipped
7. `BatchItemsCreate` / `BatchItemsSet` in 500-item chunks for valid rows

## Results

`UpdateList` returns a 1-based array (dump with `DumpResults`):

| ID | SuccessFailure | FailureReason |
| --- | --- | --- |

- Input row order is preserved.
- Create Success rows get the new SharePoint Id in `ID`.
- Per-item HTTP failures include SharePoint `error.message.value` when present.
- On an update timeout (including an HTTP 408 or 504 for one item), Excel reads the affected IDs in groups of 25. A row shows **Success** if every submitted field is already at its requested value. This confirms the observed state, including values that already matched before the run. Omitted fields do not participate. If the row is missing, still differs, or cannot be read, its **FailureReason** records the timeout. SharePoint may still finish the write later.
- The updater never resends a timed-out write. For lists with a create recovery key, Excel can look up the assigned ID after a create timeout. For other lists, check whether the item exists before retrying. Other HTTP and validation errors remain failures.
- Every update changeset repeats its first PATCH at the end for SharePoint compatibility. Excel consumes one HTTP result per original item and ignores the additional workaround response when present. Creates send each item once.

## Optional create recovery

To enable recovery on a list, add a writable **Single line of text** column named `__create_recovery_key__` with room for a 36-character GUID. Indexing this column helps lookups on large lists. Fetch Fields omits it from the input table. The uploader also ignores values in an existing input column for this field.

During each create, Excel sends a new GUID in the field and keeps its association with the input row for the current run. After an entire create request times out, or an individual item returns HTTP 408 or 504, Excel looks up the affected keys. Exactly one matching item gives that row **Success** and its SharePoint ID. A missing or ambiguous match, or an unsuccessful lookup, gives **Failure** with an unknown-outcome reason and the key for a later lookup. SharePoint may still complete a write after the lookup. Check unresolved keys before starting another upload, which generates fresh keys.

## Test batched person resolution

Open a signed-in page on the target SharePoint site. In its browser developer console, run the contents of [tests/ensureuser-batch.js](tests/ensureuser-batch.js). Enter the site URL and two distinct test addresses, including at least one valid account. Use accounts new to the site if you want to exercise first-time resolution. Like ordinary `ensureuser`, this can register those accounts with the site. The test does not change list items.

The script sends the two `ensureuser` POSTs together, prints the raw multipart response, then makes two individual calls for comparison. A pass requires both HTTP statuses to match the controls, at least one successful lookup, and matching IDs for every success. An outer HTTP 200 alone is insufficient.

## `EnsureTableFields` / `mainFetchFields`

- Ensures `Type` and `ID` exist (inserts at the front if missing).
- Appends any missing non-hidden writable fields.
- New headers use **Title**, falling back to **InternalName**.
- Existing columns and data are kept.
- Returns the number of columns added.

## Tips

- Prefer `mainFetchFields` before filling data so person/date/choice columns get the correct field-type transforms.
- For people, use work email or site user id â€” not display name.
- For lookups, use the related itemâ€™s numeric Id.
- Leave cells blank to skip; type `null` only when you intentionally want to clear.
