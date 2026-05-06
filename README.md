# Cleaning planning analyzer starter files

Copy these files into a Next.js project that uses the App Router and the `src` directory.

## Install dependency

```bash
npm install xlsx jszip
```

## Files included

- `src/app/layout.tsx` — required App Router root layout with `<html>` and `<body>`.
- `src/app/globals.css` — small global reset.
- `src/app/page.tsx` — upload screen, result table, PO/PF/PS agency collapsibles, Personeel matching, Nacalculatie filling and CSV export.
- `src/app/page.module.css` — styling for the upload screen, table, unmatched rows, click-selected rows and collapsible PO/PF/PS agency details.
- `src/app/api/analyze/route.ts` — server route that reads the Planning and Personeel Excel files and calculates totals.
- `src/app/api/fill-nacalculatie/route.ts` — server route that fills the selected Dutch day sheet in the Nacalculatie workbook and returns it for download. It patches the selected worksheet XML inside the original `.xlsm` zip package instead of rewriting the whole workbook, so macros and workbook internals stay intact.
- `.env.local.example` — included only as a placeholder; no environment variables are needed.

## Logic

The analyzer:

1. Requires two uploads for analysis:
   - the Planning Excel file with a sheet named `Planning`;
   - the Personeel Excel file with a sheet named `Personeel`.
   The Nacalculatie workbook is uploaded separately when the user wants to fill it.
2. In `Planning`, detects the header row containing `Type` and `Medewerker` or `Medewerkers`.
3. Skips rows where the cleaner cell is blank.
4. Splits cleaner names on `+`.
5. Assigns `1 / number of cleaners` per cleaner for shared rows, so two cleaners each receive `0,5`.
6. Groups normal cleaner totals by cleaner and house type.
7. Groups only these uitzendbureau cleaner names by prefix:
   - `PO` → `Power Option`
   - `PF` → `Power Flex`
   - `PS` → `Power Schoon`
   Names starting with `YO` are treated as regular medewerkers and are matched against Personeel like normal employees.
8. Adds totals from `HSD` and displays that column as `Huisdieren`.
9. Adds totals from `Bed opmaak` and displays that column with the same name.
10. Splits `Huisdieren` and `Bed opmaak` values across shared `+` cleaners using the same share as the house total.
11. Shows the PO/PF/PS uitzendbureau company total in the main table and hides individual agency employees inside a collapsible detail section.
12. Reads `Personeel` row 1 headers:
    - `Voornaam`
    - `Naam`
    - `Planning Naam`
    - `Type`
13. Matches each generated top-level row to `Planning Naam` using case-insensitive, trimmed matching.
14. Adds a first result column named `Naam, Voornaam`, filled as `Naam, Voornaam` from the Personeel file.
15. Marks non-matching rows in light red.
16. Excludes only `PO`, `PF` and `PS` agency rows from the Personeel matching rule. `YO` rows are not excluded.
17. Lets the user click any result row to highlight it light blue, and click the same row again to remove the highlight.
18. Exports the same result to CSV, including the new `Naam, Voornaam` column and agency member detail rows.
19. Lets the user upload a Nacalculatie workbook and choose one Dutch day sheet: `Maandag`, `Dinsdag`, `Woensdag`, `Donderdag`, `Vrijdag`, `Zaterdag` or `Zondag`.
20. Infers the Nacalculatie header row by finding `Loonnr.`, `Naam`, `Huisdieren` and `Bedopmaak` / `Bed Opmaak`; in the provided template this is row 8.
21. Matches normal medewerkers using the generated `Naam, Voornaam` value against the Nacalculatie `Naam` column.
22. Fills house-type totals into matching Nacalculatie type columns, plus `Huisdieren` and `Bedopmaak`.
23. Fills PO/PF/PS agency totals into these Nacalculatie agency rows:
    - `PO` → `Prime Option`
    - `PF` → `Powerflex`
    - `PS` → `Powerschoon`
24. Fills `YO` / Youngones per person by matching `Loonnr.` = `Youngones` plus the person name in the `Naam` column.
25. Shows a red warning-style "Not found names in Nacalculatie" table for rows that could not be matched.
26. Returns the filled Nacalculatie workbook for download. The export is macro-safe for `.xlsm` files because it only updates the selected worksheet XML and leaves VBA, relationships, drawings and the rest of the workbook package untouched.

## Create a compatible project

```bash
npx create-next-app@latest cleaning-planning --ts --src-dir --app
cd cleaning-planning
npm install xlsx jszip
```

Then copy the `src` folder from this zip over the generated `src` folder. You can also copy `.env.local.example` if you want, but it is not required.
