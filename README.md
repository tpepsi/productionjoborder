# JUN Production Job Order System

Browser-based Version 1 for JUN Manufacturing Sdn. Bhd. The application stores production records in IndexedDB and processes workbook, backup and report files on the device.

## Start with Live Server

1. Open the **Production Job Order** folder in VS Code.
2. Open `index.html` with the **Live Server** extension.
3. Keep using the same localhost hostname and port, and the same browser profile, to access the same IndexedDB database. Open **Data Management** and export a backup before moving to a different URL or device.

SheetJS CE 0.20.3 and ExcelJS 4.4.0 are bundled in `vendor/` with their license notices. Running the app requires a browser and a static server. Node.js is optional and is used for tests only. Use localhost or HTTPS for workbook fingerprints. [SheetJS browser releases](https://docs.sheetjs.com/docs/getting-started/installation/standalone/), [ExcelJS package](https://github.com/exceljs/exceljs)

GitHub Pages can serve the repository root from a selected branch. For Vercel, use the **Other** framework preset and the repository root with no build command. Commit the application and the supplied logo copy. Keep the sample workbook, production workbooks, backups and generated reports outside any published output. [GitHub Pages setup](https://docs.github.com/en/pages/getting-started-with-github-pages/configuring-a-publishing-source-for-your-github-pages-site), [Vercel static build settings](https://vercel.com/docs/builds)

## Production workflows

### Create a batch Job Order

1. Open **Batch Job Order** and enter the unique Job Order number, issue date, issuer and category.
2. Enter the complete product code and positive whole quantity for each item. Use **Add Item** to add lines and select the item number before removing a line or entering its optional customer and sales order references.
3. Save the order. FIFO updates automatically. If a product code occurs on multiple lines, choose whether to merge the lines. The saved register supports viewing, editing, copying, exporting and controlled cancellation with a reason. If a save or cancellation would reduce or reassign an existing allocation, the app asks for confirmation and preserves the prior version.
4. Use **Load Demo Data** only when needed. It inserts the marked example order with eight items and 1,200 planned units. Demo orders are excluded from operational dashboard metrics and FIFO demand.

A product or BOM can be registered after the Job Order is created.

### Import welding output

1. Open **Welding Production Output** and select the monthly `.xlsx` workbook.
2. A recognized workbook saves validated rows and updates FIFO automatically. The import summary shows the file, worksheet and record counts, output quantity, duplicates and exceptions. Exact duplicate uploads are blocked. Legitimate repeated transactions at different source rows remain separate.
3. Use **Advanced Import Settings** when a workbook needs mapping review. Saved column positions and date-cell locations are reused for matching worksheet headers. A manually verified date applies only to the worksheet under review. In **Import Exceptions**, enter verified source values and a verification reference to resolve an individual row. The original entry stays in the history.
4. When an active import covers the same production month, review the quantity comparison and choose whether to replace that workbook or add separate production. Replacement preserves prior source rows and allocation versions. A change that would reduce or reassign a current allocation requires confirmation.
5. Combine date, product and operator filters. Sort the record columns or switch to daily product or operator summaries. Select **Details** on a row to see the workbook, worksheet and source row. XLSX exports include the complete selected result.

The supplied November workbook contains 26 daily worksheets and a `BLANK` template. Daily worksheet names follow `DDMMYY` and can have trailing spaces. The date label is merged over I9:J9 and the recorded date is K9. Row 11 has a merged C:D product header, while the daily rows store operator in C and product code in D. B contains Type, E Qty, F:J Delivered, K Remarks and N operator totals. The importer excludes the blank template, empty input rows, repeated headers, and summary and total quantities. It checks the recorded date against a dated sheet name. A missing operator requires a source correction or verified review before allocation.

### View FIFO allocation

1. Open **FIFO Allocation** after saving Job Orders or uploading a workbook. Filter the results by Job Order number, product code or welding status. The Dashboard and saved Job Order progress update when production records change.
2. Expand a product code to see source dates, operators, original quantities, allocated quantities and workbook references. Unallocated production appears in its own table. Open **Allocation history and maintenance** to view a saved version or use **Refresh FIFO** for troubleshooting.
3. FIFO uses issue date and stable creation order for demand and actual production date and stable source order for output. The complete normalized product code is the match key. Matching tolerates case, spacing and dimension separator differences and preserves suffixes, handedness, and specifications included in the code. Source Type is retained as evidence. Use specification-bearing product codes when distinctions such as material and thickness affect matching.
4. Production dated before the Job Order stays unallocated for that order. When a cancellation is confirmed, its current quantity becomes available to other eligible orders. Earlier allocation versions and generated forms retain their original figures.

FIFO assigns quantities. Physical batch traceability and release evidence require their own records.

### Export the controlled Job Order form

1. Open **Job Order Form Export** and select a saved Job Order. Choose items and parts.
2. Select processes, apply suggested item-specific routings where available, and adjust order and item assignments. Add custom processes as needed. Enter raw material information, verified actual process records and inspection details, then select **Save Form Settings**.
3. Preview before printing or select **Export Excel**. The default workbook uses the supplied logo, the F 01-01 Rev. 04 reference, Times New Roman and A4 portrait. Longer forms use continuation worksheets with the Job Order reference and relevant repeated sections. Printing from the browser uses its print controls.
4. The Welding row uses the latest allocation for that specific item. Its quantity and operator/date breakdown reconcile, and repeated operator/date pairs are consolidated. Inspection, defects and authorization fields are blank until entered. Use **Preview Saved Form** or **Export Saved Excel** in the generation history to retrieve the figures and Job Order revision captured when the form was generated.

### Maintain products, BOMs and routings

- In **Product & SKU Master**, create user-defined SKUs, maintain product families and review unregistered product codes observed in Job Orders or imports. The supplied families include Casement. Register A1200 x 600 (Fixed) and A1200 x 600 (Escape) under Casement.
- In **Item BOM**, choose a finished product SKU, enter the revision and effective date, and add component SKUs, specifications, quantities, UOMs and applicable processes. Save drafts, approve revisions when ready, and create a new revision for subsequent changes.
- Calculate requirements for one saved BOM or a Job Order. A Job Order calculation can use an approved revision effective on its issue date. **Apply BOM Revisions to Job Order** locks selected revisions to their individual items. Components consolidate only when SKU, specification, UOM and process match. Missing BOMs appear as **BOM Not Defined** and do not block the other production workflows.
- In **Process Routing**, maintain process codes and inspection criteria references, then select a specific product SKU, add and reorder steps, and save its routing. Existing routings can be copied. The initial process list is editable and is not automatically assigned to products.

### Backup, restore and settings

Use **Data Management** to back up every IndexedDB store or export the individual registers. Store backups in a company-approved location. To restore, choose a backup file and confirm replacing the current database. The app checks schema and record relationships before replacing data in a single transaction.

Production data is stored locally in this browser. Clearing browser data, changing browser profiles, changing website origins or formatting the computer may result in data loss. Export regular backups.

**Settings** controls company name, logo, document reference, font, paper, date display, handwriting rows, default process selection and backup reminders. Changes apply when affected pages are reopened. Backup dates record when the browser download was generated. Confirm the file is available in your backup location.

## Limitations and unconfirmed rules

- Each browser profile and website origin has its own database. There is no shared login, server synchronization or role-based approval in Version 1. Local audit history can be changed by someone with access to the browser database.
- Manufacturing BOMs, formulas beyond quantity multiplication, drawing details, default product routes, inspection criteria, and approval or release authority require company confirmation. No production status or passing inspection is inferred from welding quantities.
- Source Type and Remarks are retained separately. The application cannot infer manufacturing equivalence when several source labels use the same product code. Confirm which distinctions belong in product codes before relying on those allocations operationally. Worksheet mappings and row corrections must reflect verified source data. Workbook hashes catch exact uploads and exact extracted copies, but differently sourced or partially overlapping files require operator review.
- The quantity allocation model uses the original production date and source quantities. Replacements affect the current version and leave confirmed history available.
- Excel and browser print layout can vary by print engine, fonts and printer margins. Excel limits a single row’s height. A separate print continuation is added when a process field exceeds that limit, and the original consolidated cell retains its full text.
- The controlled forms and history support documented production records. ISO 9001:2015 certification depends on the organization’s quality management system and independent assessment.

## Testing

Run `node --test tests/core.test.js` with Node.js 20 or later. The suite covers normalization, date parsing, Job Order quantities, import and exception handling, filtered totals, FIFO splitting and cancellation, Welding remarks, BOM calculations, backup validation and a generated multi-page XLSX workbook with an embedded logo. The sample reconciliation test runs if the original workbook is available in `sample-data/`.

For a browser acceptance run, start Live Server on a fresh local port or in a new browser profile. Create a test order, upload a workbook, check the automatic FIFO results, and preview and export the form. Reupload the same workbook to check duplicate handling, then upload a corrected version to verify review and retention of earlier figures. Inspect the exported workbook in Excel Print Preview for the target printer.

