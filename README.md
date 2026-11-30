# Truck Excel Assistant

A Windows desktop application that reduces repetitive data entry across truck bookkeeping and reusable customer-like invoice layouts.

## Current phase

The current phase provides a responsive native WinForms shell, a universal haul-entry screen, and portable local storage. It includes:

- enter each haul once for truck bookkeeping and customer invoicing;
- one universal entry form with Pembukuan, Mirip Miguno, Mirip Agrico, and Mirip Sumber Pangan modes;
- separate Dari and Ke fields without route management;
- Agrico-style claim quantity, claim rate, and calculated claim total;
- editable customer dropdown ready to learn from saved customer names;
- a SQLite database stored beside the executable;
- working saved and draft records;
- a searchable Data Angkutan screen with saved, draft, and trash filters;
- edit and resume-draft workflows that update the original record;
- recoverable deletion with restore from Sampah;
- manual entry for journey, weight, rate, and expense information;
- live gross, adjustment, and final calculations;
- licence-plate normalization;
- validation for required invoice fields; and
- an Excel-row preview;
- exact customer-like Excel generation for Mirip Miguno, Mirip Agrico, and Mirip Sumber Pangan;
- a paired `INV` and `KLAIM` workbook for Mirip Agrico; and
- dynamic Pembukuan and invoice pages when the data exceeds one printed block.

The database is stored at `%LOCALAPPDATA%\TruckExcelAssistant\truck_excel_assistant.db`. Debug and Release use the same file. On first launch, an existing database beside the running executable is copied into this location if the persistent database does not exist. Generated workbooks follow the supplied customer layouts while using the company, bank, signer, customer, and haul data stored in the app.

## Technology

- C#
- Windows Forms
- .NET 10 LTS
- Microsoft.Data.Sqlite

## Run locally

Open `TruckExcelAssistant.slnx` in Visual Studio with the **.NET desktop development** workload, then press `F5`.

## Sample invoice workspace

Run `dotnet run --project ./TruckExcelAssistant/TruckExcelAssistant.csproj -- --sample-data` on Windows to open the workspace with sample invoices. This adds the sample once, including when companies or trucks are already registered. The sample uses test plates and placeholder driver names.

To use your original workbooks, open **Invoice Perusahaan → Kelola → Impor Excel Asli** and select the invoice and truck-ledger Excel files. The importer reads dated invoice rows and ledger expenses into the local workspace.
