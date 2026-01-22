Generate-KnowYourColleague - README

Overview

This repository contains a PowerShell script that reads associate data from a named Excel Table and generates a PowerPoint presentation by duplicating a template slide and populating placeholders. It also replaces an image placeholder with a matching image file from a configurable folder.

Files

- `Generate-KnowYourColleague.ps1` - PowerShell script. Reads a named Excel table (ListObject), duplicates the template slide for each row, fills text placeholders and inserts the matching image.

Requirements

- Windows with Microsoft Office (Excel and PowerPoint) installed (COM automation).
- PowerShell (5.1 or later).
- An Excel workbook that contains a named Table (Insert > Table, then give it a name on the Table Design tab).
- A PowerPoint template (`GCC_AssociateInfo_Template.pptx`) with a master slide containing placeholder tokens or named shapes matching the placeholder keys (see mapping).
- An images folder with files whose filenames include the associate's Full Name (or at least first/last name).

Placeholder <-> Excel column mapping

The script expects the following Excel column headers in the named table. Adjust the table headers or the mapping inside the script if your headers differ.

- FirstName_PH  -> Full Name
- FullName_PH   -> Full Name
- Designation_PH -> Designation / Role
- SMA_Exp_PH -> SMA Experience
- All_Exp_PH -> Overall Career Experience
- Education_PH -> Educational Qualification
- KeySkills_PH -> Key Technical / Functional Skills
- SoftSkills_PH -> Soft Skills
- AreaOfInterest_PH -> Areas of Interest
- Acheivements_PH -> Key Achievements

Usage

1. Place your `GCC_AssociateInfo_Template.pptx` template in a known folder.
2. Create (or confirm) a named Table in your Excel workbook that contains the columns listed above. Note the table name (for example: `AssociatesTable`).
3. Put associate images in a folder (filenames should include the associate's full name or at least parts of it).
4. Run the script in PowerShell (adjust paths):

Example:

```
.\Generate-KnowYourColleague.ps1 -ExcelPath "C:\Data\Know Your Colleague.xlsx" -TableName "AssociatesTable" -TemplatePptPath "C:\Templates\GCC_AssociateInfo_Template.pptx" -ImagesFolder "C:\Images" -OutputPptPath "C:\Output\KYC_Generated.pptx"
```

Notes and tips

- The script uses COM automation and may leave Excel/PowerPoint processes running if interrupted. If that happens, you may need to kill `EXCEL.EXE` / `POWERPNT.EXE` processes.
- If the table has no data the script exits without creating a presentation.
- Image matching tries several strategies: normalized filename containing full name, matching name parts, and fallback to first image.
- If placeholders are not found by name, the script also looks for text tokens inside shapes that contain the placeholder key (e.g. `FirstName_PH`).
- If you want logging or stricter matching behavior, edit the script to add verbose output or stricter rules.

License

Copy and adapt for your internal use.
