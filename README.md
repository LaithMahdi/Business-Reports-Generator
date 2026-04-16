# 📊 UiPath Automation — Business Reports Generator

## 🧾 Overview

`studioInterface` is an **UiPath RPA project** designed to automate the generation, consolidation, and visualization of business reports. The automation reads multiple daily Excel reports, aggregates the data, and produces a **centralized sales report** enriched with a **pivot table and chart**.

Outputs are automatically generated in structured folders:

- `Daily Reports/`
- `Sales Results/`

---

## 🏗️ Project Structure

📦 studioInterface
├── Main.xaml # Main workflow (entry point)
├── project.json # Dependencies & metadata
├── project.uiproj # UiPath Studio configuration
├── 📁 Daily Reports # Input files / daily data
├── 📁 Sales Results # Generated outputs
├── 📁 Assets (optional) # Test data / templates

---

## ⚙️ Requirements

- UiPath Studio (2020.10+ recommended)
- UiPath Robot (for execution)
- UiPath Orchestrator (optional for scheduling & monitoring)

---

## 📦 Dependencies

Defined in `project.json`, typically including:

- `UiPath.System.Activities`
- `UiPath.Excel.Activities`
- `UiPath.Mail.Activities`

👉 To restore:

**Manage Packages → Restore Dependencies**

---

## 🔄 Process Workflow

The automation follows a structured pipeline:

1. Load configuration
2. Validate input files
3. Read and extract data from Excel files
4. Transform and consolidate data
5. Generate output report
6. Create pivot table & chart
7. Save and log results

---

## 📥 Inputs

- Excel files located in `Daily Reports/`
- Expected structure:
  - Sheet: `Sheet1`
  - Columns:
    - `Item`
    - `Unit Price ($)`
    - `Item Sold`
    - `Total Income`

---

## 📤 Outputs

Generated in `Sales Results/`:

- 📄 `SalesResults-YYYY-MM-DD.xlsx`

Includes:

- Consolidated dataset
- Auto-formatted table
- Pivot Table (Sales by Item)
- Pie Chart visualization

---

## ✨ Key Features

- 📊 Consolidates multiple Excel reports into one file
- 🧹 Cleans and standardizes sheet structure
- ⚡ Uses **Values-only paste** for performance
- 📐 Auto-fit formatting (rows & columns)
- 📈 Pivot Table:
  - Rows → `Item`
  - Values → `Total Income (Sum)`
- 🥧 Pie Chart visualization
- 🗑️ Auto-deletes old report (for fresh runs)

---

## 🧠 Technical Implementation

- Uses **Excel Process Scope** for file handling
- Dynamic file naming:

```vb
DateTime.Now.ToString("yyyy-MM-dd")
```

- Iterates through files using `For Each File`
- Data append via `Append Range (Values only)`
- Pivot creation using `CreatePivotTable`
- Chart insertion using `Insert Chart (Pie)`

## 🚀 How to Run

▶️ Local Execution

1. Open project in UiPath Studio
2. Restore dependencies
3. Open `Main.xaml`
4. Click Run or Debug

☁️ Orchestrator Deployment

1. Click Publish in Studio
2. Upload package to Orchestrator
3. Create a Process
4. Assign Robot & Environment
5. Schedule execution

---

## 📊 Logging & Monitoring

- Uses Log Message activities
- Supports levels: Info, Warning, Error
- Compatible with Orchestrator job logs

---

## 🧪 Testing & Debugging

- Use sample files in `Assets/`
- Add breakpoints in workflows
- Monitor variables using Locals panel

---

## ⚠️ Limitations

- ❌ Hard-coded file paths
- ❌ No input arguments
- ❌ Limited exception handling

---

## 💡 Recommended Improvements

- ✅ Add arguments:
  - `in_DailyReportsPath`
  - `in_SalesResultsPath`
  - `in_RunDate`
- ✅ Externalize configuration (`Config.xlsx`)
- ✅ Add Try-Catch for file handling
- ✅ Improve logging per file
- ✅ Support historical reprocessing

---

## 🔐 Best Practices

- Store credentials in:
  - Orchestrator Assets
  - Windows Credential Manager
- Avoid hard-coded values
- Use modular workflows
- Keep reusable components

---

## 🛠️ Troubleshooting

| Issue            | Solution                    |
| ---------------- | --------------------------- |
| Missing packages | Restore via Manage Packages |
| File not found   | Verify paths & permissions  |
| Excel errors     | Ensure file is not open     |
| Selector issues  | Use UI Explorer             |

---

## 🤝 Contributing

1. Fork repository
2. Create feature branch
3. Add workflows or improvements
4. Update README if needed

---

## 📬 Contact

For questions or support, contact the project maintainer.

## 📅 Version Info

Last Updated: April 16, 2026
