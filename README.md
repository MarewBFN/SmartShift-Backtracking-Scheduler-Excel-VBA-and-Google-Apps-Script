# 📅 Automated Shift Scheduler (Google Sheets & Excel)

An automated, constraint-based employee scheduling tool built for **Google Sheets (Google Apps Script)** and **Microsoft Excel (VBA)**. It generates optimal daily shift assignments based on employee skills, availability, and fair rotation principles using a backtracking algorithm.

## ✨ Features

* **Dual Platform Support:** Fully functional in both Google Apps Script (`.gs`) and Excel VBA (`.xlsm`).
* **Smart Backtracking Algorithm:** Uses a recursive algorithm with the MRV (Minimum Remaining Values) heuristic to prioritize hard-to-fill positions and resolve scheduling conflicts.
* **Skill Matrix:** Assigns tasks based on defined employee capabilities (`x` for basic, `xx` for advanced).
* **Single-Skill Priority:** Employees who are only trained for one specific task are automatically prioritized for that position.
* **Dynamic Downscaling:** Automatically adjusts the required workforce per position if the shift is understaffed (e.g., reduces the number of managers if 2 people are on sick leave).
* **Fair Rotation (1-5 Level):** Configurable randomness level prevents employees from getting stuck on the same task day after day.
* **Absence Handling:** Ignores employees marked with specific tags (e.g., Sick Leave, Vacation, Blood Donation).
* **Manual Hard-Locks (`!`):** Prefixing a cell with an exclamation mark (e.g., `!FORKLIFT`) locks an employee to that specific task. The algorithm builds the rest of the schedule around these manual overrides.

## 🗂️ File Structure & Requirements

The scripts require a workbook with exactly two sheets:
1. `lista` - Contains the employee skill matrix.
2. `obsada stanowisk 2026` - The main calendar/roster where the schedule is generated.

### Skill Matrix (`lista`)
* **Headers (Row 4):** Employee names starting from Column C.
* **Tasks (Row 5 downwards):** Task names in Column B (e.g., Repairs, Table, Forklift).
* **Skill Levels:** Input `x` for level 1, `xx` for level 2. Empty cells mean the employee cannot perform the task.

## 🚀 How to Use

### 1. Google Sheets (Apps Script)
1. Open your Google Sheet.
2. Go to **Extensions > Apps Script**.
3. Paste the `.gs` code into the editor and save.
4. Highlight the columns (days) you want to schedule in the `obsada stanowisk 2026` sheet.
5. Run the `naniesGrafik` function (you can assign it to a drawing/button in the sheet).

### 2. Microsoft Excel (VBA)
1. Open your `.xlsm` file.
2. Press `ALT + F11` to open the VBA Editor.
3. Go to **Insert > Module** and paste the VBA code.
4. Highlight the columns (days) you want to schedule.
5. Press `ALT + F8`, select `NaniesGrafik`, and hit Run.

## ⚙️ Configuration

You can easily tweak the script's behavior by modifying the constants at the top of the main function:

* **Rotation Level:**
  Find `ROTACJA_LVL = 5` in the code.
  * `1` = Strict/Static (Assigns the same people to the same tasks if possible).
  * `5` = Maximum rotation (Forces employees to switch tasks daily).
* **Ideal Staff Count:**
  Find `IDEALNA_OBSADA = 13` inside the `getRequirements` function. Adjust this to match your standard shift size.
* **Absence Codes:**
  Update the array in `getAvailableEmployees` (e.g., `["KREW","UW","BADANIA","CH"]`) to match your company's absence codes.
* **Task List:**
  If you add new tasks to your factory floor, update the `getRequirements` object and the `clearDayAssignments` array.

## 🔧 Pro Tips

* **Fixing a Schedule:** If someone calls in sick after the schedule is generated, just type their absence code (e.g., `CH`) into their cell, highlight the day, and run the script again. It will automatically clear the working tasks, scale down the requirements, and patch the holes.
* **Locking a Shift:** If you want John to absolutely operate the Forklift on Tuesday, type `!WÓZEK` (or your local language equivalent) into his cell for that day. Run the script. John is locked, and the algorithm will schedule everyone else.