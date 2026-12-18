# 🚗 Parking Management System

A simple desktop application built with **Python** and **Tkinter** to manage vehicle parking records. It tracks vehicle entry and exit times and automatically saves everything to an **Excel** file.

## Features

- **Vehicle Entry**: record the vehicle number, owner name and entry time
- **Vehicle Exit**: select a vehicle in the table to record its exit time and see how long it was parked
- **Duplicate check**: prevents the same vehicle from being entered twice while it is still parked
- **Delete Record**: remove a selected record (with confirmation)
- **Clear Fields**: reset the input boxes
- **Auto-save to Excel**: every change is written to `parking_records.xlsx`
- **Auto-load**: previous records are loaded when the app starts
- **Input cleanup**: vehicle numbers are converted to UPPERCASE and owner names to Title Case

## Tech Stack

- Python 3
- Tkinter (GUI)
- openpyxl (Excel read/write)

## Installation

1. Clone the repository
   ```bash
   git clone https://github.com/<your-username>/parking-management-system.git
   cd parking-management-system
   ```

2. Install the dependency
   ```bash
   pip install openpyxl
   ```
   Tkinter comes with most Python installations. On some Linux systems, install it with `sudo apt install python3-tk`.

3. Run the app
   ```bash
   python parking_management.py
   ```

## How to Use

1. Enter the **Vehicle No** and **Owner Name**, then click **Vehicle Entry**.
2. When the vehicle leaves, click its row in the table and press **Vehicle Exit**.
3. A pop-up shows the total parked duration.
4. Use **Delete Record** to remove a wrong entry.

## Output Table

| Vehicle No | Owner Name | Entry Time | Exit Time |
|------------|------------|------------|-----------|
| MH31AB1234 | Ravi Sharma | 18-12-2026 10:30:00 AM | 18-12-2026 12:45:00 PM |

A "-" in Exit Time means the vehicle is still parked.

## Data Storage

Records are saved automatically to:

```
<your home folder>/ParkingData/parking_records.xlsx
```

- Windows example: `C:\Users\<you>\ParkingData\parking_records.xlsx`
- Close the Excel file before using the app, otherwise saving will fail.

## Project Structure

```
parking-management-system/
├── parking_management.py
└── README.md
```

## Future Improvements

- Parking fee calculation based on duration
- Search and filter records
- Slot or space management

## Author

**Nayan Dhande**
BSc Student, Brijlal Biyani Science College

## License

This project is open source and available under the [MIT License](LICENSE).
