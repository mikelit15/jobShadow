# Job Shadow Matching Program

This University of Delaware career center project matches students with job-shadow hosts in a Google Sheet. Students rank three host IDs. Employers specify how many students they can host. The desktop form maps response columns to those inputs, and the matching code uses up to three rounds to allocate places.

![Job Shadow Matching Program with the Google Sheet title, student response tab, host response tab, and column mapping controls.](docs/screenshots/setup.png)

*The setup screen asks for the workbook title and the two response tab names. The column mappings are farther down the same form.*

## Open the form

Use a Windows desktop with Python 3 and Tk installed. From the repository root, the following commands create a local environment and launch the application. The backend uses the gspread 5-style worksheet API.

```powershell
python -m venv .venv
.\.venv\Scripts\python -m pip install customtkinter Pillow matching google-auth "gspread<6" pandas more-itertools
.\.venv\Scripts\python frontEnd.py
```

You can inspect both input tabs without connecting a Google account. For a trial, make a copy of the response spreadsheet and give it a distinct title. A matching run deletes and recreates generated tabs with the same names.

| Form tab | Columns to map |
| --- | --- |
| Student Responses | Student email, first through third host choices, industry interests, school year, and major. |
| Host Responses | Numeric job-shadow ID, email, industry, capacity, modality, program of study, job title, organization, and preferred majors. |

Enter spreadsheet column letters such as `B` or `AA`. Use host IDs that appear in the host tab for the three choices. The first round ranks students for each host using the school-year labels `First Year`, `Sophomore`, `Junior`, `Senior`, and `Graduate Student`.

## Running a match

**The checked-in Run handler stops before authentication.** The [frontend](frontEnd.py) initializes its own progress counter, while the [backend](backEnd.py) increments a separate, uninitialized `progress` variable. The later manual pause also refers to an undefined `frontEnd.pause_execution`. These issues need a code fix before the form can complete a matching run.

For a configured installation, the backend expects a Google service-account JSON file alongside `backEnd.py`, at the filename assigned to `data_path`. Enable access to Google Sheets and Drive and share the trial workbook with the service account in that file as an editor. Keep the private key outside version control.

The intended workflow creates `NEWER STUDENTS:` and `NEWER MENTORS:`. A dialog asks the operator to expand the columns in those tabs and click **Continue**. The algorithm writes results to `Multi-Round: Students`, `Multi-Round: Hosts`, and `Multi-Round Summary`. The results screen groups filled and unfilled hosts and reports the number of student matches and places filled.

## Course presentation

CISC 499 Team 2 credited Aidan Conley, Ben Newlin, Michael Litvin, Nick Buonomo, Patrick Brady, and Riley Johnson. The original presentation and form screenshots are available below.

- Presentation slides [1](https://github.com/user-attachments/assets/a7639758-01f2-4d1c-9960-4c05de6e2dce), [2](https://github.com/user-attachments/assets/0c4341ba-9b9b-462e-945c-03a04d5ad150), [3](https://github.com/user-attachments/assets/dbeeffb1-4143-401d-a3ba-703040baed83), [4](https://github.com/user-attachments/assets/e2a89dbd-c3bc-4566-85f7-c3e06eec5367), [5](https://github.com/user-attachments/assets/d8db14e1-2dd5-4dd8-91ba-3213b6b6e9f0), [6](https://github.com/user-attachments/assets/15bd403d-820c-486e-a335-adad1455cc49), [7](https://github.com/user-attachments/assets/eadedab5-939c-4b86-8df7-9e90a2733636), and [8](https://github.com/user-attachments/assets/4e6a8aba-46aa-43d1-ae98-005d8144a588).
- See the [host column mapping](https://github.com/user-attachments/assets/d3997cdf-4ba5-47d1-a32f-4f5876e2ff10) and the [student column mapping and Run button](https://github.com/user-attachments/assets/7c83a6a9-7803-4369-8b76-2044a5c856a5).
