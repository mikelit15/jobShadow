# Job Shadow Matching Program

University of Delaware career center staff have two lists after job-shadow registration closes. Students have ranked three hosts, and each host has offered a certain number of places. This CISC 499 project takes responses from two Google Sheets tabs and uses up to three matching rounds to assign students to hosts.

![Job Shadow Matching Program with the Google Sheet title, student response tab, host response tab, and column mapping controls.](docs/screenshots/setup.png)

## From two surveys to a placement list

The Python desktop form maps column letters from each survey to the fields the matcher expects. For students, those include email, ranked host IDs, school year, major and industry interests. Host responses supply a numeric ID, capacity, industry, modality, job details and preferred majors. In the first round, the matcher uses each student's school year when building the hosts' preference lists.

A configured run is designed to write working student and mentor tabs, pause for the operator, and then write `Multi-Round: Students`, `Multi-Round: Hosts` and `Multi-Round Summary`. The results view distinguishes filled and unfilled hosts and counts matches and places filled. A repeat run replaces generated tabs with the same names.

## Software and integrations

[CustomTkinter form](frontEnd.py) controls collect the sheet title, tab names and column mappings. The [matching backend](backEnd.py) uses the hospital–resident algorithm in Python's `matching` package to match students' ranked hosts against host preferences and capacities. `gspread` reads and updates worksheets, with `google-auth` handling service-account credentials for Google Sheets and Drive.

The source version opens the form, but **Run** stops before authentication. The backend increments an uninitialized `progress` variable. Its later manual pause also refers to an undefined `frontEnd.pause_execution`. Completing a match from this checkout requires fixes to both callbacks.

## Course presentation

CISC 499 Team 2 credited Aidan Conley, Ben Newlin, Michael Litvin, Nick Buonomo, Patrick Brady, and Riley Johnson.

- Presentation slides [1](https://github.com/user-attachments/assets/a7639758-01f2-4d1c-9960-4c05de6e2dce), [2](https://github.com/user-attachments/assets/0c4341ba-9b9b-462e-945c-03a04d5ad150), [3](https://github.com/user-attachments/assets/dbeeffb1-4143-401d-a3ba-703040baed83), [4](https://github.com/user-attachments/assets/e2a89dbd-c3bc-4566-85f7-c3e06eec5367), [5](https://github.com/user-attachments/assets/d8db14e1-2dd5-4dd8-91ba-3213b6b6e9f0), [6](https://github.com/user-attachments/assets/15bd403d-820c-486e-a335-adad1455cc49), [7](https://github.com/user-attachments/assets/eadedab5-939c-4b86-8df7-9e90a2733636), and [8](https://github.com/user-attachments/assets/4e6a8aba-46aa-43d1-ae98-005d8144a588).
- See the [host column mapping](https://github.com/user-attachments/assets/d3997cdf-4ba5-47d1-a32f-4f5876e2ff10) and the [student column mapping and Run button](https://github.com/user-attachments/assets/7c83a6a9-7803-4369-8b76-2044a5c856a5).

## Open the form

On Windows with Python and Tk, run `python frontEnd.py` after installing the desktop and matching dependencies. You can inspect both mapping tabs without a Google account. A working backend needs a service account with editor access to a copy of the response spreadsheet. [Dependencies and workbook preparation](https://github.com/mikelit15/jobShadow/blob/e0463cf9024f57fe33e768ecac06785af06b842c/README.md)
