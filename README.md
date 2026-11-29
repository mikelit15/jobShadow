# Job Shadow Matching Program

University of Delaware career center staff have two lists after job-shadow registration closes. Students have ranked three hosts, and each host has offered a certain number of places. This CISC 499 project takes responses from two Google Sheets tabs and uses up to three matching rounds to assign students to hosts.

![Job Shadow Matching Program with the Google Sheet title, student response tab, host response tab, and column mapping controls.](docs/screenshots/setup.png)

## From two surveys to a placement list

The Python desktop form maps column letters from each survey to the fields the matcher expects. For students, those include email, ranked host IDs, school year, major and industry interests. Host responses supply a numeric ID, capacity, industry, modality, job details and preferred majors. In the first round, the matcher uses each student's school year when building the hosts' preference lists.

The backend writes the `NEWER STUDENTS:` and `NEWER MENTORS:` working tabs and expects the operator to expand their columns before it writes `Multi-Round: Students`, `Multi-Round: Hosts` and `Multi-Round Summary`. A repeat run replaces generated tabs with the same names.

## How the three rounds allocate places

The backend reads the working tabs into pandas. It indexes students by email and hosts by numeric ID. Rows without an `@` in the student email or an integer host ID do not enter the matching tables. A student's first, second and third choices become an ordered list, with repeated host IDs included once. Host capacity supplies the maximum number of places for that host in a round.

1. In round one, a host considers students who actually listed that host. Its preference list puts seniors first, followed by juniors, then sophomores and graduate students at equal rank, then first-year students. The hospital–resident solver combines that order with the students' choices and each host's capacity.
2. Round two removes filled hosts and subtracts seats already assigned from the capacity of hosts still open. It rebuilds each student's list from their original three choices, skipping the host they already received. This lets a student receive another shadow placement when space remains.
3. Round three excludes pairings from both earlier rounds and uses the remaining seats. Recording academic majors, industries and delivery formats gives staff context for review. The solver takes only the constructed preference lists and host capacities. [Rounds and preference construction](backEnd.py)

## Two students competing for the same host

In an isolated run of all three backend rounds, a first-year student ranked hosts 101, 102 and 103. A senior ranked 101 twice and 103 third. Host 101 offered one seat, 102 offered two and 103 offered two. These inputs make it possible to see both sides of a placement decision.

![Three matching rounds on synthetic survey rows. Host 101 takes the senior, host 102 takes the first-year student, and host 103 takes both in round two.](docs/screenshots/matching-rounds.png)

In round one, host 101 preferred the senior and the first-year student received 102. Repeating 101 gave the senior one entry in its preference list. In round two both students received 103. The fifth seat, at 102, remained vacant through round three. One student had already received 102, and the other had never selected it. The result was **two people, four placements and one open seat**. A spare seat alone does not supply an eligible candidate.

This run used in-memory survey rows and the backend's own preference construction and solver calls. A career center run also has to read the response tabs and publish the results described below. [Round construction and workbook output](backEnd.py)

## What staff see after matching

The student results tab shows host IDs across successive rounds. The host tab presents the same placements from the other direction, so staff can see who is assigned to each opportunity. The results view distinguishes a student's initial match from the **total places filled** across all rounds. A student assigned to two different hosts contributes twice to the latter count.

For example, if a host offers two seats and fills one in round one, that host can appear again with one seat available. A student already assigned to that host can still be considered for their other choices. If all their remaining choices are full, they receive no further placement for that round. [Results and workbook writer](backEnd.py)

## Software and integrations

[CustomTkinter form](frontEnd.py) controls collect the sheet title, tab names and column mappings. The [matching backend](backEnd.py) uses the hospital–resident algorithm in Python's `matching` package to match students' ranked hosts against host preferences and capacities. `gspread` reads and updates worksheets, with `google-auth` handling service-account credentials for Google Sheets and Drive.

The source version opens the form, but **Run** stops before authentication. The backend increments an uninitialized `progress` variable. Its later manual pause also refers to an undefined `frontEnd.pause_execution`. Completing a match from this checkout requires fixes to both callbacks.

## Course presentation

CISC 499 Team 2 credited Aidan Conley, Ben Newlin, Michael Litvin, Nick Buonomo, Patrick Brady, and Riley Johnson.

- Presentation slides [1](https://github.com/user-attachments/assets/a7639758-01f2-4d1c-9960-4c05de6e2dce), [2](https://github.com/user-attachments/assets/0c4341ba-9b9b-462e-945c-03a04d5ad150), [3](https://github.com/user-attachments/assets/dbeeffb1-4143-401d-a3ba-703040baed83), [4](https://github.com/user-attachments/assets/e2a89dbd-c3bc-4566-85f7-c3e06eec5367), [5](https://github.com/user-attachments/assets/d8db14e1-2dd5-4dd8-91ba-3213b6b6e9f0), [6](https://github.com/user-attachments/assets/15bd403d-820c-486e-a335-adad1455cc49), [7](https://github.com/user-attachments/assets/eadedab5-939c-4b86-8df7-9e90a2733636), and [8](https://github.com/user-attachments/assets/4e6a8aba-46aa-43d1-ae98-005d8144a588).
- See the [host column mapping](https://github.com/user-attachments/assets/d3997cdf-4ba5-47d1-a32f-4f5876e2ff10) and the [student column mapping and Run button](https://github.com/user-attachments/assets/7c83a6a9-7803-4369-8b76-2044a5c856a5).

## Open the form

On Windows with Python and Tk, run `python frontEnd.py` after installing the desktop and matching dependencies. You can inspect both mapping tabs without a Google account. A working backend needs a service account with editor access to a copy of the response spreadsheet. [Dependencies and workbook preparation](https://github.com/mikelit15/jobShadow/blob/e0463cf9024f57fe33e768ecac06785af06b842c/README.md)
