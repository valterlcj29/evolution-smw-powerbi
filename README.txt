Author: Valter Jesus


README - World Energy By Source Excel to CSV Converter
======================================================

Hello, welcome to my project!
This is the instructions file on how to create or modify the database used by Power BI. If you wish to change values directly from the primary input before creating the database, access the Excel File.

First you need a Python interpreter. I use Visual Studio, so the instructions might me more directed towards that.


Purpose
-------
This project converts the Excel file:

    World Energy By Source.xlsx

into a clean database-style CSV file where each row represents one combination of:

    year + energy source

The script reads three sheets from the Excel workbook:

    Final Energy
    Useful Energy
    Efficiency

The output CSV contains these columns:

    year
    source
    final_energy
    useful_energy
    efficiency
    is_relevant_energy

Important note about efficiency
-------------------------------
In the Efficiency sheet, blank cells mean that there was no relevant energy from that source in that year.

Because of that:

- Blank efficiency cells are not treated as zero efficiency.
- They are treated as "not applicable".
- In the CSV, those rows have a blank efficiency value.
- The column is_relevant_energy is set to false for those rows.


How to open the project in Visual Studio Code
---------------------------------------------
1. Open Visual Studio Code.
2. Go to:

       File > Open Folder

3. Select the folder where you placed the Excel file and the Python script.
4. Open the terminal in VS Code by going to:

       Terminal > New Terminal

Install required packages
-------------------------
In the VS Code terminal, run:

    pip install openpyxl

If that does not work, try:

    py -m pip install openpyxl

or:

    python3 -m pip install openpyxl

How to create the main CSV file
-------------------------------
Run this command in the VS Code terminal:

    python transform_world_energy_by_source.py --input "World Energy By Source.xlsx" --output "world_energy_by_source_database.csv"

If python does not work, try:

    py transform_world_energy_by_source.py --input "World Energy By Source.xlsx" --output "world_energy_by_source_database.csv"

or:

    python3 transform_world_energy_by_source.py --input "World Energy By Source.xlsx" --output "world_energy_by_source_database.csv"

After running the command, a new file should appear in the folder:

    world_energy_by_source_database.csv

This file keeps all year/source combinations, including rows where the source was not relevant in that year.

How to create a CSV with only active/relevant rows
--------------------------------------------------
To remove rows where the Efficiency sheet is blank, run:

    python transform_world_energy_by_source.py --input "World Energy By Source.xlsx" --output "world_energy_by_source_database_active_only.csv" --drop-inactive

If python does not work, try:

    py transform_world_energy_by_source.py --input "World Energy By Source.xlsx" --output "world_energy_by_source_database_active_only.csv" --drop-inactive

or:

    python3 transform_world_energy_by_source.py --input "World Energy By Source.xlsx" --output "world_energy_by_source_database_active_only.csv" --drop-inactive

After running the command, a new file should appear in the folder:

    world_energy_by_source_database_active_only.csv

This file only includes year/source combinations where the energy source was relevant.


Expected output format
----------------------
Example rows in the output CSV will look like this:

    year,source,final_energy,useful_energy,efficiency,is_relevant_energy
    1900,Coal,123.45,67.89,0.55,true
    1900,Solar,,,,false

The exact source names and values depend on the Excel workbook.

Notes
-----
- Do not manually edit the Python script unless you want to change how the conversion works.
- If you update the Excel file, run the script again to create an updated CSV.
- The main CSV is better if you want a complete database with every year/source combination.
- The active-only CSV is better if you only want rows where that source actually mattered in that year.
