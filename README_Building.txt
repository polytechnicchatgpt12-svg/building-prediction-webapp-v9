MSProjectPython - Building Project Prediction System
==================================================

Target folder:
C:\MSProjectPython

Included files
--------------
- building_project_predictor.py
- D_Building_2000_prediction_dataset.xlsx
- run_building_predictor.bat
- install_requirements_building.bat
- requirements_building.txt

What this version predicts
--------------------------
From the Inputs sheet, the code asks for a new building project's initial data
and predicts the main Targets outputs, especially:

1. Actual_Cost
2. Actual_Duration
3. Cost_Overrun_Percentage
4. Schedule_Overrun_Percentage
5. Cost_Scenario
6. Time_Scenario

It also predicts:
- Cost_Overrun
- Schedule_Deviation
- Risk_Level
- Risk_Score
- Cost_Risk_Score
- Schedule_Risk_Score

It also provides:
- likely cost/schedule causes
- input warnings
- input-driven flags
- similar historical projects

How to use
----------
1. Create C:\MSProjectPython
2. Put all files from this package into that folder
3. Run install_requirements_building.bat once
4. Run run_building_predictor.bat

Important note
--------------
This code is tuned to the provided building workbook.
If you change the workbook structure, column names, or sheet names, the script may need updating.
