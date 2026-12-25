# Live Northline test on 25 December 2026

Power BI Desktop 2.161.851.0 (Microsoft Store) opened bi/Northline.pbip locally on Windows. The initial four partitions were empty. A full refresh via the Desktop Analysis Services Tabular Object Model loaded all four local CSVs. The partitions reported Ready. No cloud publication was performed.

| Desktop test | Observed | Result |
| --- | ---: | --- |
| Sales / Customer / Product / Period rows | 2,934 / 160 / 4 / 24 | Pass |
| North revenue | INR 2,927,193 | Pass |
| Seating gross profit | INR 1,063,040 | Pass |
| 24 months × 8 measures against SQL, Excel and Tabular | 192 matches and 0 differences | Pass |

The export came directly from the Desktop model through the bundled ADOMD client. See Desktop.csv, DesktopFilters.csv and DesktopComparison.csv. Whole amounts and counts must match exactly. Rates use 1e-9 absolute tolerance. The filter checks used DAX CALCULATE. Visual appearance, slicer clicks and cross-highlighting remain unverified because desktop UI access was unavailable.

To repeat, open the project, refresh it and run `./src/desktop_test.ps1 -Port <port>` from the project root with the local Analysis Services port of the current Northline instance. The port changes on restart. The PBIP does not distribute cached rows. Keep release approval pending until the interactive review and business sign-off.
