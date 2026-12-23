import csv
from pathlib import Path
import openpyxl
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.utils import get_column_letter

BASE_DIR = Path(__file__).resolve().parent
EXCEL_PATH = BASE_DIR / 'SLUMP REPORT.xlsx'
CSV_PATH = BASE_DIR / 'SLUMP REPORT.csv'

# Columns:
# 1: SI N0.
# 2: SAMPLE DATE 
# 3: SAMPLE TIME 
# 4: TYPE OF CEMENT 
# 5: RATIO GBFS:CEMENT 
# 6: SLUMP (MM)
# 7: PASTE DENSITY
# 8: MIXER KW
# 9: DILUTION SLURRY DENSITY
# 10: DILUTION SLURRY FLOW RATE(CU M/Hr)PUMP RPM  
# 11: SLUMP WATER FLOW RATE  (CU M/Hr) 
# 12: PASTE FLOW RATE CU M/Hr) 
# 13: PD discharge pressure(kg/cm2)
# 14: UG linepressure(kg/cm2 )
# 15: REMARKS

rows = [
    # --- image.png (SI 1-14: 12/08/2026 - 15/08/2026) ---
    ('12/08/2026', '11:00 PM', 'OPC', '9:1', 235, None, 39, 1.76, 1276, 0.7, 182, 10, 19, '12/08/2026 9:06 PM = 1801 m3; 2286-1801=485; 485+1083=1568 m3 | 11:38 PM - 02:37 AM Power fluctuation Electricity issue (12/08/26)'),
    ('13/08/2026', '2:45 AM', 'OPC', '9:1', 236, None, 38, 1.78, 1478, 0.2, 192, 1.4, 12, None),
    ('13/08/2026', '5:10 AM', 'OPC', '9:1', 237, None, 40, 1.77, 1377, 0.8, 180, 6.2, 20.2, None),
    ('13/08/2026', '6:30 AM', 'OPC', '9:1', 233, None, 39, 1.78, 1272, 2, 189, 12.3, 14, None),
    ('13/08/2026', '8:35 AM', 'OPC', '8:1', 236, None, 40, 1.74, 1072, 3, 191, 11, 16.9, '13/08/2026 6:30 AM: 2091-1083=1008 m3 + 1029 = 2037 m3'),
    ('14/08/2026', '05:55 AM', 'OPC', '8:1', 239, None, 39.4, 1.77, 1042, 0, 195, 12, 26.2, None),
    ('14/08/2026', '7:20 AM', 'OPC', '8:1', 255, None, 44, 1.8, 1200, 8, 220, 6.2, 18, None),
    ('14/08/2026', '9:30 AM', 'OPC', '8:1', 234, None, 40, 1.8, 1300, 4, 210, 8, 17, None),
    ('14/08/2026', '11:45 AM', 'OPC', '7:2', 246, 1.76, 44, 1.8, 1200, 9, 209, 5, 20, '14/08/2026 10:00 AM: 3340 - 1029 = 2311 m3 | 11:20 AM -> NN01 Near by blasting schedule'),
    ('14/08/2026', '3:45 PM', 'OPC', '7:2', 237, None, 44, 1.82, 1100, 5, 210, 5, 16, None),
    ('14/08/2026', '6:40 PM', 'OPC', '7:2', 240, None, 43, 1.7, 1200, 6, 215, 7, 14, None),
    ('14/08/2026', '9:00 PM', 'OPC', '7:2', 236, 2.08, 40, 1.8, 1207, 7, 212, 7, 16, None),
    ('14/08/2026', '8:10 AM', 'OPC', '8:1.5', 230, 2.00, 40, 1.7, 1196, 0, 194, 6, 17, '14/08/2026 10:00 PM'),
    ('15/08/2026', '9:00 PM', 'OPC', '8:1', 240, 1.95, 38, 1.78, 1169, 0, 190, 5, 17, 'Total: 24992 (3473 / -3777 / 304 / +575 / Shift 879)'),

    # --- image copy.png + image copy 2.png (17/08/2026 - 20/08/2026) ---
    ('17/08/2026', '3:05 AM', 'OPC', '8:1.5', 234, 1.8, 40, 1.8, 1325, 2.8, 246, 12, 16, 'Total m3 = 1800 m3 in Ratio 8:1.5 OPC (Alt sheet: 14/08/2026 Ratio changed at 9:09 PM, 3340 m3)'),
    ('17/08/2026', '4:55 AM', 'OPC', '8:1.5', 231, 1.8, 45, 1.8, 1262, 22.8, 243, 9, 26, None),
    ('17/08/2026', '10:55 PM', 'OPC', '8:1.5', 230, 1.7, 42, 1.8, 1250, 13, 207, 12, 21, None),
    ('17/08/2026', '08:30 PM', 'OPC', '8:1.5', 247, 1.7, 40, 1.8, 1250, 13, 219, 1, 18, None),
    # 3 extra rows from image copy 2.png (18/08/2026 morning)
    ('18/08/2026', '6:28 AM', 'OPC', '9:1', 236, 2.0, 42, 1.8, 1256, 0, 185, 9, 19, 'From alt sheet (image copy 2): 18/08/2026 - 5:50 AM, 1217 m3 / 2841 / 1624 m3, Cement cos 82 (31/51), Acculad 17 ton'),
    ('18/08/2026', '9:10 AM', 'OPC', '9:1', 240, None, 42, 1.8, 1256, 3, 237, 6, 21, 'From alt sheet (image copy 2)'),
    ('18/08/2026', '11:20 AM', 'OPC', '9:1', 244, 2.14, 42, 1.8, 1246, 4, 212, 10, 19, 'From alt sheet (image copy 2)'),
    # Overlapping 18/08/2026 afternoon/evening rows
    ('18/08/2026', '1:52 PM', 'OPC', '9:1', 235, 2.14, 42, 1.8, 1270, 3, 201, 3, 20, 'Total m3 = 1624 m3 in Ratio = 9:01 OPC'),
    ('18/08/2026', '3:00 PM', 'OPC', '9:1', 233, 1.95, 43, 1.8, 1266, 2.2, 198, 3, 18, 'Alt sheet: 18/08/2026 - 1:05 PM, 2841 m3 / 1217 / 1624 m3, 9:02 Ratio, 51 ton Cement but Acculad 20 ton discharge'),
    ('18/08/2026', '5:45 PM', 'OPC', '9:1', 237, 2.0, 42, 1.7, 1296, 4, 205, 9, 21, 'Alt sheet lists Ratio 9:2'),
    ('18/08/2026', '8:10 PM', 'OPC', '9:1', 238, 1.99, 40, 1.7, 1267, 4, 197, 4, 20, 'Alt sheet lists Ratio 9:2'),
    # 19/08/2026 PPC
    ('19/08/2026', '9:00 PM', 'PPC', '9:1', 238, 2.01, 40, 1.7, 990, 0.7, 228, 2, 13, 'Total m3 = 2007 m3 in 9:01 PPC'),
    ('19/08/2026', '11:28 PM', 'PPC', '9:1', 235, 1.95, 40, 1.8, 1280, 0, 210, 3, 12, None),
    ('19/08/2026', '7:00 AM', 'PPC', '9:1', 230, 2.13, 40, 1.8, 1246, 0, 205, 10, 21, 'Alt sheet: PPC 19/08/2026, Ratio 9:2, Shift-A Total 1180 (516 / 664), Total PPC m3 = 1180'),
    ('19/08/2026', '9:00 AM', 'PPC', '9:1', 234, 2.14, 40, 1.7, 1245, 0, 188, 4, 15, None),
    ('19/08/2026', '2:28 AM', 'PPC', '8:1', 237, 1.94, 40, 1.8, 1182, 2.36, 210, 6, 16, None),
    ('19/08/2026', '5:20 AM', 'PPC', '8:1', 239, 1.90, 40, 1.82, 1218, 0, 202, 5, 19, None),
    # 20/08/2026 PPC (1 extra row from image copy 2.png + 2 rows from image copy.png)
    ('20/08/2026', '12:28 AM', 'PPC', '9:1', 235, None, 41, 1.70, 1219, 0.02, 198, 4, 13, 'From alt sheet (image copy 2): Total PPC m3 = 1180 (time 4:00 AM to 2:00 AM); 8:1 Ratio last Volume - 2007 m3'),
    ('20/08/2026', '7:00 AM', 'PPC', '8:1', 236, 2.14, 40, 1.8, 1100, 0, 212, 10, 20, 'Total m3 = 1920 m3 in = 8:01 PPC'),
    ('20/08/2026', '9:00 AM', 'PPC', '8:1', 237, 1.94, 40, 1.8, 1174, 0, 195, 7, 21, None),

    # --- image copy 4.png (Sheet SI 21-44: 20/08/2026 - 25/08/2026) ---
    ('20/08/2026', '7:00 PM', 'PPC', '8:1.5', 237, 2.2, 40, 1.8, 1100, 0, 212, 10, 20, 'Total m3 - 1249 m3 in Ratio 8:1.5 in PPC'),
    ('20/08/2026', '8:30 PM', 'PPC', '8:1.5', 239, 2.2, 35, 1.7, 865, 0, 193, 4, 19, None),
    ('20/08/2026', '9:50 PM', 'PPC', '8:1.5', 236, 2.2, 40, 1.8, 1398, 0, 273, 6, 11, None),
    ('20/08/2026', '11:30 PM', 'PPC', '8:1.5', 236, 2.2, 40, 1.77, 1028, 0, 196, 4, 7, None),
    ('21/08/2026', '6:00 PM', 'PPC', '8:2', 236, 2.0, 40, 1.80, 1258, 0, 191, 10, 11, 'Total - 1284 m3 in Ratio 7:1.5'),
    ('21/08/2026', '7:30 PM', 'PPC', '8:2', 231, 2.1, 41, 1.82, 1054, 0, 206, 2, 7, None),
    ('21/08/2026', '9:20 PM', 'PPC', '8:2', 230, 2.0, 40, 1.79, 1420, 0, 199, 2, 12, None),
    ('21/08/2026', '11:20 PM', 'PPC', '8:2', 235, 2.0, 40, 1.88, 1390, 0, 190, 1, 7, None),
    ('21/08/2026', '01:20 AM', 'PPC', '7:1.5', 242, 2.0, 37, 1.76, 1420, 0, 189, 2, 11, 'C-Shift'),
    ('21/08/2026', '03:30 AM', 'PPC', '7:1.5', 236, 2.01, 40, 1.78, 973, 0, 193, 6, 10, 'Total - 810 m3 in 7:2'),
    ('23/08/2026', '2:30 PM', 'PPC', '7:1.5', 235, 2.10, 42, 1.76, 924, 0, 204, 6, 12, None),
    ('23/08/2026', '05:00 PM', 'PPC', '7:1.5', 240, 1.98, 40, 1.77, 1040, 0, 200, 8, 16, None),
    ('23/08/2026', '6:30 PM', 'PPC', '7:2', 237, 2.0, 40, 1.78, 1248, 0, 211, 1, 14, 'Total 1000 m3'),
    ('23/08/2026', '8:00 PM', 'PPC', '7:2', 236, 2.0, 40, 1.85, 1200, 0, 220, 6, 13, None),
    ('23/08/2026', '9:30 PM', 'PPC', '7:2', 235, 2.03, 40, 1.77, 1200, 0, 240, 3, 18, None),
    ('23/08/2026', '11:25 PM', 'PPC', '7:2', 235, 2.05, 40, 1.79, 1200, 0, 210, 3, 19, None),
    ('24/08/2026', '3:10 AM', 'PPC', '7:2.5', 234, 2.0, 42, 1.8, 1150, 1, 212, 4, 19, 'Ditto date on sheet with arrow to 24/08/2026'),
    ('24/08/2026', '4:55 AM', 'PPC', '7:2.5', 238, 1.99, 40, 1.8, 1220, 0, 260, 2, 17, '7:2.5 & 7:3 = 3714 m3'),
    ('24/08/2026', '07:10 AM', 'PPC', '7:2.5', 242, 2.04, 40, 1.70, 1220, 0, 198, 2, 12, None),
    ('24/08/2026', '9:00 AM', 'PPC', '7:2.5', 240, 2.34, 40, 1.7, 1024, 0, 206, 4, 9, None),
    ('24/08/2026', '11:15 AM', 'PPC', '7:3', 233, 2.25, 40, 1.79, 1370, 0, 203, 2, 13, None),
    ('24/08/2026', '01:00 PM', 'PPC', '7:3', 241, 2.15, 40, 1.77, 1420, 0, 201, 4, 20, None),
    ('24/08/2026', '11:20 PM', 'PPC', '7:3', 237, 2.01, 40, 1.8, 1300, 0, 197, 5, 18, None),
    ('25/08/2026', '2:30 PM', 'PPC', '7:3', 230, 2.06, 42, 1.8, 1300, 0, 218, 7, 21, None),

    # --- image copy 8.png (Sheet SI 45-51: 25/08/2026 - 26/08/2026; row 47 crossed out) ---
    ('25/08/2026', '9:30 PM', 'PPC', '7:2.5', 236, 2.0, 40, 1.78, 980, 0, 170, 5, 16, 'Total m3 = 1030 in Ratio 7:2.5'),
    ('25/08/2026', '11:00 PM', 'PPC', '7:2.5', 234, 1.9, 40, 1.73, 1100, 0, 200, 8, 17, None),
    ('26/08/2026', '5:00 PM', 'PPC', '7:2', 234, 2.1, 40, 1.78, 1057, 0, 205, 8, 18, None),
    ('26/08/2026', '07:00 PM', 'PPC', '7:2', 229, 2.06, 42, 1.80, 1010, 0, 213, 9, 18, None),
    ('26/08/2026', '09:00 PM', 'PPC', '7:2', 230, 2.00, 42, 1.82, 1120, 0, 225, 8, 21, None),
    ('26/08/2026', '1:00 AM', 'PPC', '7:2.5', 240, None, 42, 1.79, 992, 1.7, 197, 5, 7, None),

    # --- image copy 3.png (NS #06 (HW) P/UG: 29/08/2026 - 31/08/2026, SI 1-6) ---
    ('29/08/2026', '07:30 PM', 'PPC', '8:2.5', 238, 2.00, 40, 1.76, 1000, 0, 204, 6, 15, 'NS #06 (HW) P/UG | 352+1300=1652; 1652-2040 = 388 m3'),
    ('30/08/2026', '05:40 AM', 'PPC', '8:2.5', 239, 2.0, 40, 1.78, 1100, 0.9, 180, 2.66, 6.1, 'NS #06 (HW) P/UG'),
    ('31/08/2026', '07:40 AM', 'PPC', '8:2.5', 240, 2.06, 40, 1.80, 1200, 0.7, 206, 4.8, 22, 'NS #06 (HW) P/UG'),
    ('31/08/2026', '10:00 AM', 'PPC', '8:2.5', 231, 2.15, 42, 1.81, 1300, 0.8, 218, 5, 20, 'NS #06 (HW) P/UG'),
    ('31/08/2026', '2:45 PM', 'PPC', '8:2.5', 240, 2.3, 42, 1.78, 1350, 0.8, 210, 9, 20, 'NS #06 (HW) P/UG'),
    ('31/08/2026', '5:30 PM', 'PPC', '8:2.5', 240, 2.2, 42, 1.8, 1379, 0.8, 209, 4, 20, 'NS #06 (HW) P/UG'),

    # --- image copy 7.png (P/UG - NS #06 (HW) Base: 31/08/2026 - 02/09/2026, SI 1-10) ---
    ('31/08/2026', '9:45 PM', 'OPC', '8:2', 237, 2.0, 40, 1.74, 1100, 0, 206, 4, 8, 'P/UG - NS #06 (HW) Base | 3164-3609 = 445 + 1055 = 1500 m3'),
    ('31/08/2026', '01:00 AM', 'OPC', '8:2', 220, 2.10, 44, 1.82, 1090, 0, 225, 7, 25, 'P/UG - NS #06 (HW) Base | C SHIFT'),
    ('31/08/2026', '03:00 AM', 'OPC', '8:2', 240, 2.0, 42, 1.82, 1100, 0, 204, 10, 21, 'P/UG - NS #06 (HW) Base | Shift-C'),
    ('31/08/2026', '05:00 AM', 'OPC', '8:2', 232, 2.0, 40, 1.78, 950, 0, 211, 10, 24, 'P/UG - NS #06 (HW) Base | Shift-C'),
    ('01/09/2026', '03:00 AM', 'OPC', '8:2', 239, 2.2, 40, 1.7, 1208, 0, 209, 2, 9, 'P/UG - NS #06 (HW) Base'),
    ('01/09/2026', '05:20 AM', 'OPC', '8:2', 240, 2.1, 40, 1.8, 985, 0, 207, 4, 14, 'P/UG - NS #06 (HW) Base'),
    ('02/09/2026', '4:50 PM', 'OPC', '8:2', 239, 2.2, 40, 1.7, 1245, 0, 202, 0, 18, 'P/UG - NS #06 (HW) Base'),
    ('02/09/2026', '6:30 PM', 'OPC', '8:2', 237, 2.3, 40, 1.7, 1003, 0, 196, 8, 10, 'P/UG - NS #06 (HW) Base'),
    ('02/09/2026', '8:55 PM', 'OPC', '9:1', 240, 2.2, 40, 1.7, 1031, 0, 178, 5, 9, 'P/UG - NS #06 (HW) Base'),
    ('02/09/2026', '11:00 PM', 'OPC', '9:1', 240, 2.08, 40, 1.7, 1020, 0, 208, 6, 16, 'P/UG - NS #06 (HW) Base'),

    # --- image copy 5.png (NS #06 - (HW): 05/09/2026 - 06/09/2026, SI 1-16) ---
    ('05/09/2026', '11:30 AM', 'OPC', '9:1', 233, 2.4, 40, 1.7, 982, 0, 203, 3, 12, 'NS #06 - (HW)'),
    ('05/09/2026', '01:05 PM', 'OPC', '9:1', 223, 2.4, 40, 1.8, 1106, 2, 231, 7, 19, 'NS #06 - (HW)'),
    ('05/09/2026', '04:25 PM', 'OPC', '8:1.5', 233, 2.01, 42, 1.7, 1000, 0, 220, 7, 22, 'NS #06 - (HW)'),
    ('05/09/2026', '07:25 PM', 'OPC', '8:1.5', 228, 1.98, 43, 1.7, 1100, 0, 237, 11, 20, 'NS #06 - (HW)'),
    ('05/09/2026', '09:50 PM', 'OPC', '8:1.5', 230, 1.96, 42, 1.7, 1200, 0, 225, 6, 21, 'NS #06 - (HW)'),
    ('05/09/2026', '11:50 PM', 'OPC', '8:1.5', 228, 1.91, 40, 1.8, 1300, 0, 220, 5, 18, 'NS #06 - (HW)'),
    ('05/09/2026', '2:00 AM', 'OPC', '8:1', 233, 1.98, 40, 1.7, 1246, 0, 203, 4, 18, 'NS #06 - (HW)'),
    ('05/09/2026', '5:00 AM', 'OPC', '8:1', 235, 1.94, 40, 1.7, 1180, 0, 215, 7, 18, 'NS #06 - (HW)'),
    ('06/09/2026', '07:30 AM', 'OPC', '8:1', 230, 2.01, 43, 1.80, 1100, 0, 220, 8, 21, 'NS #06 - (HW)'),
    ('06/09/2026', '11:15 AM', 'OPC', '8:1', 238, 2.0, 42, 1.76, 1200, 0, 223, 8, 22, 'NS #06 - (HW)'),
    ('06/09/2026', '1:25 PM', 'OPC', '7:2', 240, 1.99, 40, 1.73, 1000, 0, 200, 4, 14, 'NS #06 - (HW)'),
    ('06/09/2026', '4:50 PM', 'OPC', '7:2', 230, 2.09, 40, 1.8, 992, 0, 215, 6, 20, 'NS #06 - (HW)'),
    ('06/09/2026', '07:05 PM', 'OPC', '7:2', 237, 2.0, 42, 1.79, 1200, 0, 233, 12, 18, 'NS #06 - (HW)'),
    ('06/09/2026', '9:00 PM', 'OPC', '7:2', 235, 2.12, 40, 1.7, 1300, 0, 234, 9, 20, 'NS #06 - (HW)'),
    ('06/09/2026', '11:00 PM', 'OPC', '9:1', 238, 2.26, 40, 1.77, 1150, 0, 210, 8, 19, 'NS #06 - (HW)'),
    ('06/09/2026', '1:05 AM', 'OPC', '9:1', 236, 2.20, 40, 1.76, 1240, 0.9, 235, 3, 17, 'NS #06 - (HW)'),

    # --- image copy 6.png (NS #06 - (HW) - STOPE: 06/09/2026 - 07/09/2026, SI 1-3) ---
    ('06/09/2026', '03:00 AM', 'OPC', '9:1.5', 230, 2.28, 43, 1.8, 1230, 0, 230, 9, 20, 'NS #06 - (HW) - STOPE'),
    ('06/09/2026', '05:00 AM', 'OPC', '9:1.5', 235, 2.01, 42, 1.79, 1231, 0.9, 232, 6, 16, 'NS #06 - (HW) - STOPE'),
    ('07/09/2026', '6:50 AM', 'OPC', '9:1.5', 235, 2.10, 44, 1.71, 1230, 0, 213, 2, 12, 'NS #06 - (HW) - STOPE'),
]

headers = [
    'SI N0.',
    'SAMPLE DATE ',
    'SAMPLE TIME ',
    'TYPE OF CEMENT ',
    'RATIO GBFS:CEMENT ',
    'SLUMP (MM)',
    'PASTE DENSITY',
    'MIXER KW',
    'DILUTION SLURRY DENSITY',
    'DILUTION SLURRY FLOW RATE(CU M/Hr)PUMP RPM  ',
    'SLUMP WATER FLOW RATE  (CU M/Hr) ',
    'PASTE FLOW RATE CU M/Hr) ',
    'PD discharge pressure(kg/cm2)',
    'UG linepressure(kg/cm2 )',
    'REMARKS',
]


def build_excel_and_csv() -> None:
    wb = openpyxl.load_workbook(EXCEL_PATH)
    ws = wb['Sheet1']

    if ws.max_row > 0:
        ws.delete_rows(1, ws.max_row)

    thin = Side(border_style='thin', color='BFBFBF')
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    header_fill = PatternFill(start_color='D9E1F2', end_color='D9E1F2', fill_type='solid')
    header_font = Font(name='Calibri', size=10, bold=True)
    data_font = Font(name='Calibri', size=10)

    for col_idx, h in enumerate(headers, start=1):
        cell = ws.cell(1, col_idx, h)
        cell.font = header_font
        cell.fill = header_fill
        cell.border = border
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)

    ws.row_dimensions[1].height = 32
    ws.freeze_panes = 'A2'

    for idx, r in enumerate(rows, start=1):
        excel_row = idx + 1
        full_row = (idx,) + r
        for col_idx, val in enumerate(full_row, start=1):
            cell = ws.cell(excel_row, col_idx, val)
            cell.font = data_font
            cell.border = border
            if col_idx in (2, 3, 5):
                cell.number_format = '@'
            else:
                cell.number_format = 'General'

            if col_idx == 15:
                cell.alignment = Alignment(horizontal='left', vertical='center', wrap_text=False)
            else:
                cell.alignment = Alignment(horizontal='center', vertical='center')

        ws.row_dimensions[excel_row].height = 19

    col_widths = {
        1: 8,
        2: 14,
        3: 13,
        4: 16,
        5: 19,
        6: 12,
        7: 14,
        8: 11,
        9: 22,
        10: 28,
        11: 22,
        12: 20,
        13: 24,
        14: 22,
        15: 60,
    }
    for c, w in col_widths.items():
        ws.column_dimensions[get_column_letter(c)].width = w

    wb.save(EXCEL_PATH)

    with open(CSV_PATH, 'w', newline='', encoding='utf-8') as f:
        writer = csv.writer(f)
        writer.writerow(headers)
        for idx, r in enumerate(rows, start=1):
            writer.writerow(['' if v is None else v for v in ((idx,) + r)])

    print(f'Successfully wrote {len(rows)} rows to {EXCEL_PATH.name} and {CSV_PATH.name}')


if __name__ == '__main__':
    build_excel_and_csv()
