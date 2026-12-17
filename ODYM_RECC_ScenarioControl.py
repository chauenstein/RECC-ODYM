# -*- coding: utf-8 -*-
"""
Created on Jan 5th, 2020, as copy of RECC_ScenarioControl_V2_2.py

@author: spauliuk

File ODYM_RECC_ScenarioControl.py

Script that modifies the RECC config file to run a list of scenarios and executes the RECC
main script for each scenario config.

2026-11-11, Marcel Geller:
    - Config cells are found by their label (column C of the config sheet) instead of fixed
      cell addresses, so new parameter rows no longer shift the targets.
    - Columns of the scenario list sheet are read by their header in row 3. Every header must
      match a switch, an index aspect or a version column, or be listed in IGNORED_COLUMNS.
    - Parameter versions (1_F, 2_S) are switched per scenario via the columns in VERSION_COLUMNS.
    - Settings in FIXED_SETTINGS are written in every scenario (split_by_market_share = True).
    - Before any model run, all scenarios are checked: labels found, parameter files exist,
      lifetime extension matches the wei35 file tag, run names unique.
    - ODYM_RECC_Main.py is a flat script (no main() function). Each scenario runs it in its own
      Python process, so all memory is returned to the system after every run and a long batch
      does not accumulate memory. The peak memory of each run is written to ResultFolders.xlsx.
    - The result folder is renamed to <Regional scope>__<Group>__<timestamp>,
      e.g. REMod_EU_5R_192scenarios__1_Bal_wei35_FYI_EoL_ULD_LTE_MPR__2026_11_11__15_20_3.
    - ResultFolders.xlsx is written after every run, so a crash keeps the list of finished runs.

2026-12-04: RUN_ONLY runs only the named scenarios (column Group), e.g. for a test set.
"""

# Import required libraries:
import os
import sys
import json
import tempfile
import subprocess
import datetime
import openpyxl

import RECC_Paths # Import path file

# =============================================================================
# CONFIG
# =============================================================================
#ScenarioSetting, sheet name of RECC_ModelConfig_List.xlsx to be selected:
#ScenarioSetting = 'Test'
#ScenarioSetting = 'Buildings_Global_Config_list'
#ScenarioSetting = 'CM_20250123_base_pav_reb_nrb'
ScenarioSetting = 'REMod_PV_5R'     # scenario sheet name in RECC_ModelConfig_List.xlsx
SheetName       = 'RECC_CE_REMod'   # config sheet name in RECC_Config.xlsx

DRY_RUN         = False   # True: check all scenarios and stop before writing the config or running the model
CHECK_ONLY_ROWS = None   # e.g. 3: run only the first 3 scenarios of the sheet (None = all)
RUN_ONLY        = None   # all scenarios; test set 2026-12-09: ['1_Bal_wei25_noCE', '1_Bal_wei35_FYI_EoL_ULD_RUS_LTE_MPR', '2_Elek_wei25_noCE', '2_Elek_wei35_LTE', '3_H2_wei35_FYI_EoL_ULD_RUS_LTE_MPR']

HEADER_ROW      = 3       # row with the column headers in the scenario list sheet
FIRST_DATA_ROW  = 4
NAME_COLUMN     = 'Group'          # run name, used for the result folder
SCOPE_COLUMN    = 'Regional scope' # written to D7 of the config sheet

# Settings written in every scenario, whatever the list sheet says
FIXED_SETTINGS  = {'split_by_market_share': 'True'}

# List-sheet columns that set a parameter version (column E of the parameter list)
VERSION_COLUMNS = {'Version_1_F': '1_F_RECC_FinalProducts_industry',
                   'Version_2_S': '2_S_RECC_FinalProducts_industry'}

# List-sheet columns that set an index selector (column G of the index table).
# G28 and G36 hold '=G30' in the config file; openpyxl loses formula results on saving,
# and the main model reads the file with data_only=True, so both are written as values.
INDEX_COLUMNS   = {'RegionSelect':            ['Region_Focus'],
                   'Sectors':                 ['Sectors'],
                   'Products':                ['Good', 'ManufacturingProcess', 'Industry'],
                   'NonresidentialBuildings': ['NonresidentialBuildings'],
                   'Regions32goods':          ['Regions32goods']}

# List-sheet columns that are not written to the config
IGNORED_COLUMNS = {NAME_COLUMN, SCOPE_COLUMN, 'PlotResolution', 'Scenario Number'}

# Lifetime extension must go together with a wei35 1_F file (see ODYM_RECC_Main.py, PV lifetime scenario)
LTE_SWITCH      = 'Include_REStrategy_LifeTimeExtension'
LTE_FILE_TAG    = 'wei35'

ConfigFile      = os.path.join(RECC_Paths.data_path, 'RECC_Config.xlsx')
ListFile        = os.path.join(RECC_Paths.data_path, 'RECC_ModelConfig_List.xlsx')
MainScript      = os.path.join(RECC_Paths.recc_path, 'ODYM_RECC_Main.py')
ResultListFile  = os.path.join(RECC_Paths.results_path, 'ResultFolders.xlsx')


# =============================================================================
# FUNCTIONS
# =============================================================================
def read_scenarios(sheet):
    """Return the list of scenarios as dicts {header: value}, read by the header row."""
    headers = {}
    for col in range(1, sheet.max_column + 1):
        h = sheet.cell(HEADER_ROW, col).value
        if h is not None:
            if h in headers.values():
                raise ValueError(f"Duplicate column header '{h}' in sheet {ScenarioSetting}.")
            headers[col] = h
    scenarios = []
    row = FIRST_DATA_ROW
    while sheet.cell(row, 3).value is not None:   # column C (Regional scope) ends the list, as before
        scen = {h: sheet.cell(row, col).value for col, h in headers.items()}
        scen['_row'] = row
        scenarios.append(scen)
        row += 1
    return scenarios


def config_rows(ws):
    """Map the labels in column C of the config sheet to their row, up to 'End of file'.
    Rows below 'End of file' (excluded parameters) are not searched."""
    rows, dupes = {}, set()
    for r in range(1, ws.max_row + 1):
        if ws.cell(r, 2).value == 'End of file':
            break
        label = ws.cell(r, 3).value
        if isinstance(label, str):
            if label in rows:
                dupes.add(label)   # e.g. 'Descriptor'; only a problem if the script needs that label
            rows[label] = r
    for label in dupes:
        rows.pop(label)
    return rows


def check_scenario(scen, rows, param_location):
    """Raise if a scenario cannot be written or would mix lifetimes. Returns the list of problems."""
    problems = []
    name = scen.get(NAME_COLUMN)
    if not name:
        problems.append('no run name in column ' + NAME_COLUMN)
    for header, value in scen.items():
        if header == '_row' or header in IGNORED_COLUMNS or value is None:
            continue
        if header in VERSION_COLUMNS:
            par = VERSION_COLUMNS[header]
            loc = param_location.get(par, 'default')
            folder = RECC_Paths.data_path if loc in (None, 'default') else os.path.join(RECC_Paths.data_path, loc)
            fname = f"{par}_{value}.xlsx"
            if not os.path.isfile(os.path.join(folder, fname)):
                problems.append(f"parameter file not found: {os.path.join(folder, fname)}")
        elif header in INDEX_COLUMNS:
            for aspect in INDEX_COLUMNS[header]:
                if aspect not in rows:
                    problems.append(f"index aspect '{aspect}' not found in {SheetName}")
        elif header not in rows:
            problems.append(f"column '{header}' has no matching label in column C of {SheetName}")
    # lifetime check
    lte_on   = str(scen.get(LTE_SWITCH)) == 'True'
    ver_1F   = str(scen.get('Version_1_F'))
    ver_2S   = str(scen.get('Version_2_S'))
    if lte_on != ver_1F.endswith(LTE_FILE_TAG):
        problems.append(f"{LTE_SWITCH} = {scen.get(LTE_SWITCH)} does not match 1_F version '{ver_1F}'")
    if ver_1F != ver_2S:
        problems.append(f"1_F version '{ver_1F}' and 2_S version '{ver_2S}' differ")
    return problems


def write_config(wb, scen, rows):
    """Write one scenario into the config workbook (in memory)."""
    wb['Cover']['D4'] = SheetName
    ws = wb[SheetName]
    ws['D7'] = scen[SCOPE_COLUMN]
    for header, value in scen.items():
        if header == '_row' or header in IGNORED_COLUMNS or value is None:
            continue
        if header in VERSION_COLUMNS:
            ws.cell(rows[VERSION_COLUMNS[header]], 5).value = value     # column E: Version
        elif header in INDEX_COLUMNS:
            for aspect in INDEX_COLUMNS[header]:
                ws.cell(rows[aspect], 7).value = value                  # column G: Selector
        else:
            ws.cell(rows[header], 4).value = value                      # column D: Value
    for label, value in FIXED_SETTINGS.items():
        ws.cell(rows[label], 4).value = value


def save_result_list(records):
    book = openpyxl.Workbook()
    ws1 = book.active
    ws1.title = 'ResultFolders'
    header = ['Run name', 'Result folder', 'Status', 'Version_1_F', 'List row', 'Peak memory (GB)', 'Duration (s)', 'Finished']
    for j, h in enumerate(header):
        ws1.cell(row=3, column=j + 4).value = h
    for i, rec in enumerate(records):
        for j, h in enumerate(header):
            ws1.cell(row=i + 4, column=j + 4).value = rec.get(h)
    book.save(ResultListFile)


# =============================================================================
# MAIN
# =============================================================================
ModelConfigListFile  = openpyxl.load_workbook(ListFile)
ModelConfigListSheet = ModelConfigListFile[ScenarioSetting]
Scenarios = read_scenarios(ModelConfigListSheet)
if CHECK_ONLY_ROWS is not None:
    Scenarios = Scenarios[:CHECK_ONLY_ROWS]
if RUN_ONLY is not None:
    missing = [n for n in RUN_ONLY if n not in [s.get(NAME_COLUMN) for s in Scenarios]]  # names not in the sheet
    if missing:
        raise ValueError(f"RUN_ONLY names not found in column {NAME_COLUMN}: {missing}")
    Scenarios = [s for s in Scenarios if s.get(NAME_COLUMN) in RUN_ONLY]  # keeps the sheet order
print(f"{len(Scenarios)} scenarios read from sheet {ScenarioSetting}.")

# Check every scenario before the first model run
cfg_check = openpyxl.load_workbook(ConfigFile)
Rows = config_rows(cfg_check[SheetName])
for label in FIXED_SETTINGS:
    if label not in Rows:
        raise ValueError(f"Fixed setting '{label}' not found in column C of {SheetName}.")
ParamLocation = {label: cfg_check[SheetName].cell(r, 12).value for label, r in Rows.items()}  # column L: Location
AllProblems = {}
names = [s.get(NAME_COLUMN) for s in Scenarios]
dupes = {n for n in names if names.count(n) > 1}
for scen in Scenarios:
    p = check_scenario(scen, Rows, ParamLocation)
    if scen.get(NAME_COLUMN) in dupes:
        p.append('run name is not unique')
    if p:
        AllProblems[f"row {scen['_row']} ({scen.get(NAME_COLUMN)})"] = p
if AllProblems:
    for k, v in AllProblems.items():
        print(k + ': ' + '; '.join(v))
    raise ValueError(f"{len(AllProblems)} scenario(s) failed the check. Nothing was run.")
print('All scenarios passed the check.')
del cfg_check
if DRY_RUN:
    print('DRY_RUN = True: stopping before writing the config or running the model.')
    raise SystemExit

# Run all scenarios
# Code executed in the child process: runs the main script and reports the result folder name
# and the peak memory of that process to a small JSON file.
CHILD_CODE = r"""
import sys, json, runpy, resource
ns = runpy.run_path(sys.argv[1], run_name='__recc_scenario__')
peak = resource.getrusage(resource.RUSAGE_SELF).ru_maxrss
peak_bytes = peak if sys.platform == 'darwin' else peak * 1024   # macOS reports bytes, Linux kB
with open(sys.argv[2], 'w') as f:
    json.dump({'Name_Scenario': ns['OutputDict']['Name_Scenario'], 'peak_bytes': peak_bytes}, f)
"""
ChildEnv = dict(os.environ, MPLBACKEND='Agg')   # no figure windows from the child process

ResultRecords = []
for n, scen in enumerate(Scenarios):
    RunName = scen[NAME_COLUMN]
    Scope   = scen[SCOPE_COLUMN]
    print(f"\n===== Scenario {n + 1}/{len(Scenarios)}: {RunName} =====", flush=True)
    mywb = openpyxl.load_workbook(ConfigFile)
    write_config(mywb, scen, Rows)
    mywb.save(ConfigFile)
    del mywb

    rec = {'Run name': RunName, 'Version_1_F': scen.get('Version_1_F'), 'List row': scen['_row']}
    t0 = datetime.datetime.now()
    fd, InfoFile = tempfile.mkstemp(suffix='.json')
    os.close(fd)
    LastLines = []
    try:
        # run the ODYM-RECC model in its own Python process; its output is passed through to this console
        proc = subprocess.Popen([sys.executable, '-c', CHILD_CODE, MainScript, InfoFile],
                                cwd=RECC_Paths.recc_path, env=ChildEnv,
                                stdout=subprocess.PIPE, stderr=subprocess.STDOUT, text=True, bufsize=1)
        for line in proc.stdout:
            print(line, end='', flush=True)
            LastLines = (LastLines + [line.rstrip()])[-5:]
        proc.wait()
        if proc.returncode != 0:
            raise RuntimeError(' | '.join(l for l in LastLines if l))
        with open(InfoFile) as f:
            info = json.load(f)
        rec['Peak memory (GB)'] = round(info['peak_bytes'] / 1e9, 2)
        OldName = info['Name_Scenario']   # e.g. REMod_EU_5R_192scenarios__2026_11_11__15_20_3__ind__FYI_...
        TimeString = '__'.join(OldName[len(Scope) + 2:].split('__')[0:2])   # e.g. 2026_11_11__15_20_3
        NewName = Scope + '__' + RunName + '__' + TimeString
        OldPath = os.path.join(RECC_Paths.results_path, OldName)
        NewPath = os.path.join(RECC_Paths.results_path, NewName)
        if os.path.isdir(OldPath) and not os.path.exists(NewPath):
            os.rename(OldPath, NewPath)
            rec['Result folder'] = NewName
            rec['Status'] = 'ok'
        else:
            rec['Result folder'] = OldName
            rec['Status'] = 'ok, folder not renamed'
    except Exception as err:
        rec['Status'] = 'FAILED: ' + str(err)[-300:]
        print('Scenario failed: ' + rec['Status'], flush=True)
    finally:
        if os.path.exists(InfoFile):
            os.remove(InfoFile)
    rec['Duration (s)'] = round((datetime.datetime.now() - t0).total_seconds())
    rec['Finished'] = datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')
    if 'Peak memory (GB)' in rec:
        print(f"Peak memory of this run: {rec['Peak memory (GB)']} GB, duration {rec['Duration (s)']} s", flush=True)
    ResultRecords.append(rec)
    save_result_list(ResultRecords)

failed = [r for r in ResultRecords if r['Status'].startswith('FAILED')]
print(f"\nDone: {len(ResultRecords) - len(failed)} of {len(ResultRecords)} scenarios ran. List in {ResultListFile}.")
for r in failed:
    print('  ' + r['Run name'] + ': ' + r['Status'])
#
#
