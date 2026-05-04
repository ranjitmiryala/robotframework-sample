*** Settings ***
Documentation    Month-End Close — Phase 1 Demo
Library          keywords.MonthEndKeywords

*** Variables ***
${EXCEL_PATH}    C:\\Users\\ranji\\Downloads\\Month-end Schedule-rmiryala.xlsx

*** Test Cases ***
Phase 1 - Read Excel Config
    [Documentation]    Reads PC000000001 Z_ACTUAL parameters from Excel
    ${param_list}=     Read Excel Config    ${EXCEL_PATH}
    Log    ${param_list[0]['ProfitCenter']}
    Log    ${param_list[0]['AsOfDate']}
    Log    ${param_list[0]['Variant']}
    Log    ${param_list[0]['FinancialYear']}
    Log    ${param_list[0]['FinancialPeriod']}