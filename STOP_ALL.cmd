@echo off
call "%~dp0Allocation\STOP_MASTER.cmd"
call "%~dp0MIS\STOP_MASTER.cmd"
type nul > "%~dp0Reports\STOP_MONTH_WISE.flag"
for %%N in (NOVITA SUMIT ANKIT PRATHAM GEETANJALI BHAVESH_KOTRIK SWAPNIL) do type nul > "%~dp0Allocation\STOP_Office_%%N.flag"
echo Stop requested. Save and close the Excel workbooks.
pause
