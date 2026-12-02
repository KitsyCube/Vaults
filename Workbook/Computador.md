## To Do
- [ ] Medscheme registrations
- [ ] Medshield registrations
- [ ] Sizwe Springmed - new login needed.
- [ ] Keyhealth Springmed - password expired.


## Excel Automation

> [!todo] To-do
> MISC:
> - [ ] Windemere is the one with a different datasheet layout
> - [ ] Replace wsOut with proper named ws’Worksheet’ when available
> - [ ] Have a check for any claims that need seeing to, such as those that have bean paid only in a later month, but the user doesn’t check usually. So change worksheet tab colour to red or suches.
> - [ ] Ask pharmacies up to what difference in Claim - Paid do they not care for? Easy to change this in macro. Default R15.
> - [ ] Make the backup function work on the active page so it can work anywhere.
> - [x] Make varianced error column to be a function of (claim - paid), before it adds in headers.
> - [x] Make all varianced error have their paid column be a VLookup. This will also prevent accidental double statement downloads changing payments unduly.
> - [ ] Include a more robust check on if paid column was manually entered,,, somehow. Maybe check if it is a function or not?
> - [x] Change the master range to be just "master" instead of "master_2", for slightly easier set-up.
> - [ ] Set the minimum amount of variance to be variable, instead of hardcoded.
> - [ ] Auto input reason for variance to be "awaiting remit" for certain groups, if there isn't already a reason.
> - [ ] Fix when using macro to create an empty line at the top if there isn't.
> - [ ] Building output, it adds original row that was there, then an empty row in the start( which might not be working anyways?), then in the loop for outputting it doesn't if it's the first header? Can just combine that to the loop.
> - [ ] Add dropdown filtering at top encompassing the sheet.
> - [ ] Add more auto backups instead of only two.
> - [ ] Make oldBACKUP only delete if there is a newBACKUP.
> - [ ] Only let Main macro be used if there are any group names.
> - [ ] Auto refresh Master table every time you go onto a sheet that's not for data.
> - [ ] Should be an easy macro new for new MEDSCHEME layout.
> - [ ] Create a MACRO HOLDER excel sheet, that will replace the 'Personal' one being used now.
> - [ ] Create Medical Aid scheme code table in MACRO HOLDER that macros use, instead of it being in code, so it is easily edited. 
> - [ ] Main macro to use Medical Aid scheme code table. Be sure to turn it into an array then use it.
> - [ ] Auto "Waiting for remits via email" for unpaid in select groups.
> - [ ] After the macro runs, filter normally to leave out fully paid claims, for user to start querying.
> - [ ] Have reference tables have an extra column that includes the stated reason if there is one, coming from file prep macro. Less querying. :3 
> - [ ] Have reference tables have an extra column of where the data comes from ( mostly filename ), so it is easy to check for querying from the file directly, in cases where the site doesn’t work or doesn’t have them.

> [!NOTE] DATA SHEET:
> - [ ] Auto transfer available queries. Make sure to delete current month's queries if there are, before transferring.
> - [ ] Update data in MASTER table at the start of the process.
> - [ ] If there is a duplicate reference number in MEDIKREDIT, check if using / adding that will make it closer to fully paid.

> [!NOTE] AGE SHEET:
>  - [ ] Add age macro to function at the end of the Main macro.
>  - [ ] Age macro has the columns be variabled, so can change as needed.
>  - [ ] Age macro figures it's "Medical Aid Figures" month part and it's sheet name by the current sheet the Main macro is being used in.
>  - [ ] Auto make a report. Remember to keep cells formatting.
>  - [ ] When making AGE worksheet macro, have it be an auto updating function instead of a one-time addition. 
>  - [ ] Age macro to use Medical Aid scheme code table, instead of using the structure of the data sheet.
>  - [ ] Start of Age Sheet ( if any are true, start process ):
>  	- If current sheet is an age sheet 
>  	- If current sheet is the data sheet 
>  		- If data sheet has an age sheet already go there first
> 	- Error MsgBox, not selected compatible worksheet, check to see if user wants make a report of latest data sheet or if it was mistake. Oops.

> [!note] PREPARE WORKBOOK:
> - [ ] Extend age sheet totals ranges one above and below.
> - [ ] Enable query properties of Master table: "Refresh data when opening the file", maybe?
> - [ ]  Delete each connection from Query if table if is not there.
> - [ ] Starts the check of if the workbook is fully prepared when opening the file, then asks if want to prepare it.
> - [ ]  Make sure the print tiles/rows are correct for Banking and Queries
> - [ ] Deletes queries not in use / list it makes.
> - [ ] For each query in workbook loop, use something like i = i + 1 and start from that in the index number of queries, if possible.

> [!question] Ideas
> - Give list of functions as you open workbook? ( might only be actually time-saving when integrated to work with outside of excel ... )
> - When making AGE worksheet macro, disable ( simply copy its value then paste may be easiest if possible? ) the auto updating function for any AGE worksheets older than three months from active AGE worksheet. 
> - Change sorting to be from a fixed, sorted list? Then don't need to do the whole grouping thing. 
> - Make { ComputeValue } function be able to handle any amount of values, not just three, and maybe which operators between.
> - Auto correct perfectly doubled paids?
> - Make a 'CONFIG — EDIT THESE AS NEEDED' that both macros use.
> - Master lookup table might not work overall? Could have conflicts, works fine with Youngs and Hibberdene, not sure with the rest. 
> - Put Age Analysis Copy into Computador workbook for copying from. ( Only if the opening and closing when running the macro to copy from it doesn't produce any lag )
> - Change (name)Exists booleans and their checks to be simpler / just check for the name instead of needing the boolean.
> - Change ‘masterRefs’ variable into something more standardized for constants?
> - Prompt to copy Age Analysis from a separate worksheet if there is none available.

## Files Prep/Extraction Automation

> [!info] To-do
> - [ ] Have a macro change − to -.
> - [ ] Remove leading zeroes in reference column.

> [!NOTE] Ideas
> - Goes through each excel file in the folder, discerns which medical aid/macro it needs, then puts all usable information into a separate excel file with: reference - claim - paid - reason ( if possible ) ; Medical aid or such - Statement Date - Statement Total. Then onto the next file, inserting usable information into the same separate excel file.
> 
> Pharmacies:
> - Universal 
> 	- CGMS
> 	- Massmart

## Email Automation

> [!NOTE] To-do : /
> - Add Outlook organize rules for:
> 	- [ ] Audits
> 	- [ ] One Time Pins / OTPs
> 	- [ ] Medisport
> 	- [ ] Bonitas
> - [ ] Auto download pdf/csv, sort to right place. Some Pharmacies have some data emailed that we usually download, doing this will take some time away from download.  : >
> - [ ] When downloaded, check what Pharmacy it belongs to and move it to it's folder
> - [ ] When downloaded, check what Pharmacy it belongs to and move the email it came from to that folder in Outlook.

> [!question] Look into / Ideas
> - [ ] Sort / Organize email by recipient
> - [ ] Look into VBA with classic outlook

## Workflow adjustments

> [!NOTE] Must be aware/change
> - When inserting banking, be aware of statement date and put in correct month, even if you must make the next month's section. As well as be aware of payments in statements. If the statement is for July, but you only see June payments, usually happening in early month statements, put that July statement's banking in June.

## Statement Download Automation

> [!success] Can?
> - Bestmed
> - Camaf
> - Medihelp
> - Medimed
> - Mediscor ( maybe )
> - Medshield

> [!fail] Cannot
> - 

## Company

> [!NOTE] Ideas
> Site for pharmacies to look at their information whenever?



## Miscellaneous

> [!NOTE] 
> - [ ] Make menu macro more re-useable, and pretty-ify it.
> - [ ] Make different types of menus that is called as an option, i.e.:
>       ShowListMenu(ByVal simpleMenu As String, ByVal selectionList As Variant) As String
