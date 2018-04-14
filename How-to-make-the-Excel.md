The following is noted from a German new Excel 2013 version. So there may be some slightly different wordings or other in other versions. But it should work in most currently used applications, as the application itself was used since 2012.
1. Close all other Excel application when you do the following. This prevents confusion with other Modules because all will be shown in the Developer tools. Later on you can use this Excel together with other Excels.
2. Create an empty Excel file with the extension .xlsm (Excel with Macros). You can do this by opening Excel and saving the empty table to an Excel worksheet with Macros.
3. Make the Tab "Developer Tools" visible
4. Click on Code -> Visual Basic
5. Go to file -> import and import the file named RequirementFunctions.bas
6. Run the Macro KontextmenueErgaenzen once. This adds new topics to the context menu. You do this only once. It is remembered after you saved the file.
7. Save you changes
8. Make a new tab where you enter "Settings", you may name it as you want
9. Decide in which cell you want to specify the prefix that makes the ID of the requirements searchable. Name this cell prefixForID.
10. Decide in which cell the number of the last created unique ID shall be stored. Name this cell lastID.

