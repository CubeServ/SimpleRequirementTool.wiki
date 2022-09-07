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
10. Decide in which cells you want to specify the fontsizes for the headings. You need six cells, name this cells fontSizeLevel1 to fontSizeLevel6. Enter numbers there. You may start with 24 for fontSizeLevel1, 14 for fontSizeLevel2 and 11 for all others. 
11. Decide in which cell the number of the last created unique ID shall be stored. Name this cell lastID.
12. Create a sheet wher you want to store the requirements. Name it as you like.
13. Add new headers in row 10 (Or in the row specified by the constant lngHeaderRow. In the following it is assumed that you add all header texts in the row that is specified in constant lngHeaderRow. This is currently 10, because this gives 9 columns at the top that you can fill with whatever content you need.
14. Add a header text for the unique ID in column 1 (Or in the column specified by the constant lngIDColumn). You can name it as you want. You may see A, B, C, ... for the columns. In that case A is column 1, B column 2, ...
15. Add a header text for the heading numbers (1, 1.1, 3.2.1 ...) in column 2 (Or in the column specified in constant lngGliederungColumn). You can name it as you want. 
16. Add a header text for the requirements in column 3 (Or in the column specified in constant lngAnforderungColumn). You can name it a you want.
17. Add a header text for the details of the requirements (This will be printed in brackets in the Word export) in column 4 (Or in the column specified in constant lngDetailColumn). You can name it as you want.
18. Column 5 is currently not used by the macros. The experience is, that it helps to have a column with comments regarding the handling of the requirement. In that case you can call it comment. The contentof this column will not be accessed by the Macros and not be exported to Word. So enter whatever heading text you want in column 5.
19. Add a header text for the internal information of the layer in column 6 (Or in the column specified in constant lngEbeneColumn). You can name it as you want.
20. Add a header text for the internal information of the status regarding development and tests in column 7 (Or in the column specified in constant lngStatusColumn). You can name it as you want.
21. Add a header text for the internal information of the status of the requirement itself in column 8 (Or in the column specified in constant lngReqStatusColumn). You can name it as you want.
22. Add a new tabstrip with documentation. Refer to the wiki page Documentation on what to enter here.

The columns specified in 19 to 21 are used internally. You may make this columns small or invisible or protect the content, as it should not be edited by the user.

If you did this, the new context menu items will only be shown if you run the macro that adds it. You may want to have this done automatically. For this make a double click on your worksheet in the VBA explorer and add the code from SimpleRequirementToolWorksheetCode.cls:

    Private Sub Workbook_Open()
      ' Rainer Winkler CubeServ 13.March.2012
      ' Add menut items to the context menu
      RequirementFunctions.AddSimpleReqMenuToConextMenu
      RequirementFunctions.NeuesMenue
      ' Der Schutz muss so sein, dass das Makro die ID ändern darf
      ' Darum wird der Schutz hier auch dann gesetzt, wenn er dieses bereits ist
      RequirementFunctions.BlattEinstellungenSchuetzen
    End Sub
    Private Sub Workbook_BeforeClose(Cancel As Boolean)
      ' Rainer Winkler CubeServ 13.March.2012
      ' Remove the menu items when the workbook is closed
      ' It is save to run this method manually. But it may remove context menu items from other projects too
      RequirementFunctions.ResetContextMenuChanges
      RequirementFunctions.NeuesMenueLoeschen
    End Sub

Refer to the official Microsoft documentation "Automatically run a macro when opening a workbook" (https://support.office.com/en-us/article/automatically-run-a-macro-when-opening-a-workbook-1e55959b-e077-4c88-a696-c3017600db44)

The internally used version has some further convenience coding to make sure that the fields with settings are always protected. This will lead to an error message whenever you open the file. You may outcomment the problematic coding. For this go to 

    Sub BlattEinstellungenSchuetzen()
      ' Rainer Winkler CubeServ 13.03.2012
      ' Die ID wird vom Makro hochgezählt, darum darf der Schutz nur für den Anwender gelten
      ActiveWorkbook.Sheets("Einstellungen").Protect UserInterfaceOnly:=True
      ' ActiveSheet.Protect UserInterfaceOnly:=True
    End Sub

and outcomment the ActiveSheet statement by adding a '

Congratulations! You successfully created your first SimpleRequirementTool Excel file. You should have needed about 30 minutes do to this. You know exactly what is in the file and you can use any Excel template that has the look and feel that is commonly used in your company.

Not working? Search whether your problem is described in one of the open or closed issues. If not, just open a new one.