Make a new tabstrip in the Excel template you create and name it as you like (For instance Documentation).

Add the following cells
# Functions to be called via context menu
## Entering an unique ID
For this there are two fields in this Excel file. In one a fixed prefix has to be entered. This should be specific enough to make the ID "searchable". Searchable means, that a search in files or code should only return the searched for requirements and nothing else. The other field remembers the last used number for the ID. You may enter an underscore at the end of the prefix.

To add a new ID click into the correct cell (It has to be empty) and choose the menu item from the context menu.
## Insert headings
Choose one of the menu items heading 1 to 5 from the context menu
## Actualize the numbering of headings
Choose the menu item "Caption numbering refresh from the context menu
## Mark a line as requirement
Choose Requirement in the context menu. This will be done automatically if you assign an ID
## Change the status of an requirement
Choose the appropriate menu item from the context menu
## Change the status of an implementation
Choose the appropriate menu item from the context menu
## Mark an entry as comment
Choose the appropriate menu item from the context menu
## Export requirements to Word
The requirements can be exported as html file by choosing "Export requirements to file" from the context menu

You can automatically enter a dot at the end of the requirements. This allows to enter requirements in Excel without final dot, but still have a readable Word document.

You can automatically add the ID of the requirement to the export.

To import into Word: I use .doc as file extension (even if the content is html). Then I use a Word file with the formatting I need. I delete everything except the first heading of highest level and an empty paragraph (This helps to solve some strange problems I have other wise). To import I click into the empty paragraph and choose in Word Insert -> Text from file. The first heading of the imported content has then a number with wrong size. I delete this line and change the heading I intentionally left before importing, so that everything is fine therafter (!). The numberings of the heading should than be as in the Excel file.

Do not forget to write in the Word document, that it contains only imported text. Each changes have to be done in the Excel with the requirements themself.



