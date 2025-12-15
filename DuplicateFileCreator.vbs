' DuplicateFileCreator.vbs
' This script allows the user to drag and drop a file, then creates duplicates of it.
 
' Check if the script was called with a dropped file
If WScript.Arguments.Count = 0 Then
    MsgBox "Please drag and drop a file onto this script.", vbExclamation
    WScript.Quit
End If
 
' Get the path of the file that was dragged
Dim filePath
filePath = WScript.Arguments.Item(0)
 
' Check if the file exists
If Not CreateObject("Scripting.FileSystemObject").FileExists(filePath) Then
    MsgBox "The selected file does not exist.", vbCritical
    WScript.Quit
End If
 
' Ask the user how many duplicates they want
Dim numDuplicates
numDuplicates = InputBox("How many duplicates of this file do you want to create?", "Number of Duplicates", "1")
 
' Validate the user input
If Not IsNumeric(numDuplicates) Or numDuplicates < 1 Then
    MsgBox "Please enter a valid positive number.", vbExclamation
    WScript.Quit
End If
 
' Get the folder where the file is located
Dim fso, folderPath, fileName, fileExtension
Set fso = CreateObject("Scripting.FileSystemObject")
folderPath = fso.GetParentFolderName(filePath)
fileName = fso.GetFileName(filePath)
fileExtension = fso.GetExtensionName(filePath)
 
' Create the requested number of duplicate files
Dim i, newFilePath
For i = 1 To numDuplicates
    ' Generate a new filename with a suffix like "_copy1", "_copy2", etc.
    newFilePath = folderPath & "\" & fso.GetBaseName(fileName) & "_copy" & i & "." & fileExtension
    ' Copy the file to the new location
    fso.CopyFile filePath, newFilePath
    ' Inform the user of the copy creation
    ' MsgBox "Created copy: " & newFilePath, vbInformation
Next
 
MsgBox "Finished creating " & numDuplicates & " duplicate(s).", vbInformation
