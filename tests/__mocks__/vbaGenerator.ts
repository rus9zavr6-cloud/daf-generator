// Mock VBA generator for testing

export const generateEnglishVBA = (formData: any) => {
  return {
    'modMain.bas': `Attribute VB_Name = "modMain"
Option Explicit

' Main entry point for document creation
Sub CreateDocuments()
    On Error Resume Next
    
    Dim emp As Object
    LogMessage "Starting document creation process..."
    
    ' Process each employee
    Set emp = GetEmployeeData()
    Call CreateEmployeeFoldersRobust(emp)
    
    LogMessage "Document creation process completed."
End Sub

Function CreateEmployeeFoldersRobust(emp As Object) As Boolean
    On Error Resume Next
    CreateEmployeeFoldersRobust = True
End Function`,

    'modConfig.bas': `Attribute VB_Name = "modConfig"
Option Explicit

' Configuration constants
Function GetBasePath() As String
    GetBasePath = "${formData.base_path || 'C:\\Documents'}"
End Function

Function GetTemplatePath() As String
    GetTemplatePath = "${formData.template_path || 'C:\\Templates'}"
End Function`,

    'modUtils.bas': `Attribute VB_Name = "modUtils"
Option Explicit

Function CreateFolderSafe(folderPath As String) As Boolean
    CreateFolderSafe = True
End Function

Function FileExists(filePath As String) As Boolean
    FileExists = True
End Function

Function PathExists(path As String) As Boolean
    PathExists = True
End Function

Function LogMessage(message As String) As Boolean
    Debug.Print message
    LogMessage = True
End Function`,

    'modDocuments.bas': `Attribute VB_Name = "modDocuments"
Option Explicit

Function CreateDocumentFromTemplate(templatePath As String, outputPath As String) As Boolean
    CreateDocumentFromTemplate = True
End Function

Function ProcessWordDocument(docPath As String) As Boolean
    ProcessWordDocument = True
End Function

Function ReplaceBookmarks(doc As Object, emp As Object) As Boolean
    ReplaceBookmarks = True
End Function`
  };
};