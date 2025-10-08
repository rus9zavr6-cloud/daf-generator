'
' ===================================================================
' Configuration Module - English Edition
' ===================================================================

Private configDict As Object

Private Sub InitializeConfig()
    If configDict Is Nothing Then
        Set configDict = CreateObject("Scripting.Dictionary")
        
        ' File paths configuration
        configDict("TEMPLATES_PATH") = "C:\\Templates"
        configDict("EMPLOYEES_PATH") = "C:\\Employees"
        configDict("BACKUP_PATH") = "C:\\Backup_Templates"
        
        ' Sheet configuration (English names for full compatibility)
        configDict("INPUT_SHEET") = "Employees"
        configDict("TRAINING_SHEET") = "Training"
        configDict("MEDICAL_SHEET") = "Medical"
        
        ' Client information
        configDict("CLIENT_NAME") = "ООО "ГТК-ДВ""
        configDict("CLIENT_INN") = "7708294400"
        
        ' Column configuration with fallbacks
        Call InitializeColumnConfig
    End If
End Sub

Private Sub InitializeColumnConfig()
    ' Define expected columns with fallback positions
    configDict("COL_FLAG") = "A"
    configDict("COL_FIO") = "B"
    configDict("COL_POSITION") = "C"
    configDict("COL_DEPARTMENT") = "D"
    configDict("COL_HIRE_DATE") = "E"
    configDict("COL_BIRTH_DATE") = "F"
End Sub

Public Function GetConfigValue(key As String) As String
    Call InitializeConfig
    If configDict.Exists(key) Then
        GetConfigValue = configDict(key)
    Else
        GetConfigValue = ""
    End If
End Function