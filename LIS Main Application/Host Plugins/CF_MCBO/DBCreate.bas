Attribute VB_Name = "DBCreate"
 
 Sub DatabasCreate()
    Dim adoCat As ADOX.Catalog, adoTable As ADOX.Table
    Dim tblCollection As Collection
    Dim Filenm As String, strConn As String
    
    '~~> MDB to be created. Change this to relevant path and filename
    Filenm = "D:\Backup Database\Data.mdb"
    
    '~~> Creating an instance of the ADOX-object.
    Set adoCat = New ADOX.Catalog
    '~~> Creating an instance of Collection-object.
    Set tblCollection = New Collection
    Set adoTable = New ADOX.Table
     Set adoTable2 = New ADOX.Table
    
    strConn = "Provider=Microsoft.Jet.OLEDB.4.0;" & _
              "Data Source=" & Filenm & ";"
    
    '~~> Deleting the existing copy of the database, if any.
    On Error Resume Next
    Kill Filenm
    On Error GoTo 0
     
    '~~> Create the MDB.
    adoCat.Create (strConn)
    
    '~~> Replace "Table1" with a name you like for your table
    tblCollection.Add "Table1"
     
    With adoTable
        '~~> Name the table.
        .Name = "Table1"
        '~~> Creating a field which also is the Primary Key
        .Columns.Append "ID", adInteger
        '~~> Set the Parent Catalog.
        .ParentCatalog = adoCat
        .Columns("ID").Properties("AutoIncrement").Value = True
        '~~> Append the PrimaryKey
        .Keys.Append "PrimaryKey", adKeyPrimary, "ID"
                
        '~~> Add rest of the fields... I have taken 4 types
        .Columns.Append "intField1", adInteger  '~~ number
        .Columns.Append "numField2", adNumeric  '~~ number, decimal
        .Columns("numField2").Precision = 2
        .Columns.Append "dateFiled3", adDate    '~~ Date
        .Columns.Append "txtFiled4", adWChar    '~~ text
               
        
    End With
    
    With adoTable2
     '~~> Name the table.
        .Name = "Table2"
        '~~> Creating a field which also is the Primary Key
        .Columns.Append "ID", adInteger
        '~~> Set the Parent Catalog.
         .ParentCatalog = adoCat
        .Columns("ID").Properties("AutoIncrement").Value = True
        '~~> Append the PrimaryKey
        .Keys.Append "PrimaryKey", adKeyPrimary, "ID"
                
        '~~> Add rest of the fields... I have taken 4 types
        .Columns.Append "intField1", adInteger  '~~ number
        .Columns.Append "numField2", adNumeric  '~~ number, decimal
        .Columns("numField2").Precision = 2
        .Columns.Append "dateFiled3", adDate    '~~ Date
        .Columns.Append "txtFiled4", adWChar    '~~ text
        
        
    End With
    
    '~~> Finally add the Table to the MDB.
    adoCat.Tables.Append adoTable
      adoCat.Tables.Append adoTable2
    '~~> Release the objects from the memory.
    Set adoTable = Nothing
    Set tblCollection = Nothing
    Set adoCat = Nothing
     
    '~~> Inform user.
    MsgBox "New .MDB Created - '" & Filenm & "'", vbInformation
End Sub


