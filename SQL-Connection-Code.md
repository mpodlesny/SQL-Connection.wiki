    Public sqlCnn As SqlConnection
    Public sqlCmd As SqlCommand
    Public conn As New ADODB.Connection

    Public Function fncConnectToDatabase(ByVal strSERVER As String, ByVal strUID As String, ByVal strPASSWORD As String, ByVal strDATABASE As String) As Boolean
        Dim strCONN As String = "Data Source=" & strSERVER & ";Initial Catalog=" & strDATABASE & ";User ID=" & strUID & ";Password=" & strPASSWORD
        Dim strCN As String = "provider=sqloledb;server=" & strSERVER & ";database=" & strDATABASE & ";uid=" & strUID & ";password=" & strPASSWORD
        Try
            'we are making two connections to our database, one for a reader connection and one for a read-write connection
            sqlCnn = New SqlConnection(strCONN)
            sqlCnn.Open()   'open our reader connection

            conn.Open(strCN)    'open our read-write connection

            Return True
        Catch ex As Exception
            MessageBox.Show("Error Connecting to the Data Source: " & strSERVER & " and the Catalog: " & strDATABASE & vbCrLf & ex.Message, "Connection Error", MessageBoxButtons.OK, MessageBoxIcon.Stop)
            Return False
        End Try
    End Function