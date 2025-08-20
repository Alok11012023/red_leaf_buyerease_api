Imports Microsoft.VisualBasic
Imports DocumentFormat.OpenXml
Imports System.Collections.Generic
Imports System.Linq
Imports DocumentFormat.OpenXml.Spreadsheet
Imports System.IO

Public Class EDIDSRImport
    Dim strMessage, strFileName, strHTTPFileName, strLogFileName, sFileLogId As String
    Dim blnJobDone As Boolean
    Dim intTotalRecords, intCurrentRecord As Integer
    Dim intColumns, intRows, intTotalColumns, intTotalRows As Integer
    Dim dataColumns As New DataTable
    Private FrontObject As BuyerEaseBH.FrontCommon
    Private objApp As Excel.Application
    Private objBook As Excel._Workbook
    Private objSheet As Excel.Worksheet
    Private Common As CommonLayer.Common

#Region " Properties "
    Public Property TotalRecords() As Integer
        Get
            TotalRecords = intTotalRecords
        End Get
        Set(ByVal value As Integer)
            intTotalRecords = value
        End Set
    End Property
    Public Property CurrentRecord() As Integer
        Get
            CurrentRecord = intCurrentRecord
        End Get
        Set(ByVal value As Integer)
            intCurrentRecord = value
        End Set
    End Property
    Public Property JobDone() As Boolean
        Get
            JobDone = blnJobDone
        End Get
        Set(ByVal value As Boolean)
            blnJobDone = value
        End Set
    End Property

    Public Property HTTPFileName() As String
        Get
            HTTPFileName = strHTTPFileName
        End Get
        Set(ByVal value As String)
            strHTTPFileName = value
        End Set
    End Property

    Public Property LogFileName() As String
        Get
            LogFileName = strLogFileName
        End Get
        Set(ByVal value As String)
            strLogFileName = value
        End Set
    End Property
#End Region

#Region " Constructor "
    Public Sub New(ByVal strFileLogID As String, ByVal strProfileID As String, ByVal objCommon As CommonLayer.Common)
        Dim strQry As String
        Dim ds As DataSet

        intTotalRecords = 0 : intCurrentRecord = 0
        blnJobDone = False
        strMessage = "" : strFileName = "" : strHTTPFileName = "" : strLogFileName = ""
        sFileLogId = strFileLogID

        Common = objCommon
        FrontObject = New BuyerEaseBH.FrontCommon(Common)

        '-----------------Code to get File Name ---------------------'
        strQry = " Select pRowID as FileID,EDIFileExtn as FileExtn " & _
                 " From EDIUploadFileLog " & _
                 " Where pRowID='" & Trim(strFileLogID) & "' And EDIProfileID='" & Trim(strProfileID) & "'" & _
                 "         " & Chr(253) & "            " & _
                " Select ColumnNumber, ColumnName, FieldName " & _
                 " From EDIProfileMapping " & _
                 " Where EDIProfileID='" & Trim(strProfileID) & "'"
        ds = Common.GetData(strQry)
        If IsNothing(ds) Then Exit Sub
        If ds.Tables(0).Rows.Count < 1 Then Exit Sub
        ''------------------------------------------------------------'

        '-----------------Code to get File Name ---------------------'
        strFileName = Common.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput) _
            & "EDI\" & ds.Tables(0).Rows(0).Item("FileID") & "." & ds.Tables(0).Rows(0).Item("FileExtn")
        strHTTPFileName = Common.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
            & "/Output/EDI/" & ds.Tables(0).Rows(0).Item("FileID") & "." & ds.Tables(0).Rows(0).Item("FileExtn")
        strLogFileName = Common.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
            & "/Output/EDI/" & ds.Tables(0).Rows(0).Item("FileID") & "_" & DateTime.Now.ToString("dd_MMM_yyy_HH_mm_ss") & "_Log.txt"
        ''------------------------------------------------------------'
        dataColumns = ds.Tables(1)

    End Sub
#End Region

    ''' <summary>
    ''' Imports from files.
    ''' </summary>
    ''' <returns></returns>
    Public Function ImportFromFiles() As String
        Dim ParamString As String
        Dim dsResult As DataSet
        Dim CellValue As String
        ParamString = ""
        ' -- Verify if File Exist --------------------------------------------

        Try
            If Not IO.File.Exists(strFileName) Then
                strMessage = "The DSR File has not been uploaded. Cannot Import."
                Return strMessage
            End If
        Catch ex As Exception
            strMessage = "The DSR File has not been uploaded. Cannot Import."
            Return strMessage
        End Try
        ' --------------------------------------------------------------------

        Try
            ' -- Open Execl File -------------------------------------------------
            objApp = New Excel.Application
            objBook = objApp.Workbooks.Open(Trim(strFileName))
            objSheet = objBook.Worksheets(1)
            objSheet.Activate()

            intTotalColumns = 19
            intTotalRows = objSheet.UsedRange.Rows.Count

            intTotalRecords = intTotalRows

            intRows = 2
            CurrentRecord = intRows
            TotalRecords = objSheet.UsedRange.Rows.Count - 1
            ' --------------------------------------------------------------------

            Do While objSheet.Range(objSheet.Cells(intRows, 1), objSheet.Cells(intRows, 1)).Value <> Nothing AndAlso objSheet.Range(objSheet.Cells(intRows, 1), objSheet.Cells(intRows, 1)).Value.ToString().Trim() <> ""
                intColumns = 1

                ParamString = "" : strMessage = ""
                Do While intColumns <= intTotalColumns
                    CellValue = ""
                    CellValue = objSheet.Range(objSheet.Cells(intRows, intColumns), objSheet.Cells(intRows, intColumns)).Value.ToString().Trim()
                    ParamString = ParamString & IIf(ParamString = "", "", ", ") & "@" & dataColumns.Rows(intColumns - 1).Item("FieldName").ToString() & "='" & Trim(CellValue) & "'"
                    intColumns = intColumns + 1
                Loop
                ParamString = ParamString & IIf(ParamString = "", "", ", ") & "@LocId='" & Common.ApplicationValues.Item("Location") & "', @recUserId='" & Common.User.ID & "'"
                '------------------------------------------------------------------------
                dsResult = New DataSet()
                '-------------------------------print error If Error Is there------------
                dsResult = Common.GetData("Exec Import_Dsr " + ParamString)
                If IsNothing(dsResult) Then
                    strMessage = Trim(Common.ErrObj.ErrorMessage)
                ElseIf dsResult.Tables(0).Rows.Count > 0 Then
                    strMessage = dsResult.Tables(0).Rows(0).Item(0)
                End If


                objBook.Application.Cells(intRows, intColumns) = strMessage ''  Replace(Replace(strMessage, Chr(10), ""), Chr(13), " ")
                intRows += 1
                intCurrentRecord = intRows

                '------Save Excel After every 10 Records----------------

                If ((intRows / 10) > 0 And (intRows Mod 10) = 0) Then
                    objBook.Save()
                End If
                '--------------------------------------------------------
            Loop
            objBook.Save()

            ' -- Close Execl Application -----------------------------------------
            objBook.Close(DirectCast(False, Object))
            objBook = Nothing
            blnJobDone = True
            Dim sQry As String = "Update EDIUploadFileLog set recProcessDt=getdate(),recProcessUser='" & Common.User.ID & "' where prowID='" & sFileLogId & "'"
            Common.ExecuteQuery(sQry)
            ' --------------------------------------------------------------------

        Catch ex As Exception
            blnJobDone = True
            objBook.Save()
            objSheet = Nothing
            objBook.Close()
            objBook = Nothing
        End Try
        ImportFromFiles = ""
    End Function

    Public Function ImportFromFilesViaOleDB() As String
        Dim sParamString, sCellValue, strInvNo, strLogFile As String
        Dim intRow As Integer
        Dim dsResult As DataSet
        Dim dtExlObj, dtData As DataTable
        Dim streamWriter As StreamWriter


        ' -- Create Log File -------------------------------------------------
        streamWriter = Nothing
        Try
            If Trim(strLogFileName) <> "" Then
                strLogFile = Path.GetDirectoryName(strFileName) & "\" & Split(strLogFileName, "/")(Split(strLogFileName, "/").Length - 1)
                streamWriter = New StreamWriter(strLogFile)
            End If
        Catch
        End Try
        ' --------------------------------------------------------------------

        ' -- Verify if File Exist --------------------------------------------
        Try
            If Not IO.File.Exists(strFileName) Then
                strMessage = "The DSR File has not been uploaded. Cannot Import."
                If Not IsNothing(streamWriter) Then streamWriter.WriteLine(strMessage)
                Return strMessage
            End If
        Catch ex As Exception
            strMessage = "The DSR File has not been uploaded. Cannot Import."
            If Not IsNothing(streamWriter) Then streamWriter.WriteLine(strMessage)
            Return strMessage
        End Try
        ' --------------------------------------------------------------------

        ' -- Read Excel File Into Data Table ---------------------------------
        dtData = Nothing
        Dim ExlObj As New ExcelObject(strFileName)
        Try

            dtExlObj = ExlObj.GetSchema()
            For Each DrExl As DataRow In dtExlObj.Rows
                If InStr("__" & LCase(Trim(DrExl("TABLE_NAME"))) & "__", "_xlnm#_filterdatabase") > 0 OrElse InStr("__" & LCase(Trim(DrExl("TABLE_NAME"))) & "__", "print_area") > 0 Then Continue For
                dtData = ExlObj.ReadTable(Trim(DrExl("TABLE_NAME")))
                If IsNothing(dtData) OrElse dtData.Rows.Count < 1 Then Continue For
                Exit For
            Next
            ExlObj.CloseConnection()
            dtExlObj = Nothing : ExlObj = Nothing
        Catch
            ExlObj.CloseConnection()
            strMessage = "The DSR File has been Imported. But DSR File have no records."
            If Not IsNothing(streamWriter) Then streamWriter.WriteLine(strMessage)
            Return strMessage
        End Try
        If IsNothing(dtData) OrElse dtData.Rows.Count < 1 Then Return "The DSR File has been Imported. But DSR File have no records."
        intTotalRecords = dtData.Rows.Count : TotalRecords = intTotalRecords
        ' --------------------------------------------------------------------

        If Not IsNothing(streamWriter) Then
            streamWriter.WriteLine("Process Start @" & DateTime.Now.ToString("dd-MMM-yyyy HH:mm:ss"))
            streamWriter.WriteLine("=================================================================")
            streamWriter.WriteLine("Total " & intTotalRecords & " Records..")
        End If

        ' -- Process Data For Data Table -------------------------------------
        Try
            intTotalColumns = 19 : CurrentRecord = 1
            For intRow = 0 To dtData.Rows.Count - 1
                intCurrentRecord = intRow + 1
                intColumns = 1 : sParamString = "" : strInvNo = "Not Specified"
                Do While intColumns <= intTotalColumns
                    sCellValue = ""
                    If Not IsDBNull(dtData.Rows(intRow)(intColumns - 1)) Then sCellValue = Trim(dtData.Rows(intRow)(intColumns - 1))
                    sParamString = sParamString & IIf(sParamString = "", "", ", ") & "@" & dataColumns.Rows(intColumns - 1).Item("FieldName").ToString() & "='" & Trim(sCellValue) & "'"
                    If dataColumns.Rows(intColumns - 1).Item("FieldName").ToString() = "CommercialInvoiceNumber" Then strInvNo = Trim(sCellValue)
                    intColumns += 1
                Loop
                sParamString = sParamString & IIf(sParamString = "", "", ", ") & "@LocId='" & Common.ApplicationValues.Item("Location") & "', @recUserId='" & Common.User.ID & "'"

                dsResult = New DataSet()
                dsResult = Common.GetData("Exec Import_Dsr " + sParamString)

                '--- Print Error If Error Is there --------------------------------------
                strMessage = ""
                If IsNothing(dsResult) Then
                    strMessage = Trim(Common.ErrObj.ErrorMessage)
                ElseIf dsResult.Tables(0).Rows.Count > 0 Then
                    strMessage = dsResult.Tables(0).Rows(0).Item(0)
                End If
                '------------------------------------------------------------------------
                If Trim(strLogFileName) <> "" Then streamWriter.WriteLine(intCurrentRecord & ".|" & strInvNo & "|" & IIf(Trim(strMessage) <> "", Trim(strMessage), "Successful Process"))
            Next

            ' -- Update Into EDIUpdateFileLog Table -------------------------------
            blnJobDone = True
            Dim sQry As String = "Update EDIUploadFileLog set recProcessDt=getdate(),recProcessUser='" & Common.User.ID & "' where pRowID='" & sFileLogId & "'"
            Common.ExecuteQuery(sQry)
            ' ---------------------------------------------------------------------
        Catch ex As Exception
            If Not IsNothing(streamWriter) Then streamWriter.WriteLine(CurrentRecord & ".|Error... " & ex.Message)
            blnJobDone = True
        End Try

        If Not IsNothing(streamWriter) Then
            streamWriter.WriteLine("=================================================================")
            streamWriter.WriteLine(CurrentRecord & " Records of Total " & TotalRecords & " Processed.....")
            streamWriter.WriteLine("Process End @" & DateTime.Now.ToString("dd-MMM-yyyy HH:mm:ss"))
            streamWriter.Close()
        Else
            LogFileName = ""
        End If
        ImportFromFilesViaOleDB = ""
    End Function

    Public Function ImportFromFilesOpenXML() As String
        Dim ParamString As String
        Dim dsResult As DataSet
        Dim CellValue, strSheetName, strDirectoryName, strLogFile, strInvNo As String

        Dim rowIndex, colIndex As Integer
        Dim strBuilder As New StringBuilder
        Dim streamWriter As StreamWriter
        Dim fs As FileStream

        Dim openXMLCommon As New OpenXMLCommon(Common)
        Dim spreadSheet As Packaging.SpreadsheetDocument
        Dim workbookPart As DocumentFormat.OpenXml.Packaging.WorkbookPart
        Dim workSheet As Spreadsheet.Worksheet
        Dim stringTablePart As DocumentFormat.OpenXml.Packaging.SharedStringTablePart
        Dim sheet As Spreadsheet.Sheet
        Dim row, firstRow, lastRow As Spreadsheet.Row

        ParamString = "" : CellValue = "" : rowIndex = 0 : colIndex = 0 : strSheetName = ""
        intTotalColumns = 19


        Try

            strDirectoryName = Path.GetDirectoryName(strFileName)
            strLogFile = strDirectoryName & "\" & Path.GetFileNameWithoutExtension(strFileName) & "_Log.txt"
            fs = File.Create(strLogFile)
            fs.Close()

            streamWriter = File.AppendText(strLogFile)

            'txtWriter = New StreamWriter(strLogFile)


            ' -- Open Excel File & Activate Variables ----------------------------
            If Not IO.File.Exists(Trim(strFileName)) Then Return SuccessImport(openXMLCommon, strSheetName, True, "The DSR File has not been uploaded. Cannot Import.")

            openXMLCommon.ActivateExcelFile(Trim(strFileName))
            spreadSheet = openXMLCommon.SpreadSheet

            If IsNothing(spreadSheet) Then Return SuccessImport(openXMLCommon, strSheetName, True, "The DSR File is Corrupt or In Older Version. " & _
                 "Plz. use Office 2007 files or Later. Cannot Import.")

            workbookPart = openXMLCommon.GetPart(spreadSheet, openXMLCommon.XlsPartType.WorkBookPart)
            sheet = openXMLCommon.GetPart(spreadSheet, openXMLCommon.XlsPartType.Sheet)

            strSheetName = sheet.Name

            workSheet = openXMLCommon.GetPart(spreadSheet, openXMLCommon.XlsPartType.WorkSheet, strSheetName)
            stringTablePart = openXMLCommon.GetPart(spreadSheet, openXMLCommon.XlsPartType.SharedStringTableParts, strSheetName)

            ' --------------------------------------------------------------------

            If IsNothing(workSheet) Then Return SuccessImport(openXMLCommon, strSheetName, True)

            lastRow = workSheet.Descendants(Of DocumentFormat.OpenXml.Spreadsheet.Row)().LastOrDefault()
            firstRow = workSheet.Descendants(Of DocumentFormat.OpenXml.Spreadsheet.Row)().FirstOrDefault()

            If IsNothing(firstRow) OrElse IsNothing(lastRow) Then Return SuccessImport(openXMLCommon, strSheetName, True)

            If firstRow.RowIndex.Value = lastRow.RowIndex.Value Then Return SuccessImport(openXMLCommon, strSheetName, True)

            'intTotalRecords = lastRow.RowIndex.Value - 1
            TotalRecords = lastRow.RowIndex.Value - 1
            For rowIndex = 2 To lastRow.RowIndex.Value
                ParamString = ""

                row = openXMLCommon.GetRow(workSheet, rowIndex)
                If IsNothing(row) Then Exit For

                Dim cell As Cell = openXMLCommon.GetCell(row, 1)
                If IsNothing(cell) Then Exit For
                CellValue = openXMLCommon.ReadCellValue(cell, stringTablePart)
                If IsNothing(CellValue) OrElse Trim(CellValue) = "" Then Exit For

                'For Each cell As Cell In row.ChildElements
                For colIndex = 1 To intTotalColumns
                    CellValue = ""
                    cell = openXMLCommon.GetCell(row, colIndex)
                    If IsNothing(cell) Then Exit For
                    CellValue = openXMLCommon.ReadCellValue(cell, stringTablePart)
                    strInvNo = "Not Specified"
                    If dataColumns.Rows(colIndex - 1).Item("FieldName").ToString() = "CommercialInvoiceNumber" Then strInvNo = Trim(CellValue)
                    ParamString = ParamString & IIf(ParamString = "", "", ", ") & "@" & dataColumns.Rows(colIndex - 1).Item("FieldName").ToString() & "='" & Trim(CellValue) & "'"
                Next
                ParamString = ParamString & IIf(ParamString = "", "", ", ") & "@LocId='" & Common.ApplicationValues.Item("Location") & "', @recUserId='" & Common.User.ID & "'"

                '------------------------------------------------------------------------
                dsResult = New DataSet()
                '-------------------------------print error If Error Is there------------
                dsResult = Common.GetData("Exec Import_Dsr " + ParamString)
                If IsNothing(dsResult) Then
                    strMessage = Trim(Common.ErrObj.ErrorMessage)
                ElseIf dsResult.Tables(0).Rows.Count > 0 Then
                    strMessage = dsResult.Tables(0).Rows(0).Item(0)
                End If

                WriteLog(strInvNo & "|" & strMessage, streamWriter)
                'openXMLCommon.CreateCell(strSheetName, strMessage, colIndex, rowIndex)

                CurrentRecord = rowIndex - 1
                '------Save Excel After every 10 Records----------------
                'If ((rowIndex / 10) > 0 And (rowIndex Mod 10) = 0) Then
                '    workSheet.Save()
                'End If
                '--------------------------------------------------------
            Next
            '' -- Close Execl Application -----------------------------------------
            SuccessImport(openXMLCommon, strSheetName, True)
            streamWriter.Close()
            Dim sQry As String = "Update EDIUploadFileLog set recProcessDt=getdate(),recProcessUser='" & Common.User.ID & "' where prowID='" & sFileLogId & "'"
            Common.ExecuteQuery(sQry)

            '' --------------------------------------------------------------------


        Catch ex As Exception
            SuccessImport(openXMLCommon, strSheetName, True)
        End Try
        ImportFromFilesOpenXML = ""
    End Function

    Public Shared Sub WriteLog(ByVal logMessage As String, ByVal w As TextWriter)
        w.WriteLine("{0}", logMessage)
    End Sub

    Private Function SuccessImport(ByVal openXmlCommon As OpenXMLCommon, ByVal strSheetName As String, ByVal JobDone As Boolean, Optional ByVal retValue As String = "") As String
        Try
            openXmlCommon.CloseExcelFile(strSheetName)
        Catch ex As Exception
        Finally
            blnJobDone = JobDone
        End Try
        Return retValue
    End Function
End Class
