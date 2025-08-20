Imports Microsoft.VisualBasic
Imports System.Drawing
Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml
Imports System.Collections.Generic
Imports System.Linq

Public Class EDIFileImport
#Region " Variables & Properties "
    Private CommonFxn As CommonLayer.Common
    Private FrontObject As BuyerEaseBH.FrontCommon
    Private ds As DataSet
    Private dtData As DataTable
    Private dtFileLog, dtColumnMapping As System.Data.DataTable

    Private strQry, strErrorMessage, strFileName, strBusinessPKName, strTable0, strTable1 As String
    Private DateFormat As Int16
    Private blnHasHeader As Boolean

    Private intPKColumn As Integer

    Private Enum ImportThrough
        Oledb = 0
        OpenXML = 1
    End Enum

    Public Property ErrorMessage() As String
        Get
            ErrorMessage = strErrorMessage
        End Get
        Set(ByVal value As String)
            strErrorMessage = value
        End Set
    End Property
#End Region

#Region " Class level Funtions "
    Public Sub New(ByVal objCommon As CommonLayer.Common)
        CommonFxn = objCommon
        FrontObject = New BuyerEaseBH.FrontCommon(CommonFxn)

        DateFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)
        ErrorMessage = ""
    End Sub
#End Region

    Public Function ImportFile(ByVal strFileRowID As String) As Boolean
        Dim blnSuccess As Boolean
        Dim iWorkType As Integer = 0
        ' -- Fetch File Details ----------------------------------------------
        strQry = " Select ph.EDIType, ph.hasImages, ph.HasHeader, lower(ph.FileExtn) As FileType, fl.EDIProfileID, " & _
            " fl.pRowID, fl.EDIFileName, fl.EDIFileExtn, fl.ImportDt,Isnull(ph.WORKTYPE,0) As WORKTYPE " & _
            " From EDIUploadFileLog fl " & _
            " Inner Join EDIProfileHdr ph on ph.pRowID = fl.EDIProfileID " & _
            " Where fl.pRowID = '" & Trim(strFileRowID) & "' "
        ds = CommonFxn.GetData(strQry)
        dtFileLog = ds.Tables(0)

        If dtFileLog.Rows.Count < 1 Then
            ErrorMessage = "Unable to locate the EDI File log. Cannot Import."
            Return False
        End If
        If Not IsDBNull(dtFileLog.Rows(0).Item("ImportDt")) Then
            ErrorMessage = "EDI File had already been imported " & _
                " on " & CommonFxn.DateCheck.GetStringToDate(dtFileLog.Rows(0).Item("ImportDt"), DateFormat, True) & " "
            Return False
        End If

        blnHasHeader = Convert.ToBoolean(Val(dtFileLog.Rows(0).Item("HasHeader")))
        ' --------------------------------------------------------------------

        ' -- Identify Tables -------------------------------------------------
        If Trim(dtFileLog.Rows(0).Item("EDIType")) = "SR" Then
            strTable0 = "EDIImportFileDataSR0" : strTable1 = ""
        ElseIf Trim(dtFileLog.Rows(0).Item("EDIType")) = "VS" Then
            strTable0 = "EDI_DSR0" : strTable1 = "EDI_DSR1"
        Else
            strTable0 = "EDIImportFileData0" : strTable1 = "EDIImportFileData1"
        End If
        ' --------------------------------------------------------------------

        ' -- Verify if File Exist --------------------------------------------
        strFileName = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput) _
            & "EDI\" & dtFileLog.Rows(0).Item("pRowID") & "." & dtFileLog.Rows(0).Item("EDIFileExtn")
        Try
            If Not IO.File.Exists(strFileName) Then
                ErrorMessage = "The EDI File has either being moved or removed. Cannot Import."
                Return False
            End If

        Catch ex As Exception
            ErrorMessage = "The EDI File has either being moved or removed. Cannot Import."
            Return False
        End Try
        ' --------------------------------------------------------------------

        ' -- Fetch Column Mapping Details ------------------------------------
        strQry = " Select pm.EDITable, pm.BusinessPrimaryKey, " & _
            " ColumnNumber = (Case When pm.ColumnNumber < 0 Then 0 Else pm.ColumnNumber End)," & _
            " ColumnName = (Case When pm.ColumnNumber < 0 Then dbo.EDIImportVariableData(pm.ColumnNumber, pm.ColumnName, '" & CommonFxn.User.ID & "') Else pm.ColumnName End)," & _
            "  pm.DataType, pm.FieldName " & _
            " From EDIProfileMapping pm " & _
            " Where pm.EDIProfileID = '" & Trim(dtFileLog.Rows(0).Item("EDIProfileID")) & "' " & _
            " Order by pm.EDITable "
        ds = CommonFxn.GetData(strQry)
        dtColumnMapping = ds.Tables(0)
        ' --------------------------------------------------------------------

        ' -- Retrieve Business PK --------------------------------------------
        Dim dr0() As DataRow

        dr0 = dtColumnMapping.Select("EDITable = 0 And BusinessPrimaryKey = 1")
        If dr0.Length < 1 Then
            ErrorMessage = "Error in EDI Configuration.  Contact your software vendor."
            Return False
        End If
        intPKColumn = dr0(0).Item("ColumnNumber")
        strBusinessPKName = dr0(0).Item("ColumnName")
        ' --------------------------------------------------------------------

        ' -- Process File ----------------------------------------------------
        If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
            ErrorMessage = "DB connectivity failed!"
            Return False
        End If
        Select Case Trim(dtFileLog.Rows(0).Item("FileType"))
            Case "xls"
                If "_PO_VS_".Contains("_" & Trim(dtFileLog.Rows(0).Item("EDIType")) & "_") AndAlso Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~12")) > 0 Then
                    blnSuccess = ImportExcelViaOleDB(Val(dtFileLog.Rows(0).Item("WORKTYPE")))
                Else
                    If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~12")) < 1 Then
                        blnSuccess = ImportExcelFile()
                    Else
                        blnSuccess = ImportExcelViaOpenXML(blnHasHeader)
                    End If
                End If
                ' Case "csv"
                ' Case "tab"
            Case Else
                ErrorMessage = "Unrecognised file format. Cannot Import."
                Return False
        End Select

        If Not blnSuccess Then
            CommonFxn.ExecuteQuery("RollBack Tran")
            Return False
        End If
        ' --------------------------------------------------------------------

        ' -- Update File Log -------------------------------------------------
        strQry = "Update EDIUploadFileLog set ImportDt = getdate() " & _
            " Where pRowID = '" & Trim(dtFileLog.Rows(0).Item("pRowID")) & "' "
        If CommonFxn.ExecuteQuery(strQry) < 0 Then
            CommonFxn.ExecuteQuery("RollBack Tran")
            ErrorMessage = "Could not update the File Log  "
            Return False
        End If
        ' --------------------------------------------------------------------
        CommonFxn.ExecuteQuery("COMMIT TRAN")

        Return True
    End Function

#Region " Import Excel File "
    Private objApp As Excel.Application
    Private objBook As Excel._Workbook
    Private objSheet As Excel.Worksheet
    Private Function ImportExcelFile() As Boolean

        Dim intRow, intCount0 As Integer
        Dim strData0String, str0TempFile, str0TempFolder As String

        Try
            ' -- Open Execl File -------------------------------------------------
            objApp = New Excel.Application
            objBook = objApp.Workbooks.Open(Trim(strFileName))
            objSheet = objBook.Worksheets(1)
            objSheet.Activate()
            ' --------------------------------------------------------------------

            ' -- Parse & Save Inmages --------------------------------------------
            If dtFileLog.Rows(0).Item("hasImages") > 0 Then
                str0TempFolder = FrontObject.removeZeros(CommonFxn.User.ID, 3)
                ExtractAndSaveImages(objSheet, Trim(dtFileLog.Rows(0).Item("pRowID")), str0TempFolder)
            End If
            ' --------------------------------------------------------------------
            intRow = IIf(blnHasHeader, 2, 1) : intCount0 = 0
            Do While Trim(objSheet.Cells(intRow, intPKColumn).value) <> ""
                strData0String = Trim(objSheet.Cells(intRow, intPKColumn).value)

                If Not ImportOneRow(strData0String, intRow) Then
                    Return False
                End If
                intCount0 += 1
            Loop

            '  strQryFields = BuildQueryString(0, intRow).Split(Chr(7))

            ErrorMessage = " Total of " & Format(intCount0, "#") & " " & strBusinessPKName & " is being imported "

            ' -- Close Execl Application -----------------------------------------
            objBook.Close(DirectCast(False, Object))
            objBook = Nothing
            ' --------------------------------------------------------------------

            ' -- Remove Folder ---------------------------------------------------
            If dtFileLog.Rows(0).Item("hasImages") > 0 Then
                str0TempFile = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput) & "EDI\" & str0TempFolder & ".html"
                If System.IO.File.Exists(str0TempFile) Then System.IO.File.Delete(str0TempFile)

                str0TempFile = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput) & "EDI\" & str0TempFolder & "_files"
                If System.IO.Directory.Exists(str0TempFile) Then System.IO.Directory.Delete(str0TempFile, True)
            End If

        Catch ex As Exception
            ' -- Remove Folder ---------------------------------------------------
            If dtFileLog.Rows(0).Item("hasImages") > 0 Then
                str0TempFile = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput) & "EDI\" & str0TempFolder & ".html"
                If System.IO.File.Exists(str0TempFile) Then System.IO.File.Delete(str0TempFile)

                str0TempFile = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput) & "EDI\" & str0TempFolder & "_files"
                If System.IO.Directory.Exists(str0TempFile) Then System.IO.Directory.Delete(str0TempFile, True)
            End If
            objSheet = Nothing
            objBook.Close()
            objBook = Nothing
        End Try
        ' --------------------------------------------------------------------

        Return True
    End Function
    Private Sub ExtractAndSaveImages(ByRef objSheet As Excel.Worksheet, ByVal strFileLogID As String, ByVal strTempFileName As String)

        ' -- Save Excel sheet as HTML ----------------------------------------
        objSheet.SaveAs(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput) _
            & "EDI\" & strTempFileName & ".html", Excel.XlFileFormat.xlHtml)
        ' --------------------------------------------------------------------

        ' -- Make & Init Datatable -------------------------------------------
        Dim dt As New System.Data.DataTable()
        Dim dc As New DataColumn("Col", GetType(Int32))
        dt.Columns.Add(dc)
        dc = New DataColumn("Row", GetType(Int32))
        dt.Columns.Add(dc)
        ' --------------------------------------------------------------------


        Dim ndr, dr() As DataRow
        Dim sh As Excel.Shapes = objSheet.Shapes
        Dim i As Integer, j As Integer

        ' -- Get Rows & Cols for Shapes --------------------------------------
        For i = 1 To sh.Count
            ndr = dt.NewRow()
            ndr.Item("Row") = sh.Item(i).TopLeftCell.Row
            ndr.Item("Col") = sh.Item(i).TopLeftCell.Column
            dt.Rows.Add(ndr)
            dt.AcceptChanges()
        Next
        ' --------------------------------------------------------------------

        ' -- Copy Images in as a pre-defined name ----------------------------
        dr = dt.Select("1=1", "Row, Col")

        j = 2
        Dim strImgSuffix, strImageName, strEDIImageName, strFileToCopy, strEDIFile As String
        For i = 0 To dr.Length - 1
            strImgSuffix = Format(j, "000")

            strImageName = "image" & strImgSuffix & ".gif"
            strFileToCopy = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput) _
                & "EDI\" & strTempFileName & "_files\" & strImageName

            strEDIImageName = "img_" & strFileLogID & "_" & Format(dr(i).Item("Row"), "000") _
                & "_" & Format(dr(i).Item("Col"), "000") & ".gif"
            strEDIFile = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput) _
                & "EDIImportImages\" & strEDIImageName

            'Written By Ashish Junior
            If System.IO.File.Exists(strFileToCopy) = False Then
                strImageName = "image" & strImgSuffix & ".jpg"
                strFileToCopy = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput) _
                    & "EDI\" & strTempFileName & "_files\" & strImageName
                strEDIImageName = "img_" & strFileLogID & "_" & Format(dr(i).Item("Row"), "000") _
                    & "_" & Format(dr(i).Item("Col"), "000") & ".jpg"
                strEDIFile = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput) _
                    & "EDIImportImages\" & strEDIImageName
            End If
            'End Here

            If System.IO.File.Exists(strFileToCopy) = True Then
                System.IO.File.Copy(strFileToCopy, strEDIFile)
            End If
            objSheet.Cells(dr(i).Item("Row"), dr(i).Item("Col")) = strEDIImageName

            j += 2
        Next
        ' --------------------------------------------------------------------

    End Sub

    Private Function ImportOneRow(ByVal strData0String As String, ByRef intRow As Integer, Optional ByVal importThru As ImportThrough = ImportThrough.Oledb) As Boolean
        Dim strQryFields(), strNewID0, strNewID1 As String

        ' -------- Insert Data in Table 0 ----------------------

        If importThru = ImportThrough.OpenXML Then
            strQryFields = Split(BuildQueryStringOpenXML(xlsDoc, 0, intRow), "!~|")
            If Not ValidPKValues() Then Return False
        Else : strQryFields = Split(BuildQueryString(0, intRow), "!~|") : End If

        If Trim(strQryFields(0)) = "" Then
            ErrorMessage = "Error while processing Row Number " & Format(intRow, "#") & " for Level 0 "
            Return False
        End If

        strNewID0 = CommonFxn.GenerateNewID(strTable0)
        strQry = " Insert Into " & strTable0 & " ( pRowID, LocID, EDIFileID, " & Trim(strQryFields(0)) & " recUser ) " & _
            " Values ( '" & strNewID0 & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
            " '" & dtFileLog.Rows(0).Item("pRowID") & "', " & _
            " " & Trim(strQryFields(1)) & " '" & CommonFxn.User.ID & "' ) "
        If CommonFxn.ExecuteQuery(strQry) < 0 Then
            CommonFxn.ExecuteQuery("RollBack Tran")
            ErrorMessage = "Error while inserting Row Number " & Format(intRow, "#") & " for Level 0 "
            Return False
        End If
        ' ------------------------------------------------------


        If dtColumnMapping.Select("EDITable>0").Length < 1 Then
            If importThru <> ImportThrough.OpenXML Then intRow += 1
        Else
            While Trim(objSheet.Cells(intRow, intPKColumn).value) <> ""
                If strData0String <> Trim(objSheet.Cells(intRow, intPKColumn).value) Then Exit While

                ' -------- Insert Data in Table 1 ----------------------
                strQryFields = Split(BuildQueryString(1, intRow), "!~|")
                If Trim(strQryFields(0)) <> "" Then
                    strNewID1 = CommonFxn.GenerateNewID(strTable1)
                    strQry = " Insert Into " & strTable1 & " ( pRowID, LocID, EDIData0ID, " & Trim(strQryFields(0)) & " recUser ) " & _
                        " Values ( '" & strNewID1 & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                        " '" & strNewID0 & "', " & _
                        " " & Trim(strQryFields(1)) & " '" & CommonFxn.User.ID & "' ) "
                    If CommonFxn.ExecuteQuery(strQry) < 0 Then
                        CommonFxn.ExecuteQuery("RollBack Tran")
                        ErrorMessage = "Error while processing Row Number " & Format(intRow, "#") & " for Level 1 "
                        Return False
                    End If
                End If
                ' ------------------------------------------------------

                intRow += 1
            End While
        End If

        Return True
    End Function

    Private Function BuildQueryString(ByVal intEDITable As Int16, ByVal intRowNo As Integer) As String
        Dim intCol As Integer
        Dim strValue, strQryFields, strQryValues As String
        Dim drCol() As DataRow

        strQryFields = "" : strQryValues = ""
        ' -------- Build Query String --------------------------
        drCol = dtColumnMapping.Select("EDITable = " & intEDITable & " ", "ColumnNumber")
        For intCol = 0 To drCol.Length - 1
            strValue = ""
            If drCol(intCol).Item("ColumnNumber") = 0 Then      ' Constants
                strValue = "'" & drCol(intCol).Item("ColumnName") & "'"
            ElseIf drCol(intCol).Item("ColumnNumber") > 0 Then  ' Values from the File
                If drCol(intCol).Item("DataType") = "D" Then
                    If Trim(objSheet.Cells(intRowNo, drCol(intCol).Item("ColumnNumber")).value) <> "" Then
                        strValue = "'" & Format(objSheet.Cells(intRowNo, drCol(intCol).Item("ColumnNumber")).value, "dd-MMM-yyyy") & "'"
                    End If
                ElseIf drCol(intCol).Item("DataType") = "N" Then
                    strValue = Val(objSheet.Cells(intRowNo, drCol(intCol).Item("ColumnNumber")).value)
                Else
                    strValue = "'" & Replace(objSheet.Cells(intRowNo, drCol(intCol).Item("ColumnNumber")).value, "'", "''") & "'"
                End If
            Else                                                ' Some Function
            End If
            If Trim(strValue) <> "" Then
                strQryFields &= drCol(intCol).Item("FieldName") & ", "
                strQryValues &= strValue & ", "
            End If
        Next
        ' ------------------------------------------------------
        Return strQryFields & "!~|" & strQryValues
    End Function
#End Region
#Region " Import Excel File Via OpenXML "

    Dim openXMLCommon As OpenXMLCommon

    Dim xlsDoc As SpreadsheetDocument
    Dim workbookPart As WorkbookPart
    Dim workSheet As Spreadsheet.Worksheet
    Dim stringTablePart As SharedStringTablePart
    Dim sheet As Spreadsheet.Sheet
    Dim row, firstRow, lastRow As Spreadsheet.Row
    Dim cell As Spreadsheet.Cell

    Dim strSheetName As String

    Private Function ImportExcelViaOpenXML(ByVal hasHeader As Boolean) As Boolean

        openXMLCommon = New OpenXMLCommon(CommonFxn)
        Dim intRow, intCount0, rowLoop As Integer
        Dim strData0String, str0TempFile, str0TempFolder As String

        Try

            If Not ActivateExcel(openXMLCommon, hasHeader) Then Return False

            intRow = IIf(hasHeader, 2, 1) : intCount0 = 0

            For rowLoop = intRow To lastRow.RowIndex.Value
                row = openXMLCommon.GetRow(workSheet, rowLoop)
                cell = openXMLCommon.GetCell(row, intPKColumn)


                strData0String = Trim(openXMLCommon.ReadCellValue(cell, stringTablePart))
                If Trim(strData0String) = "" Then Continue For
                If Not ImportOneRow(strData0String, rowLoop, ImportThrough.OpenXML) Then
                    Return False
                End If
                intCount0 += 1
            Next

            ErrorMessage = " Total of " & Format(intCount0, "#") & " " & strBusinessPKName & " is being imported "
        Catch ex As Exception
            ErrorMessage = ex.Message.ToString()
        Finally
            ' -- Close Execl Application -----------------------------------------
            openXMLCommon.CloseExcelFile(strSheetName)
            ' --------------------------------------------------------------------
        End Try
        ' --------------------------------------------------------------------

        Return True
    End Function
    Private Function ActivateExcel(ByVal openXMLCommon As OpenXMLCommon, ByVal hasHeaeder As Boolean) As Boolean

        ' -- Open Excel File & Activate Variables ----------------------------
        If Not IO.File.Exists(Trim(strFileName)) Then Return False
        ' --------------------------------------------------------------------

        ' -- Open Excel File & Activate Variables ----------------------------

        openXMLCommon.ActivateExcelFile(Trim(strFileName))
        xlsDoc = openXMLCommon.SpreadSheet

        If IsNothing(xlsDoc) Then Return False

        workbookPart = openXMLCommon.GetPart(xlsDoc, openXMLCommon.XlsPartType.WorkBookPart)
        sheet = openXMLCommon.GetPart(xlsDoc, openXMLCommon.XlsPartType.Sheet)

        strSheetName = sheet.Name

        workSheet = openXMLCommon.GetPart(xlsDoc, openXMLCommon.XlsPartType.WorkSheet, strSheetName)
        stringTablePart = openXMLCommon.GetPart(xlsDoc, openXMLCommon.XlsPartType.SharedStringTableParts, strSheetName)

        ' --------------------------------------------------------------------

        If IsNothing(workSheet) Then Return False

        lastRow = workSheet.Descendants(Of DocumentFormat.OpenXml.Spreadsheet.Row)().LastOrDefault()
        firstRow = workSheet.Descendants(Of DocumentFormat.OpenXml.Spreadsheet.Row)().FirstOrDefault()

        If IsNothing(firstRow) OrElse IsNothing(lastRow) Then Return False

        If hasHeaeder AndAlso firstRow.RowIndex.Value = lastRow.RowIndex.Value Then Return False

        Return True
    End Function
    Private Function BuildQueryStringOpenXML(ByVal xlsDoc As SpreadsheetDocument, ByVal intEDITable As Int16, ByVal intRowNo As Integer) As String
        Dim intCol As Integer
        Dim strValue, strQryFields, strQryValues, strVal, strEDIFile, strEDIImageName As String
        Dim drCol() As DataRow
        Dim bTryDbl As Boolean
        Dim dblValue As Double

        strQryFields = "" : strQryValues = ""
        ' -------- Build Query String --------------------------
        drCol = dtColumnMapping.Select("EDITable = " & intEDITable & " ", "ColumnNumber")
        For intCol = 0 To drCol.Length - 1
            strValue = "" : strVal = Trim(openXMLCommon.ReadCellValue(xlsDoc, strSheetName, Val(drCol(intCol).Item("ColumnNumber")), intRowNo))
            If drCol(intCol).Item("ColumnNumber") = 0 Then      ' Constants
                strValue = "'" & drCol(intCol).Item("ColumnName") & "'"
            ElseIf drCol(intCol).Item("ColumnNumber") > 0 Then  ' Values from the File
                If drCol(intCol).Item("DataType") = "D" Then
                    If strVal <> "" Then
                        Try
                            strValue = "'" & DateTime.FromOADate(Convert.ToDouble(strVal)).ToString & "'"
                        Catch ex As FormatException
                            strValue = strVal
                        End Try

                    End If
                ElseIf drCol(intCol).Item("DataType") = "N" Then
                    strValue = Format(Val(strVal), "###0.0000")
                ElseIf drCol(intCol).Item("DataType") = "I" Then
                    strEDIImageName = "img_" & Trim(dtFileLog.Rows(0).Item("pRowID")) & "_" & Format(intRowNo, "000") _
                            & "_" & Format(Val(drCol(intCol).Item("ColumnNumber")), "000") & ".gif"
                    strEDIFile = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput) & "EDIImportImages\"
                    strValue = "'" & openXMLCommon.GenerateImage(xlsDoc, Val(drCol(intCol).Item("ColumnNumber")) - 1, intRowNo - 1, strEDIFile, strEDIImageName) & "'"
                ElseIf drCol(intCol).Item("DataType") = "J" Then
                    strEDIImageName = "img_" & Trim(dtFileLog.Rows(0).Item("pRowID")) & "_" & Format(intRowNo - 1, "000") _
                            & "_" & Format(Val(drCol(intCol).Item("ColumnNumber")), "000")
                    strEDIFile = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput) & "EDIImportImages\"
                    strValue = "'" & openXMLCommon.GenerateMultipleImages(xlsDoc, Val(drCol(intCol).Item("ColumnNumber")) - 1, intRowNo - 1, strEDIFile, strEDIImageName, "") & "'"
                Else
                    strValue = "'" & Replace(strVal, "'", "''") & "'"
                End If
            Else                                                ' Some Function
            End If
            If Trim(strValue) <> "" Then
                strQryFields &= drCol(intCol).Item("FieldName") & ", "
                strQryValues &= strValue & ", "
            End If
        Next
        ' ------------------------------------------------------
        Return strQryFields & "!~|" & strQryValues
    End Function
    Private Function ValidPKValues() As Boolean
        Return True
    End Function
#End Region
#Region " Import Excel File Via Oledb "
    Public Function ImportExcelViaOleDB(Optional ByVal iWorkType As Int16 = 0) As Boolean
        If Trim(strFileName) = "" Then Return True
        Dim dtExlObj As DataTable
        Dim intRow, intCount0 As Integer
        Dim strData0String As String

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
        Catch ex As Exception
            ErrorMessage = " ERROR while reading Data " & Environment.NewLine & ex.Message
            ExlObj.CloseConnection()
            Return False
        End Try


        Try
            ' -- Parse & Save Inmages --------------------------------------------
            'If dtFileLog.Rows(0).Item("hasImages") > 0 Then
            '    str0TempFolder = FrontObject.removeZeros(CommonFxn.User.ID, 3)
            '    ExtractAndSaveImages(objSheet, Trim(dtFileLog.Rows(0).Item("pRowID")), str0TempFolder)
            'End If
            ' --------------------------------------------------------------------

            intRow = 0 : intCount0 = 0
            Do While intRow < dtData.Rows.Count
                strData0String = Trim(dtData.Rows(intRow)(intPKColumn - 1))
                If iWorkType > 0 Then
                    If Not ImportOneRowViaOleDB_Default(strData0String, intRow, iWorkType) Then Return False
                Else
                    If Not ImportOneRowViaOleDB(strData0String, intRow) Then Return False
                End If
                intCount0 += 1
            Loop

            ErrorMessage = " Total of " & Format(intCount0, "#") & " " & strBusinessPKName & " is being imported "
            dtData = Nothing
            '' -- Remove Folder ---------------------------------------------------
            'If dtFileLog.Rows(0).Item("hasImages") > 0 Then
            '    str0TempFile = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput) & "EDI\" & str0TempFolder & ".html"
            '    If System.IO.File.Exists(str0TempFile) Then System.IO.File.Delete(str0TempFile)

            '    str0TempFile = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput) & "EDI\" & str0TempFolder & "_files"
            '    If System.IO.Directory.Exists(str0TempFile) Then System.IO.Directory.Delete(str0TempFile, True)
            'End If

        Catch ex As Exception
            ErrorMessage = "Error while processing Row Number " & Format(intRow + 1, "#") & "." & _
                "Total of " & Format(intCount0, "#") & " " & strBusinessPKName & " is being imported "
            dtData = Nothing

            Return False
            ' -- Remove Folder ---------------------------------------------------
            'If dtFileLog.Rows(0).Item("hasImages") > 0 Then
            '    str0TempFile = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput) & "EDI\" & str0TempFolder & ".html"
            '    If System.IO.File.Exists(str0TempFile) Then System.IO.File.Delete(str0TempFile)

            '    str0TempFile = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput) & "EDI\" & str0TempFolder & "_files"
            '    If System.IO.Directory.Exists(str0TempFile) Then System.IO.Directory.Delete(str0TempFile, True)
            'End If

        End Try
        ' --------------------------------------------------------------------

        Return True
    End Function

    Private Function ImportOneRowViaOleDB(ByVal strData0String As String, ByRef intRow As Integer) As Boolean
        Dim strQryFields(), strNewID0, strNewID1 As String

        ' -------- Insert Data in Table 0 ----------------------
        strQryFields = Split(BuildQueryStringViaOleDB(0, intRow), "!~|")
        If Trim(strQryFields(0)) = "" Then
            ErrorMessage = "Error while processing Row Number " & Format(intRow, "#") & " for Level 0 "
            Return False
        End If

        strNewID0 = CommonFxn.GenerateNewID(strTable0)
        strQry = " INSERT INTO " & strTable0 & " ( pRowID, LocID, EDIFileID, " & Trim(strQryFields(0)) & " recUser ) " & _
            " Values ( '" & strNewID0 & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
            " '" & dtFileLog.Rows(0).Item("pRowID") & "', " & _
            " " & Trim(strQryFields(1)) & " '" & CommonFxn.User.ID & "' ) "
        If CommonFxn.ExecuteQuery(strQry) < 0 Then
            CommonFxn.ExecuteQuery("RollBack Tran")
            ErrorMessage = "Error while inserting Row Number " & Format(intRow, "#") & " for Level 0 "
            Return False
        End If
        ' ------------------------------------------------------

        If dtColumnMapping.Select("EDITable>0").Length < 1 Then
            intRow += 1
        Else
            While intRow < dtData.Rows.Count
                If Trim(strData0String) <> Trim(dtData.Rows(intRow)(intPKColumn - 1)) Then Exit While

                ' -------- Insert Data in Table 1 ----------------------
                strQryFields = Split(BuildQueryStringViaOleDB(1, intRow), "!~|")
                If Trim(strQryFields(0)) <> "" Then
                    strNewID1 = CommonFxn.GenerateNewID(strTable1)
                    strQry = " Insert Into " & strTable1 & " ( pRowID, LocID, EDIData0ID, " & Trim(strQryFields(0)) & " recUser ) " & _
                        " Values ( '" & strNewID1 & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                        " '" & strNewID0 & "', " & _
                        " " & Trim(strQryFields(1)) & " '" & CommonFxn.User.ID & "' ) "
                    If CommonFxn.ExecuteQuery(strQry) < 0 Then
                        CommonFxn.ExecuteQuery("RollBack Tran")
                        ErrorMessage = "Error while processing Row Number " & Format(intRow, "#") & " for Level 1 "
                        Return False
                    End If
                End If
                ' ------------------------------------------------------

                intRow += 1
            End While
        End If

        Return True
    End Function

    Private Function BuildQueryStringViaOleDB(ByVal intEDITable As Int16, ByVal intRowNo As Integer) As String
        Dim intCol, intColNo As Integer
        Dim strValue, strRowVal, strQryFields, strQryValues As String
        Dim drCol() As DataRow

        strQryFields = "" : strQryValues = ""
        ' -------- Build Query String --------------------------
        drCol = dtColumnMapping.Select("EDITable = " & intEDITable & " ", "ColumnNumber")
        For intCol = 0 To drCol.Length - 1
            strValue = ""
            intColNo = Val(drCol(intCol).Item("ColumnNumber"))
            If intColNo = 0 Then      ' Constants
                strValue = "'" & drCol(intCol).Item("ColumnName") & "'"
            ElseIf intColNo > 0 Then  ' Values from the File
                strRowVal = ""
                If Not IsDBNull(dtData.Rows(intRowNo)(intColNo - 1)) Then
                    strRowVal = dtData.Rows(intRowNo)(intColNo - 1).ToString().Trim()
                End If
                If drCol(intCol).Item("DataType") = "D" Then
                    strValue = CommonFxn.DateCheck.GetStr2DateToSave(strRowVal)
                ElseIf drCol(intCol).Item("DataType") = "N" Then
                    strValue = Val(strRowVal)
                Else
                    strValue = "'" & Replace(strRowVal, "'", "''") & "'"
                End If
            Else                                                ' Some Function
            End If
            If Trim(strValue) <> "" Then
                strQryFields &= drCol(intCol).Item("FieldName") & ", "
                strQryValues &= strValue & ", "
            End If
        Next
        ' ------------------------------------------------------
        Return strQryFields & "!~|" & strQryValues
    End Function

    'Private Function ManipulateDataTableSchema(ByVal dtData As DataTable) As Boolean
    '    Dim strVal, strNewID0, strLocID, strFileLogID As String
    '    Dim iMaxID0, IMaxID1, iLoop As Integer
    '    Dim dtTable0, dtTable1 As DataTable
    '    Dim drCol0() As DataRow

    '    dtTable0 = New DataTable
    '    strLocID = CommonFxn.ApplicationValues.Item("Location")
    '    drCol0 = dtColumnMapping.Select("EDITable = 0 ", "ColumnNumber")

    '    '   -- Add Columns - Hard coded ------------------------------------
    '    Try
    '        dtTable0.Columns.Add("pRowID")
    '        dtTable0.Columns.Add("LocID")
    '        dtTable0.Columns.Add("recUser")
    '        For iLoop = 0 To drCol0.Length - 1
    '            dtTable0.Columns.Add("recUser")
    '        Next
    '    Catch
    '        Return False
    '    End Try
    '    ' ---------------------------------------------------------------

    '    ' ---- Compute Data Tables RowID --------------------------------
    '    strVal = FrontObject.RetrieveInfo(strTable0, "LocID = '" & strLocID & "'", "MAX(pRowID)")
    '    If Trim(strVal) <> "" Then iMaxID0 = Val(strVal.Substring(3))

    '    If Trim(strTable1) <> "" Then
    '        strVal = FrontObject.RetrieveInfo(strTable1, "LocID = '" & strLocID & "'", "MAX(pRowID)")
    '        If Trim(strVal) <> "" Then IMaxID1 = Val(strVal.Substring(3))
    '    End If
    '    ' ---------------------------------------------------------------

    '    ' ---------------------------------------------------------------
    '    strFileLogID = dtFileLog.Rows(0).Item("pRowID")
    '    ' -- Populate Data -----------------------------------------------
    '    Try
    '        For iLoop = 0 To dtData.Rows.Count - 1
    '            iMaxID0 += 1
    '            strNewID0 = strLocID & String.Format(iMaxID0, "0000000")
    '            dtData.Rows(iLoop)("pRowID") = strNewID0
    '            dtData.Rows(iLoop)("LocID") = strLocID
    '            dtData.Rows(iLoop)("EDIFileID") = strFileLogID
    '            dtData.Rows(iLoop)("recUser") = CommonFxn.User.ID
    '        Next
    '        dtData.AcceptChanges()
    '    Catch
    '        Return False
    '    End Try
    '    ' ---------------------------------------------------------------

    '    Return True
    'End Function

    Private Function ImportOneRowViaOleDB_Default(ByVal strData0String As String, ByRef intRow As Integer, Optional ByVal iWorkType As Int16 = 0) As Boolean
        Dim strQryFields(), strNewID0, strNewID1, sLastDS, sLastID, sCheckQuery, strNewID2, strNewID3, strBLFieldName1 As String

        ' -------- Insert Data in Table 0 ----------------------
        strQryFields = Split(BuildQueryStringViaOleDB(0, intRow), "!~|")
        If Trim(strQryFields(0)) = "" Then
            ErrorMessage = "Error while processing Row Number " & Format(intRow, "#") & " for Level 0 "
            Return False
        End If


        strNewID0 = CommonFxn.GenerateNewID(strTable0)
        strQry = " INSERT INTO " & strTable0 & " ( pRowID, LocID, EDIFileID, " & Trim(strQryFields(0)) & " recUser ) " & _
            " Values ( '" & strNewID0 & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
            " '" & dtFileLog.Rows(0).Item("pRowID") & "', " & _
            " " & Trim(strQryFields(1)) & " '" & CommonFxn.User.ID & "' ) "
        If CommonFxn.ExecuteQuery(strQry) < 0 Then
            CommonFxn.ExecuteQuery("RollBack Tran")
            ErrorMessage = "Error while inserting Row Number " & Format(intRow, "#") & " for Level 0 "
            Return False
        End If
        ' ------------------------------------------------------

        If dtColumnMapping.Select("EDITable>0").Length < 1 Then
            intRow += 1
        Else
            strBLFieldName1 = dtColumnMapping.Select("EDITable>0 and BusinessPrimaryKey=1").CopyToDataTable.Rows(0).Item("ColumnName")
            sLastDS = "" : sLastID = ""
            While intRow < dtData.Rows.Count
                If Trim(strData0String) <> Trim(dtData.Rows(intRow)(intPKColumn - 1)) Then Exit While

                If Trim(sLastDS) = Trim(dtData.Rows(intRow)(strBLFieldName1)) Then

                    If iWorkType = 3 Then '// For GMAX according PO Entry 

                        If Trim(dtData.Rows(intRow)("Color").ToString()) <> "" And sLastID <> "" Then
                            strNewID3 = CommonFxn.GenerateNewID("EDIImportFileData2")
                            sCheckQuery = "Insert Into EDIImportFileData2(pRowID,LocID,EDIData1ID,ColorName,recEnable,recAddUser,recAdddt)" & _
                           " Values('" & strNewID3 & "','" & CommonFxn.ApplicationValues.Item("Location") & "','" & sLastID & "','" & Trim(dtData.Rows(intRow)("Color").ToString()) & "',1,'" & CommonFxn.User.ID & "',GetDate()) "
                            If CommonFxn.ExecuteQuery(sCheckQuery) < 0 Then
                                CommonFxn.ExecuteQuery("RollBack Tran")
                                ErrorMessage = "Error while processing Row Number " & Format(intRow, "#") & " for Level 2 "
                                Return False
                            End If

                            'SizeWise Detail Start
                            If Trim(dtData.Rows(intRow)("SizeGroup").ToString()) <> "" Then
                                If Not InsertSizeWiseBreakUp(2, strNewID3, Trim(dtData.Rows(intRow)("SizeBreakup").ToString()), Trim(dtData.Rows(intRow)("SizeWiseQty").ToString())) Then
                                    ErrorMessage = "Error while processing Row Number " & Format(intRow, "#") & " for Level 1 "
                                    Return False
                                End If
                            End If
                            'SizeWise Detail End

                        End If

                    ElseIf iWorkType = 2 Then   '// For Krimson according PO Entry 
                        If Trim(dtData.Rows(intRow)("Color").ToString()) <> "" And sLastID <> "" Then
                            strNewID2 = CommonFxn.GenerateNewID("EDIImportFileData2")
                            sCheckQuery = "Insert Into EDIImportFileData2(pRowID,LocID,EDIData1ID,ColorName,recEnable,recAddUser,recAdddt)" & _
                           " Values('" & strNewID2 & "','" & CommonFxn.ApplicationValues.Item("Location") & "','" & sLastID & "','" & Trim(dtData.Rows(intRow)("Color").ToString()) & "',1,'" & CommonFxn.User.ID & "',GetDate()) "
                            If CommonFxn.ExecuteQuery(sCheckQuery) < 0 Then
                                CommonFxn.ExecuteQuery("RollBack Tran")
                                ErrorMessage = "Error while processing Row Number " & Format(intRow, "#") & " for Level 2 "
                                Return False
                            End If
                        End If
                        If dtData.Columns.Contains("ConsigneePort") Then
                            If Trim(dtData.Rows(intRow)("ConsigneePort").ToString()) <> "" And sLastID <> "" Then
                                strNewID3 = CommonFxn.GenerateNewID("EDIImportFileData3")
                                sCheckQuery = "Insert Into EDIImportFileData3(pRowID,LocID,EDIData1ID,ConsigneePortName,Qty,recEnable,recAddUser,recAdddt)" & _
                             " Values('" & strNewID3 & "','" & CommonFxn.ApplicationValues.Item("Location") & "','" & sLastID & "','" & Trim(dtData.Rows(intRow)("ConsigneePort").ToString()) & "'," & Val(dtData.Rows(intRow)("Order Qty").ToString()) & ",1,'" & CommonFxn.User.ID & "',GetDate()) "
                                If CommonFxn.ExecuteQuery(sCheckQuery) < 0 Then
                                    CommonFxn.ExecuteQuery("RollBack Tran")
                                    ErrorMessage = "Error while processing Row Number " & Format(intRow, "#") & " for Level 3 "
                                    Return False
                                End If
                            End If
                        End If
                        'SizeWise Detail Start
                        If dtData.Columns.Contains("SizeGroup") Then
                            If Trim(dtData.Rows(intRow)("SizeGroup").ToString()) <> "" Then
                                If Not InsertSizeWiseBreakUp(3, strNewID3, Trim(dtData.Rows(intRow)("SizeBreakup").ToString()), Trim(dtData.Rows(intRow)("SizeWiseQty").ToString())) Then
                                    ErrorMessage = "Error while processing Row Number " & Format(intRow, "#") & " for Level 1 "
                                    Return False
                                End If
                            End If
                            'SizeWise Detail End
                        End If
                    Else
                        If Trim(dtData.Rows(intRow)("Color").ToString()) <> "" And sLastID <> "" Then
                            strNewID2 = CommonFxn.GenerateNewID("EDIImportFileData2")
                            sCheckQuery = "Insert Into EDIImportFileData2(pRowID,LocID,EDIData1ID,ColorName,recEnable,recAddUser,recAdddt)" & _
                           " Values('" & strNewID2 & "','" & CommonFxn.ApplicationValues.Item("Location") & "','" & sLastID & "','" & Trim(dtData.Rows(intRow)("Color").ToString()) & "',1,'" & CommonFxn.User.ID & "',GetDate()) "
                            If CommonFxn.ExecuteQuery(sCheckQuery) < 0 Then
                                CommonFxn.ExecuteQuery("RollBack Tran")
                                ErrorMessage = "Error while processing Row Number " & Format(intRow, "#") & " for Level 2 "
                                Return False
                            End If
                        End If
                        'If dtData.Columns.Contains("ConsigneePort") Then
                        '    If Trim(dtData.Rows(intRow)("ConsigneePort").ToString()) <> "" And sLastID <> "" Then
                        '        strNewID3 = CommonFxn.GenerateNewID("EDIImportFileData3")
                        '        sCheckQuery = "Insert Into EDIImportFileData3(pRowID,LocID,EDIData1ID,ConsigneePortName,Qty,recEnable,recAddUser,recAdddt)" & _
                        '     " Values('" & strNewID3 & "','" & CommonFxn.ApplicationValues.Item("Location") & "','" & sLastID & "','" & Trim(dtData.Rows(intRow)("ConsigneePort").ToString()) & "'," & Val(dtData.Rows(intRow)("Order Qty").ToString()) & ",1,'" & CommonFxn.User.ID & "',GetDate()) "
                        '        If CommonFxn.ExecuteQuery(sCheckQuery) < 0 Then
                        '            CommonFxn.ExecuteQuery("RollBack Tran")
                        '            ErrorMessage = "Error while processing Row Number " & Format(intRow, "#") & " for Level 3 "
                        '            Return False
                        '        End If
                        '    End If
                        'End If
                        'SizeWise Detail Start
                        If dtData.Columns.Contains("SizeGroup") Then
                            If Trim(dtData.Rows(intRow)("SizeGroup").ToString()) <> "" Then
                                If Not InsertSizeWiseBreakUp(2, strNewID2, Trim(dtData.Rows(intRow)("SizeBreakup").ToString()), Trim(dtData.Rows(intRow)("SizeWiseQty").ToString())) Then
                                    ErrorMessage = "Error while processing Row Number " & Format(intRow, "#") & " for Level 1 "
                                    Return False
                                End If
                            End If
                            'SizeWise Detail End
                        End If
                    End If
                    'intRow += 1
                    'Continue While
                End If

                ' -------- Insert Data in Table 1 ----------------------
                strQryFields = Split(BuildQueryStringViaOleDB(1, intRow), "!~|")
                If Trim(strQryFields(0)) <> "" Then
                    strNewID1 = CommonFxn.GenerateNewID(strTable1)
                    strQry = " Insert Into " & strTable1 & " ( pRowID, LocID, EDIData0ID, " & Trim(strQryFields(0)) & " recUser ) " & _
                        " Values ( '" & strNewID1 & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                        " '" & strNewID0 & "', " & _
                        " " & Trim(strQryFields(1)) & " '" & CommonFxn.User.ID & "' ) "
                    If CommonFxn.ExecuteQuery(strQry) < 0 Then
                        CommonFxn.ExecuteQuery("RollBack Tran")
                        ErrorMessage = "Error while processing Row Number " & Format(intRow, "#") & " for Level 1 "
                        Return False
                    End If
                    'SizeWise Detail Start
                    If iWorkType = 3 Then
                        If Trim(dtData.Rows(intRow)("SizeGroup").ToString()) <> "" Then
                            If Not InsertSizeWiseBreakUp(1, strNewID1, Trim(dtData.Rows(intRow)("SizeBreakup")), Trim(dtData.Rows(intRow)("SizeWiseQty"))) Then
                                ErrorMessage = "Error while processing Row Number " & Format(intRow, "#") & " for Level 1 "
                                Return False
                            End If
                        End If
                    Else
                        If dtData.Columns.Contains("SizeGroup") Then
                            If Trim(dtData.Rows(intRow)("SizeGroup").ToString()) <> "" Then
                                If Not InsertSizeWiseBreakUp(1, strNewID1, Trim(dtData.Rows(intRow)("SizeBreakup")), Trim(dtData.Rows(intRow)("SizeWiseQty"))) Then
                                    ErrorMessage = "Error while processing Row Number " & Format(intRow, "#") & " for Level 1 "
                                    Return False
                                End If
                            End If
                        End If

                    End If

                    'SizeWise Detail End                  
                    sLastDS = dtData.Rows(intRow).Item(strBLFieldName1).ToString()
                    sLastID = strNewID1

                End If
                ' ------------------------------------------------------

                intRow += 1
            End While
        End If

        Return True
    End Function
    Private Function InsertSizeWiseBreakUp(ByVal iType As Int16, ByVal sSubID As String, ByVal sStringID As String, ByVal sStringDS As String) As Boolean
        Dim sStringIDArray(), sStringDSArray(), sQRY As String
        sStringIDArray = sStringID.Split("|")
        sStringDSArray = sStringDS.Split("|")
        If sStringIDArray.Length > 0 And sStringDSArray.Length > 0 Then
            For I = 0 To sStringIDArray.Length - 1
                sQRY = "Insert Into EDIImportFileData4(pRowID,LocID,EDIData" & iType & "ID,SizeDs,Qty,recEnable,recAddUser,recAdddt)" & _
                 " Values('" & CommonFxn.GenerateNewID("EDIImportFileData4") & "','" & CommonFxn.ApplicationValues.Item("Location") & "','" & sSubID & "','" & Trim(sStringIDArray(I)) & "'," & Val(sStringDSArray(I)) & ",1,'" & CommonFxn.User.ID & "',GetDate()) "
                If CommonFxn.ExecuteQuery(sQRY) < 0 Then
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    Return False
                End If
            Next

        End If
        Return True
    End Function
#End Region

End Class
