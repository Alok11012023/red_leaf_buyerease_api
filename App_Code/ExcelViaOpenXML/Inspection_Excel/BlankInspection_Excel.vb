Imports Microsoft.VisualBasic
Imports System.IO
Imports DocumentFormat.OpenXml.Packaging
Imports BuyerEaseBH
Imports DocumentFormat.OpenXml.Spreadsheet

Partial Public Class Inspection_Excel

#Region " Blank Inspection File "
    Public Sub CreateBlankInspection(ByVal _strParamInfo As String)

        '' ------------------ CREATE AND ACTIVATE EXCEL FILE ------------------------------
        openXMLCommon = New OpenXMLCommon(CommonFxn)
        If Not openXMLCommon.CreateExcelFile(_strFilePath & _strFileName, "") Then Exit Sub
        openXMLCommon.ActivateExcelFile()
        xlsDoc = openXMLCommon.SpreadSheet
        If IsNothing(xlsDoc) Then Exit Sub

        '' --------------------------------------------------------------------------------

        rowIndex = 1 : colIndex = 1 : styleIndex = ExcelStyle.StyleIndex.BoldWrap
        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Medium, BorderStyleValues.Medium, _
                                            BorderStyleValues.Medium, BorderStyleValues.Medium)
        strParamInfo = _strParamInfo
        LoadDetail_BlankInspection()
        strSheetName = "Report"
        openXMLCommon.CreateSheet(xlsDoc, strSheetName)
        Format_BlankInspection_WS1_Header()
        openXMLCommon.SaveExcelFile(strSheetName)

        strSheetName = "Measurement Chart"
        openXMLCommon.CreateSheet(xlsDoc, strSheetName, , , "A1:Q81", "A1")
        openXMLCommon.SetPageMargins(xlsDoc, strSheetName, 0.3, 0.3, 0.3, 0.3, 0.3, 0.3)
        openXMLCommon.SetPageSetup(xlsDoc, strSheetName, OrientationValues.Portrait, ExcelHelper.PaperSize.A4, , , , 50)

        Format_BlankInspection_WS2_Header()
        openXMLCommon.SaveExcelFile(strSheetName)

        openXMLCommon.CloseExcelFile()

    End Sub

    Private Sub Format_BlankInspection_WS1_Header()

        Dim strfieldvalue, PicName, strQry, strProdCatg, strPoNo As String
        Dim i, intRow As Integer
        colIndex = 1 : rowIndex = 1 : styleIndex = ExcelStyle.StyleIndex.BoldAllCenter
        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Medium, , BorderStyleValues.Medium)

        '-------------- Data Query ----------------------------------------------
        strQry = "Select logoimage as CompanyLogo from CompanyProfile"
        '-------------------------------------------------------------------------
        strQry &= "       " & Chr(253) & "            " & _
                  "Select InvNo, TotalCBM from InvoiceHdr " & _
                  "where InvoiceHdr.pRowID='" & Trim(strParamInfo) & "'"
        '-------------------------------------------------------------------------
        ds2 = CommonFxn.GetData(strQry)
        '-------------------------------------------------------------------------
        'PicName = getCompanyImage() ''ds2.Tables(0).Rows(0).Item("CompanyLogo")
        'Dim pic As String = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput) & Trim(PicName)

        'CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationPath) _
        '                            & "sysImages\HomeImages\" & PicName
        '------------------------Insert Logo----------------------------------------

        openXMLCommon.CreateMergedCells(strSheetName, 1, 1, 2, 5, , styleIndex)
        openXMLCommon.CreateCell(strSheetName, "", 1, 1, 200, , styleIndex, , , True, True)
        openXMLCommon.CreateCell(strSheetName, strCompanyImage, 1, 1, 200, "I", styleIndex, , , True, True)

        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Medium, , BorderStyleValues.Medium)
        openXMLCommon.CreateCell(strSheetName, "", 1, 1, , , styleIndex)

        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, , , BorderStyleValues.Medium)
        openXMLCommon.CreateBlankCell(strSheetName, 2, 1, 13, 1, , styleIndex)

        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, , BorderStyleValues.Medium, BorderStyleValues.Medium)
        openXMLCommon.CreateCell(strSheetName, "", 14, 1, , , styleIndex)
        'openXMLCommon.CreateMergedCells(strSheetName, 1, rowIndex, 1, rowIndex + 1)

        colIndex += 2
        styleIndex = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.BoldAllCenter, 18, "Arial", True, , , )
        openXMLCommon.CreateCell(strSheetName, "Inspection Report (" & " " & ds.Tables(0).Rows(0).Item("Activity") & " ) ", colIndex, rowIndex + 1, , , styleIndex)
        openXMLCommon.CreateMergedCells(strSheetName, colIndex, rowIndex + 1, colIndex + 7, rowIndex + 1) : colIndex += 8

        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, , , BorderStyleValues.Medium)
        openXMLCommon.CreateCell(strSheetName, "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
        openXMLCommon.CreateCell(strSheetName, "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
        openXMLCommon.CreateCell(strSheetName, "", colIndex, rowIndex, , , styleIndex) : colIndex += 1

        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, , BorderStyleValues.Medium, BorderStyleValues.Medium)
        openXMLCommon.CreateCell(strSheetName, "", colIndex, rowIndex, , , styleIndex)

        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, , BorderStyleValues.Medium)
        openXMLCommon.CreateCell(strSheetName, "", 14, rowIndex + 1, , , styleIndex)
        openXMLCommon.CreateCell(strSheetName, "", 14, rowIndex + 2, , , styleIndex)
        openXMLCommon.CreateCell(strSheetName, "", 14, rowIndex + 3, , , styleIndex)
        openXMLCommon.CreateCell(strSheetName, "", 14, rowIndex + 4, , , styleIndex)

        rowIndex += 5 : colIndex = 1 : styleIndex = ExcelStyle.StyleIndex.Bold
        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Medium)
        styleIndex = openXMLCommon.GenerateFontStyleByStyleID(styleIndex, 16, "Arial", True, , , )
        styleIndex = openXMLCommon.GenerateAlignmentStyleByStyleID(styleIndex, , , True)
        openXMLCommon.CreateCell(strSheetName, "INSPECTION RESULTS: ", colIndex, rowIndex, 50, , styleIndex)
        openXMLCommon.CreateMergedCells(strSheetName, colIndex, rowIndex, colIndex + 1, rowIndex) : colIndex += 2

        styleIndex = ExcelStyle.StyleIndex.Bold
        styleIndex = openXMLCommon.GenerateFontStyleByStyleID(styleIndex, 12, "Arial", True, , , )
        styleIndex = openXMLCommon.GenerateAlignmentStyleByStyleID(styleIndex, , , True)

        openXMLCommon.CreateCell(strSheetName, "Accepted", colIndex, rowIndex, 20, , styleIndex) : colIndex += 2
        openXMLCommon.CreateCell(strSheetName, "Rejected", colIndex, rowIndex, 20, , styleIndex) : colIndex += 4
        openXMLCommon.CreateCell(strSheetName, "Re-inspection needed", colIndex, rowIndex, 30, , styleIndex)
        openXMLCommon.CreateMergedCells(strSheetName, colIndex, rowIndex, colIndex + 1, rowIndex) : colIndex += 3
        openXMLCommon.CreateCell(strSheetName, "On Hold", colIndex, rowIndex, , , styleIndex)
        openXMLCommon.CreateMergedCells(strSheetName, colIndex, rowIndex, colIndex + 1, rowIndex) : colIndex += 2

        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, , BorderStyleValues.Medium)
        openXMLCommon.CreateCell(strSheetName, "", colIndex, rowIndex, , , styleIndex)

        styleIndex = ExcelStyle.StyleIndex.Bold
        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Medium, , BorderStyleValues.Medium)

        rowIndex += 1 : colIndex = 1
        openXMLCommon.CreateCell(strSheetName, "", colIndex, rowIndex, , , styleIndex) : colIndex += 1

        styleIndex = ExcelStyle.StyleIndex.Bold
        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, , , BorderStyleValues.Medium)
        For iLoop As Integer = 2 To 14
            If iLoop = 14 Then styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, , BorderStyleValues.Medium, BorderStyleValues.Medium)
            openXMLCommon.CreateCell(strSheetName, "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
        Next

        rowIndex += 1 : colIndex = 1
        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Medium)
        styleIndex = openXMLCommon.GenerateFontStyleByStyleID(styleIndex, 12, "Arial", True, , , )

        openXMLCommon.CreateCell(strSheetName, "Arival Time: ", colIndex, rowIndex, , , styleIndex)
        openXMLCommon.CreateMergedCells(strSheetName, colIndex, rowIndex, colIndex + 1, rowIndex, , styleIndex) : colIndex += 2

        styleIndex = ExcelStyle.StyleIndex.Bold
        styleIndex = openXMLCommon.GenerateFontStyleByStyleID(styleIndex, 12, "Arial", True, , , )

        openXMLCommon.CreateCell(strSheetName, "Inspection Started: ", colIndex, rowIndex, , , styleIndex)
        openXMLCommon.CreateMergedCells(strSheetName, colIndex, rowIndex, colIndex + 7, rowIndex) : colIndex += 8

        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, , BorderStyleValues.Medium)
        styleIndex = openXMLCommon.GenerateFontStyleByStyleID(styleIndex, 12, "Arial", True, , , )

        openXMLCommon.CreateCell(strSheetName, "Inspection Report No.:" & " " & FrontObject.removeZeros(strParamInfo, 3), colIndex, rowIndex, , , styleIndex)

        'styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, , BorderStyleValues.Medium)
        openXMLCommon.CreateCell(strSheetName, "", colIndex + 3, rowIndex, , , styleIndex)

        openXMLCommon.CreateMergedCells(strSheetName, colIndex, rowIndex, colIndex + 3, rowIndex) : colIndex += 4

        rowIndex += 1 : colIndex = 1 : styleIndex = ExcelStyle.StyleIndex.Bold
        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Medium)
        styleIndex = openXMLCommon.GenerateFontStyleByStyleID(styleIndex, 12, "Arial", True, , , )

        If ds.Tables(1).Rows.Count > 0 AndAlso ds.Tables(1).Rows(0).Item("InspectedTillDate") <> 0 Then
            openXMLCommon.CreateCell(strSheetName, "Completed:" & " " & ds.Tables(1).Rows(0).Item("InspectedTillDate"), colIndex, rowIndex, , , styleIndex)
        Else
            openXMLCommon.CreateCell(strSheetName, "Completed:" & " ", colIndex, rowIndex, , , styleIndex)
        End If
        openXMLCommon.CreateMergedCells(strSheetName, colIndex, rowIndex, colIndex + 1, rowIndex) : colIndex += 2

        styleIndex = ExcelStyle.StyleIndex.DefaultRightAlign
        styleIndex = openXMLCommon.GenerateFontStyleByStyleID(styleIndex, 12, "Arial", True, , , )

        openXMLCommon.CreateCell(strSheetName, "Shipment pull out - Yes / No                            Shipment pull out Location - Factory / Indian Inc", 13, rowIndex, , , styleIndex)
        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, , BorderStyleValues.Medium)
        openXMLCommon.CreateCell(strSheetName, "", 14, rowIndex, , , styleIndex)

        rowIndex += 1 : colIndex = 1 : styleIndex = ExcelStyle.StyleIndex.Bold
        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Medium, BorderStyleValues.Medium, BorderStyleValues.Thin, BorderStyleValues.Thin)
        styleIndex = openXMLCommon.GenerateFontStyleByStyleID(styleIndex, 12, "Arial", True, , , )

        If ds1.Tables(0).Rows.Count > 0 Then
            strPoNo = ""
            For i = 0 To ds1.Tables(0).Rows.Count - 1
                strfieldvalue = ds1.Tables(0).Rows(i).Item("BuyerPONo")
                strPoNo &= strfieldvalue & ", "
            Next

            strPoNo = strPoNo.Substring(0, strPoNo.Length - 2)
            openXMLCommon.CreateMergedCells(strSheetName, colIndex, rowIndex, colIndex + 1, rowIndex, , styleIndex)
            openXMLCommon.CreateCell(strSheetName, "Date Of Inspection:" & " " & CommonFxn.DateCheck.DateToString(ds.Tables(0).Rows(0).Item("InspectionDt"), intDtFormat), 1, rowIndex, , , styleIndex)
            colIndex += 2

            openXMLCommon.CreateMergedCells(strSheetName, colIndex, rowIndex, colIndex + 5, rowIndex, , styleIndex)
            openXMLCommon.CreateCell(strSheetName, "Vendor:" & " " & ds.Tables(0).Rows(0).Item("Vendor"), colIndex, rowIndex, , , styleIndex)
            colIndex += 6

            openXMLCommon.CreateCell(strSheetName, "P.O.No.:" & " " & strPoNo, colIndex, rowIndex, , , styleIndex)
            openXMLCommon.CreateBlankCell(strSheetName, colIndex + 1, rowIndex, colIndex + 5, rowIndex, , styleIndex)
            openXMLCommon.CreateMergedCells(strSheetName, colIndex, rowIndex, colIndex + 5, rowIndex)

            rowIndex += 1 : colIndex = 1
            openXMLCommon.CreateCell(strSheetName, "Client Name:" & " " & ds.Tables(0).Rows(0).Item("Customer"), 1, 11, , , styleIndex)
            openXMLCommon.CreateMergedCells(strSheetName, colIndex, rowIndex, colIndex + 1, rowIndex) : colIndex += 2
        Else
            openXMLCommon.CreateCell(strSheetName, "Date Of Inspection:", 1, rowIndex, , , styleIndex)
            openXMLCommon.CreateMergedCells(strSheetName, colIndex, rowIndex, colIndex + 1, rowIndex) : colIndex += 2

            openXMLCommon.CreateCell(strSheetName, "Vendor:", colIndex, rowIndex, , , styleIndex)
            openXMLCommon.CreateMergedCells(strSheetName, colIndex, rowIndex, colIndex + 5, rowIndex) : colIndex += 6

            openXMLCommon.CreateCell(strSheetName, "P.O.No.:", colIndex, rowIndex, , , styleIndex)
            openXMLCommon.CreateBlankCell(strSheetName, colIndex + 1, rowIndex, colIndex + 5, rowIndex, , styleIndex)
            openXMLCommon.CreateMergedCells(strSheetName, colIndex, rowIndex, colIndex + 5, rowIndex)

            rowIndex += 1 : colIndex = 1
            openXMLCommon.CreateCell(strSheetName, "Client Name:", 1, 11, , , styleIndex)
            openXMLCommon.CreateMergedCells(strSheetName, colIndex, rowIndex, colIndex + 1, rowIndex) : colIndex += 2
        End If

        If ds.Tables(1).Rows.Count > 0 Then
            strProdCatg = ""
            For i = 0 To ds.Tables(1).Rows.Count - 1
                If InStr(strProdCatg, Trim(ds.Tables(1).Rows(i).Item("ProdCatg"))) < 1 Then
                    strProdCatg &= IIf(Trim(strProdCatg) = "", "", ",") & Trim(ds.Tables(1).Rows(i).Item("ProdCatg"))
                End If
            Next
            openXMLCommon.CreateCell(strSheetName, "Product Category:" & " " & strProdCatg, colIndex, rowIndex, , , styleIndex)
            openXMLCommon.CreateMergedCells(strSheetName, colIndex, rowIndex, colIndex + 5, rowIndex) : colIndex += 6
        Else
            openXMLCommon.CreateCell(strSheetName, "Product Category:" & " ", colIndex, rowIndex, , , styleIndex)
            openXMLCommon.CreateMergedCells(strSheetName, colIndex, rowIndex, colIndex + 5, rowIndex) : colIndex += 6
        End If

        If ds1.Tables(0).Rows.Count > 0 AndAlso ds2.Tables(1).Rows.Count > 0 Then
            openXMLCommon.CreateCell(strSheetName, "Invoice No." & " " & ds2.Tables(1).Rows(0).Item("InvNo"), colIndex, rowIndex, , , styleIndex)
            openXMLCommon.CreateMergedCells(strSheetName, colIndex, rowIndex, colIndex + 2, rowIndex) : colIndex += 3
            openXMLCommon.CreateCell(strSheetName, "Total CBM:" & " " & ds2.Tables(1).Rows(0).Item("TotalCBM"), colIndex, rowIndex, , , styleIndex)
            openXMLCommon.CreateBlankCell(strSheetName, colIndex + 1, rowIndex, colIndex + 2, rowIndex, , styleIndex)
            openXMLCommon.CreateMergedCells(strSheetName, colIndex, rowIndex, colIndex + 2, rowIndex) : colIndex += 2
        Else
            openXMLCommon.CreateCell(strSheetName, "Invoice No." & " ", colIndex, rowIndex, , , styleIndex)
            openXMLCommon.CreateMergedCells(strSheetName, colIndex, rowIndex, colIndex + 2, rowIndex) : colIndex += 3

            openXMLCommon.CreateCell(strSheetName, "Total CBM:" & " ", colIndex, rowIndex, , , styleIndex)
            openXMLCommon.CreateBlankCell(strSheetName, colIndex + 1, rowIndex, colIndex + 2, rowIndex, , styleIndex)
            openXMLCommon.CreateMergedCells(strSheetName, colIndex, rowIndex, colIndex + 2, rowIndex) : colIndex += 2
        End If
        rowIndex += 1 : colIndex = 1

        If ds1.Tables(0).Rows.Count > 0 Then
            styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Medium, , BorderStyleValues.Thin, BorderStyleValues.Medium)
            openXMLCommon.CreateCell(strSheetName, "AQL :" & " " & ds.Tables(0).Rows(0).Item("InspAbbrv"), colIndex, rowIndex, , , styleIndex) : colIndex += 1

            styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, , BorderStyleValues.Medium, BorderStyleValues.Thin, BorderStyleValues.Medium)
            openXMLCommon.CreateCell(strSheetName, "  " & ds.Tables(0).Rows(0).Item("QualityLevelMJ"), colIndex, rowIndex, 20, , styleIndex) : colIndex += 1
        Else
            styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Medium, , BorderStyleValues.Thin, BorderStyleValues.Medium)
            openXMLCommon.CreateCell(strSheetName, "AQL :" & " ", colIndex, rowIndex, , , styleIndex) : colIndex += 1

            styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, , BorderStyleValues.Medium, BorderStyleValues.Thin, BorderStyleValues.Medium)
            openXMLCommon.CreateCell(strSheetName, "  ", colIndex, rowIndex, , , styleIndex) : colIndex += 1
        End If

        If ds.Tables(1).Rows.Count > 0 Then
            styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Medium, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Medium)
            openXMLCommon.CreateCell(strSheetName, "Delivery Date:" & " " & ds.Tables(1).Rows(0).Item("DeliveryDt"), colIndex, rowIndex, , , styleIndex)
            openXMLCommon.CreateBlankCell(strSheetName, colIndex + 1, rowIndex, colIndex + 3, rowIndex, , styleIndex)
            openXMLCommon.CreateMergedCells(strSheetName, colIndex, rowIndex, colIndex + 2, rowIndex) : colIndex += 3
        Else
            styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Medium, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Medium)
            openXMLCommon.CreateCell(strSheetName, "Delivery Date:" & " ", colIndex, rowIndex, , , styleIndex)
            openXMLCommon.CreateBlankCell(strSheetName, colIndex + 1, rowIndex, colIndex + 3, rowIndex, , styleIndex)
            openXMLCommon.CreateMergedCells(strSheetName, colIndex, rowIndex, colIndex + 2, rowIndex) : colIndex += 3
        End If

        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Thin, , BorderStyleValues.Thin, BorderStyleValues.Medium)
        openXMLCommon.CreateCell(strSheetName, "Ship Via", colIndex, rowIndex, , , styleIndex) : colIndex += 1
        'openXMLCommon.CreateMergedCells(strSheetName, colIndex, rowIndex, colIndex + 1, rowIndex)

        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, , , BorderStyleValues.Thin, BorderStyleValues.Medium)
        openXMLCommon.CreateCell(strSheetName, "Sea", colIndex, rowIndex, , , styleIndex) : colIndex += 1

        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, , BorderStyleValues.Medium, BorderStyleValues.Thin, BorderStyleValues.Medium)
        openXMLCommon.CreateCell(strSheetName, "Air", colIndex, rowIndex, , , styleIndex) : colIndex += 1

        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Medium, , BorderStyleValues.Thin, BorderStyleValues.Medium)
        openXMLCommon.CreateMergedCells(strSheetName, colIndex, rowIndex, colIndex + 1, rowIndex, , styleIndex)
        openXMLCommon.CreateCell(strSheetName, "Shipment Status:", colIndex, rowIndex, 20, , styleIndex) : colIndex += 2

        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, , , BorderStyleValues.Thin, BorderStyleValues.Medium)
        openXMLCommon.CreateCell(strSheetName, "Compelete", colIndex, rowIndex, , , styleIndex) : colIndex += 1
        openXMLCommon.CreateCell(strSheetName, "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
        openXMLCommon.CreateCell(strSheetName, "Short", colIndex, rowIndex, , , styleIndex) : colIndex += 1

        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, , BorderStyleValues.Medium, BorderStyleValues.Thin, BorderStyleValues.Medium)
        openXMLCommon.CreateCell(strSheetName, "Excess", colIndex, rowIndex, , , styleIndex) : colIndex += 1

        rowIndex += 1 : colIndex = 1
        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Medium, BorderStyleValues.Medium, BorderStyleValues.Medium, BorderStyleValues.Medium)
        openXMLCommon.CreateMergedCells(strSheetName, colIndex, rowIndex, colIndex + 13, rowIndex, , styleIndex)
        openXMLCommon.CreateCell(strSheetName, "Next Activity Require ……………………………………………….                       INSPECTION SUMMARY                                            Next Visit Date…………………………………………...", colIndex, rowIndex, , , styleIndex)
        'openXMLCommon.CreateBlankCell(strSheetName, colIndex + 1, rowIndex, colIndex + 13, rowIndex, , styleIndex)

        rowIndex += 1 : colIndex = 1
        ''openXMLCommon.CreateBlankCell(strSheetName, colIndex, rowIndex, colIndex + 13, rowIndex, , styleIndex)
        openXMLCommon.CreateMergedCells(strSheetName, colIndex, rowIndex, colIndex + 13, rowIndex, , styleIndex)

        rowIndex += 1 : colIndex = 1
        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(ExcelStyle.StyleIndex.BoldAllCenter, BorderStyleValues.Medium, BorderStyleValues.Medium, _
                                            BorderStyleValues.Medium, BorderStyleValues.Medium)
        styleIndex = openXMLCommon.GenerateFontStyleByStyleID(styleIndex, 12, "Arial", True, , , )

        openXMLCommon.CreateCell(strSheetName, "Activities, if applicable", colIndex, rowIndex, , , styleIndex)
        openXMLCommon.CreateBlankCell(strSheetName, colIndex + 1, rowIndex, colIndex + 13, rowIndex, , styleIndex)
        openXMLCommon.CreateMergedCells(strSheetName, colIndex, rowIndex, colIndex + 13, rowIndex)

        rowIndex += 1 : colIndex = 1 : styleIndex = ExcelStyle.StyleIndex.Bold
        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Medium, BorderStyleValues.Medium, _
                                            BorderStyleValues.Medium, BorderStyleValues.Medium)
        styleIndex = openXMLCommon.GenerateFontStyleByStyleID(styleIndex, 12, "Arial", True, , , )

        openXMLCommon.CreateCell(strSheetName, "Radioactivity test Required (Stainless Steel)--Yes/No                                                                                            Radioactivity - Detected/Not-dectected                                            ", colIndex, rowIndex, , , styleIndex)
        openXMLCommon.CreateBlankCell(strSheetName, colIndex + 1, rowIndex, colIndex + 13, rowIndex, , styleIndex)
        openXMLCommon.CreateMergedCells(strSheetName, colIndex, rowIndex, colIndex + 13, rowIndex)

        rowIndex += 1 : colIndex = 1
        openXMLCommon.CreateCell(strSheetName, "Wood Treatment Required--Yes/No   :                                                       Process followed- VPI treatment/ biflex / PS2 + Surface treatment/Fumigation  ", colIndex, rowIndex, , , styleIndex)
        openXMLCommon.CreateBlankCell(strSheetName, colIndex + 1, rowIndex, colIndex + 13, rowIndex, , styleIndex)
        openXMLCommon.CreateMergedCells(strSheetName, colIndex, rowIndex, colIndex + 13, rowIndex)

        rowIndex += 1 : colIndex = 1
        openXMLCommon.CreateCell(strSheetName, "Metal Detection Required (Textiles)---Yes/No                                                                                                                                                Result-Pass/Fail", colIndex, rowIndex, , , styleIndex)
        openXMLCommon.CreateBlankCell(strSheetName, colIndex + 1, rowIndex, colIndex + 13, rowIndex, , styleIndex)
        openXMLCommon.CreateMergedCells(strSheetName, colIndex, rowIndex, colIndex + 13, rowIndex)


        ' '' ---- Populate Item Details ---------------------------------------------------
        Format_BlankInspection_WS1_Detail(rowIndex)
        ' '' ---- Populate Comments -------------------------------------------------------
        Format_BlankInspection_WS1_Footer(rowIndex)
        ' '' ------------------------------------------------------------------------------

        '' ---- Populate Signatory ------------------------------------------------------
        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Medium, BorderStyleValues.Thin, _
                                    BorderStyleValues.Thin, BorderStyleValues.Medium)

        openXMLCommon.CreateCell(strSheetName, "QR's Name: " & Trim(ds.Tables(0).Rows(0).Item("Inspector")), 1, rowIndex, , , styleIndex)
        openXMLCommon.CreateMergedCells(strSheetName, 1, rowIndex, 2, rowIndex)

        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Thin, BorderStyleValues.Thin, _
                            BorderStyleValues.Thin, BorderStyleValues.Medium)
        openXMLCommon.CreateCell(strSheetName, "Merchant's Name: " & Trim(ds.Tables(1).Rows(0).Item("MR")), 3, rowIndex, , , styleIndex)
        openXMLCommon.CreateMergedCells(strSheetName, 3, rowIndex, 9, rowIndex)

        strfieldvalue = Trim(ds.Tables(0).Rows(0).Item("VendorContact"))
        If Trim(strfieldvalue) = "" Then strfieldvalue = Trim(ds.Tables(0).Rows(0).Item("Vendor"))
        openXMLCommon.CreateCell(strSheetName, "Vendor's Repersentative Name: " & strfieldvalue, 10, rowIndex, , , styleIndex)
        openXMLCommon.CreateBlankCell(strSheetName, 11, rowIndex, 14, rowIndex, , styleIndex)
        openXMLCommon.CreateMergedCells(strSheetName, 10, rowIndex, 14, rowIndex) : rowIndex += 1

        styleIndex = ExcelStyle.StyleIndex.Wrap
        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Medium, BorderStyleValues.Medium, _
                                            BorderStyleValues.Medium, BorderStyleValues.Medium)
        styleIndex = openXMLCommon.GenerateFontStyleByStyleID(styleIndex, 14, "Arial", False, , , )

        strfieldvalue = "Note:These results reflect our findings at the time and place of inspection. This report does not relieve sellers/manufacturers from their contractual liabilities or prejudice buyer’s right for compensation of any apparent and /or hidden defects not detected during our random inspection or occurring thereafter. This report does not evidence shipment."
        openXMLCommon.CreateCell(strSheetName, strfieldvalue, 1, rowIndex, , , styleIndex)
        openXMLCommon.CreateBlankCell(strSheetName, 2, rowIndex, 14, rowIndex, , styleIndex)
        openXMLCommon.CreateMergedCells(strSheetName, 1, rowIndex, 14, rowIndex)
        openXMLCommon.SetRowHeight("Report", rowIndex, 40)
        '' --------------------------------------------------------------------------------

        ''------------------ Calling Report Footer Function -------------------------------


    End Sub

    Private Function Format_BlankInspection_WS1_Detail(ByVal intStartRow As Integer) As Integer

        Dim i, j, intTotalRow, iSkuCol As Integer
        Dim strfieldvalue, strItemRef, strGItemRef As String
        Dim TotalorderQty, TotalAvailableQty, TotalInspectedQty, TotalAcceptQty, TotalRejectQty, TotalMajorDefects, TotalMinorDefects As Double
        'To set Default Value
        TotalorderQty = 0 : TotalAvailableQty = 0 : TotalInspectedQty = 0 : TotalAcceptQty = 0 : TotalRejectQty = 0
        TotalMajorDefects = 0 : TotalMinorDefects = 0
        '-------------------------------------------------------------------------------------------------------
        strfieldvalue = ""
        rowIndex += 1 : intTotalRow = 58 : styleIndex = ExcelStyle.StyleIndex.BoldAllCenter

        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Medium, BorderStyleValues.Thin, _
                                            BorderStyleValues.Medium, BorderStyleValues.Medium)
        styleIndex = openXMLCommon.GenerateFontStyleByStyleID(styleIndex, 12, "Arial", True, , , )

        openXMLCommon.CreateCell(strSheetName, "Style#", colIndex, rowIndex, , , styleIndex) : colIndex += 1

        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Thin, BorderStyleValues.Thin, _
                                            BorderStyleValues.Medium, BorderStyleValues.Medium)
        openXMLCommon.CreateCell(strSheetName, "Product Description", colIndex, rowIndex, , , styleIndex) : colIndex += 1
        openXMLCommon.SetRowHeight("Report", rowIndex, 30)
        openXMLCommon.CreateCell(strSheetName, "Ordered Qty", colIndex, rowIndex, , , styleIndex) : colIndex += 1
        openXMLCommon.CreateCell(strSheetName, "Available Qty", colIndex, rowIndex, 30, , styleIndex) : colIndex += 1
        openXMLCommon.CreateCell(strSheetName, "Inspected Qty", colIndex, rowIndex, , , styleIndex) : colIndex += 1
        openXMLCommon.CreateCell(strSheetName, "Allowed", colIndex, rowIndex, , , styleIndex)
        openXMLCommon.CreateMergedCells(strSheetName, colIndex, rowIndex, colIndex + 1, rowIndex) : colIndex += 2
        openXMLCommon.CreateCell(strSheetName, "Results", colIndex, rowIndex, , , styleIndex)
        openXMLCommon.CreateMergedCells(strSheetName, colIndex, rowIndex, colIndex + 1, rowIndex) : colIndex += 2

        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Thin, BorderStyleValues.Medium, _
                                            BorderStyleValues.Medium, BorderStyleValues.Medium)
        openXMLCommon.CreateCell(strSheetName, "Remarks/Corrective Action", colIndex, rowIndex, , , styleIndex)
        openXMLCommon.CreateBlankCell(strSheetName, colIndex + 1, rowIndex, colIndex + 4, rowIndex, , styleIndex)
        openXMLCommon.CreateMergedCells(strSheetName, colIndex, rowIndex, colIndex + 4, rowIndex)

        rowIndex += 1 : colIndex = 1
        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Medium, BorderStyleValues.Thin, _
                                            BorderStyleValues.Medium, BorderStyleValues.Medium)
        openXMLCommon.CreateBlankCell(strSheetName, colIndex, rowIndex, colIndex, rowIndex, , styleIndex) : colIndex += 1

        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Thin, BorderStyleValues.Thin, _
                                            BorderStyleValues.Medium, BorderStyleValues.Medium)
        openXMLCommon.CreateBlankCell(strSheetName, colIndex, rowIndex, colIndex + 3, rowIndex, , styleIndex)


        colIndex += 4 : styleIndex = openXMLCommon.GenerateFontStyleByStyleID(styleIndex, 10, "Arial", True, , , openXMLCommon.ColorName2RGB("Blue"))

        openXMLCommon.CreateCell(strSheetName, "Accept", colIndex, rowIndex, , , styleIndex) : colIndex += 1
        openXMLCommon.CreateCell(strSheetName, "Reject", colIndex, rowIndex, , , styleIndex) : colIndex += 1

        styleIndex = openXMLCommon.GenerateFontStyleByStyleID(styleIndex, 10, "Arial", True, , , )
        openXMLCommon.CreateCell(strSheetName, "Maj", colIndex, rowIndex, , , styleIndex) : colIndex += 1
        openXMLCommon.CreateCell(strSheetName, "Min", colIndex, rowIndex, , , styleIndex) : colIndex += 1

        i = 0 : strGItemRef = "" : iSkuCol = 3 : rowIndex += 1 : colIndex = 1

        If intTotalRow < ds1.Tables(0).Rows.Count + rowIndex Then intTotalRow = ds1.Tables(0).Rows.Count + rowIndex

        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Medium, BorderStyleValues.Thin, _
                           BorderStyleValues.Thin, BorderStyleValues.Thin)
        openXMLCommon.CreateBlankCell(strSheetName, 1, rowIndex, 1, intTotalRow + 16, , styleIndex)

        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Thin, BorderStyleValues.Thin, _
                           BorderStyleValues.Thin, BorderStyleValues.Thin)
        openXMLCommon.CreateBlankCell(strSheetName, 2, rowIndex, 13, intTotalRow + 16, , styleIndex)

        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Thin, BorderStyleValues.Medium, _
                           BorderStyleValues.Thin, BorderStyleValues.Thin)
        openXMLCommon.CreateBlankCell(strSheetName, 14, rowIndex, 14, intTotalRow + 16, , styleIndex)
        'If ds1.Tables(0).Rows.Count < 1 Then Return intTotalRow
        '=======================================================================

        While i < ds.Tables(1).Rows.Count
            styleIndex = openXMLCommon.GenerateFontStyleByStyleID(styleIndex, 10, "Arial", True, , , )

            strGItemRef = IIf(ds.Tables(1).Rows(i).Item("CustomerItemRef") = "", FrontObject.removeZeros(ds.Tables(1).Rows(i).Item("ItemNo"), 2), ds.Tables(1).Rows(i).Item("CustomerItemRef"))
            If iSkuCol < 15 Then
                styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Thin, BorderStyleValues.Thin, _
                           BorderStyleValues.Medium, BorderStyleValues.Thin)
                openXMLCommon.CreateCell(strSheetName, strGItemRef, iSkuCol, intTotalRow + 1, , , styleIndex) : iSkuCol += 1
            End If
            Do While i < ds.Tables(1).Rows.Count
                strItemRef = IIf(ds.Tables(1).Rows(i).Item("CustomerItemRef") = "", FrontObject.removeZeros(ds.Tables(1).Rows(i).Item("ItemNo"), 2), ds.Tables(1).Rows(i).Item("CustomerItemRef"))
                If strItemRef <> strGItemRef Then Exit Do

                strItemRef &= " (" & IIf(ds.Tables(1).Rows(i).Item("PONo") = "", FrontObject.removeZeros(ds.Tables(1).Rows(i).Item("IIPONo"), 2), ds.Tables(1).Rows(i).Item("PONo")) & ")"

                styleIndex = ExcelStyle.StyleIndex.Bold
                styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Medium, BorderStyleValues.Thin, _
                                           BorderStyleValues.Thin, BorderStyleValues.Thin)
                styleIndex = openXMLCommon.GenerateFontStyleByStyleID(styleIndex, 14, "Arial", True, , , )
                styleIndex = openXMLCommon.GenerateAlignmentStyleByStyleID(styleIndex, , , True)

                openXMLCommon.CreateCell(strSheetName, strItemRef, 1, rowIndex, , , styleIndex)

                styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Thin, BorderStyleValues.Thin, _
                           BorderStyleValues.Thin, BorderStyleValues.Thin)
                openXMLCommon.CreateCell(strSheetName, ds.Tables(1).Rows(i).Item("MainDescr"), 2, rowIndex, , , styleIndex)

                styleIndex = ExcelStyle.StyleIndex.Numeric0
                styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Thin, BorderStyleValues.Thin, _
                                           BorderStyleValues.Thin, BorderStyleValues.Thin)
                styleIndex = openXMLCommon.GenerateFontStyleByStyleID(styleIndex, 14, "Arial", True, , , )

                If ds.Tables(1).Rows(i).Item("OrderQty") <> 0 Then : openXMLCommon.CreateCell(strSheetName, ds.Tables(1).Rows(i).Item("OrderQty"), 3, rowIndex, , "N", styleIndex)
                Else : openXMLCommon.CreateCell(strSheetName, "", 3, rowIndex, , "N", styleIndex)
                End If
                If ds.Tables(1).Rows(i).Item("AvailableQty") <> 0 Then : openXMLCommon.CreateCell(strSheetName, ds.Tables(1).Rows(i).Item("AvailableQty"), 4, rowIndex, , "N", styleIndex)
                Else : openXMLCommon.CreateCell(strSheetName, "", 4, rowIndex, , "N", styleIndex)
                End If
                If ds.Tables(1).Rows(i).Item("InspectedQty") <> 0 Then : openXMLCommon.CreateCell(strSheetName, ds.Tables(1).Rows(i).Item("InspectedQty"), 5, rowIndex, , "N", styleIndex)
                Else : openXMLCommon.CreateCell(strSheetName, "", 5, rowIndex, , "N", styleIndex)
                End If
                If ds.Tables(1).Rows(i).Item("MajorDefect") <> 0 Then : openXMLCommon.CreateCell(strSheetName, ds.Tables(1).Rows(i).Item("MajorDefect"), 6, rowIndex, , "N", styleIndex)
                Else : openXMLCommon.CreateCell(strSheetName, "", 6, rowIndex, , "N", styleIndex)
                End If

                openXMLCommon.CreateCell(strSheetName, ds.Tables(1).Rows(i).Item("MajorDefect") + 1, 7, rowIndex, , "N", styleIndex)

                If ds.Tables(1).Rows(i).Item("MajorDefect") <> 0 Then : openXMLCommon.CreateCell(strSheetName, ds.Tables(1).Rows(i).Item("MajorDefect"), 8, rowIndex, , "N", styleIndex)
                Else : openXMLCommon.CreateCell(strSheetName, "", 8, rowIndex, , "N", styleIndex)
                End If

                If ds.Tables(1).Rows(i).Item("MinorDefect") <> 0 Then : openXMLCommon.CreateCell(strSheetName, ds.Tables(1).Rows(i).Item("MinorDefect"), 9, rowIndex, , "N", styleIndex)
                Else : openXMLCommon.CreateCell(strSheetName, "", 9, rowIndex, , "N", styleIndex)
                End If

                rowIndex += 1
                i += 1
            Loop
        End While

        For i = 21 To intTotalRow - 1
            openXMLCommon.CreateMergedCells(strSheetName, 10, i, 14, i)
        Next

        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Thin, BorderStyleValues.Medium, _
                                           BorderStyleValues.Medium, BorderStyleValues.Medium)
        openXMLCommon.CreateMergedCells(strSheetName, 10, 20, 14, 20, , styleIndex)

        'styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Thin, BorderStyleValues.Medium, _
        '                           BorderStyleValues.Medium, BorderStyleValues.Medium)
        openXMLCommon.CreateMergedCells(strSheetName, 10, intTotalRow, 14, intTotalRow, , styleIndex)

        '' ----- Put Totals ---------------------------------------------------

        styleIndex = ExcelStyle.StyleIndex.BoldWrapRightAlign
        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Medium, BorderStyleValues.Thin, _
                                           BorderStyleValues.Medium, BorderStyleValues.Medium)
        styleIndex = openXMLCommon.GenerateFontStyleByStyleID(styleIndex, 12, "Arial", True, , , )

        openXMLCommon.CreateCell(strSheetName, "", 1, intTotalRow, , , styleIndex, , , , )

        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Thin, BorderStyleValues.Thin, _
                                   BorderStyleValues.Medium, BorderStyleValues.Medium)
        openXMLCommon.CreateCell(strSheetName, "Total", 2, intTotalRow, , , styleIndex, , , , )

        styleIndex = ExcelStyle.StyleIndex.Numeric0
        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Thin, BorderStyleValues.Thin, _
                                            BorderStyleValues.Medium, BorderStyleValues.Medium)
        styleIndex = openXMLCommon.GenerateFontStyleByStyleID(styleIndex, 12, "Arial", True, , , )

        For i = 3 To 9
            openXMLCommon.CreateCell(strSheetName, "=SUM(" & FrontObject.GetNextSrNo(i, "C") & intStartRow + 2 & ":" & FrontObject.GetNextSrNo(i, "C") & (rowIndex) & ")", i, intTotalRow, , "N", styleIndex, , , , , True)
        Next

        If rowIndex < intTotalRow + 1 Then rowIndex = intTotalRow + 1
        'rowIndex = intTotalRow + 1
        styleIndex = ExcelStyle.StyleIndex.Bold
        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Medium, BorderStyleValues.Thin, _
                                    BorderStyleValues.Thin, BorderStyleValues.Thin)
        styleIndex = openXMLCommon.GenerateFontStyleByStyleID(styleIndex, 13, "Arial", True, , , )

        openXMLCommon.CreateCell(strSheetName, "SKU's ", 1, rowIndex, , , styleIndex)
        openXMLCommon.CreateMergedCells(strSheetName, 1, rowIndex, 2, rowIndex) : rowIndex += 1

        openXMLCommon.CreateCell(strSheetName, "Pcs in Inner ", 1, rowIndex, , , styleIndex)
        openXMLCommon.CreateMergedCells(strSheetName, 1, rowIndex, 2, rowIndex) : rowIndex += 1

        openXMLCommon.CreateCell(strSheetName, "Pcs in Master ", 1, rowIndex, , , styleIndex)
        openXMLCommon.CreateMergedCells(strSheetName, 1, rowIndex, 2, rowIndex) : rowIndex += 1

        openXMLCommon.CreateCell(strSheetName, "Total no. Of Carton's Packed ", 1, rowIndex, , , styleIndex)
        openXMLCommon.CreateMergedCells(strSheetName, 1, rowIndex, 2, rowIndex) : rowIndex += 1

        openXMLCommon.CreateCell(strSheetName, "Total no. Of Carton's Inspected ", 1, rowIndex, , , styleIndex)
        openXMLCommon.CreateMergedCells(strSheetName, 1, rowIndex, 2, rowIndex) : rowIndex += 1

        openXMLCommon.CreateCell(strSheetName, "Carton's Opened ", 1, rowIndex, , , styleIndex)
        openXMLCommon.CreateMergedCells(strSheetName, 1, rowIndex, 2, rowIndex) : rowIndex += 1

        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Medium, BorderStyleValues.Medium, _
                            BorderStyleValues.Medium, BorderStyleValues.Medium)
        openXMLCommon.CreateMergedCells(strSheetName, 1, rowIndex, 2, rowIndex, , styleIndex)
        openXMLCommon.CreateCell(strSheetName, "Measurement Audit ", 1, rowIndex, , , styleIndex)

        openXMLCommon.CreateCell(strSheetName, "Pass ", 3, rowIndex, , , styleIndex)
        openXMLCommon.CreateCell(strSheetName, "Fail ", 4, rowIndex, , , styleIndex)

        openXMLCommon.CreateMergedCells(strSheetName, 5, rowIndex, 8, rowIndex, , styleIndex)
        openXMLCommon.CreateMergedCells(strSheetName, 9, 65, 14, rowIndex, , styleIndex) : rowIndex += 1

        styleIndex = openXMLCommon.GenerateFontStyleByStyleID(styleIndex, 13, "Arial", True, , UnderlineValues.Single, )
        openXMLCommon.CreateCell(strSheetName, "Placement & Confirmity Audit ", 1, rowIndex, , , styleIndex)
        openXMLCommon.CreateMergedCells(strSheetName, 1, rowIndex, 2, rowIndex)

        styleIndex = ExcelStyle.StyleIndex.BoldAllCenter
        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Medium, BorderStyleValues.Medium, _
                                    BorderStyleValues.Medium, BorderStyleValues.Medium)
        styleIndex = openXMLCommon.GenerateFontStyleByStyleID(styleIndex, 13, "Arial", True, , , )
        styleIndex = openXMLCommon.GenerateAlignmentStyleByStyleID(styleIndex, , , True)

        openXMLCommon.CreateCell(strSheetName, "Accepted ", 3, rowIndex, , , styleIndex)
        openXMLCommon.CreateCell(strSheetName, "Not Accept ", 4, rowIndex, 30, , styleIndex)
        openXMLCommon.SetRowHeight("Report", rowIndex, 20)

        openXMLCommon.CreateCell(strSheetName, "Comments ", 5, rowIndex, , , styleIndex)
        openXMLCommon.CreateCell(strSheetName, "Shipping Mark ", 9, rowIndex, , , styleIndex)
        openXMLCommon.CreateMergedCells(strSheetName, 9, rowIndex, 10, rowIndex)

        openXMLCommon.CreateCell(strSheetName, "Correct ", 11, rowIndex, , , styleIndex)
        openXMLCommon.CreateMergedCells(strSheetName, 11, rowIndex, 12, rowIndex)

        openXMLCommon.CreateCell(strSheetName, "Incorrect ", 13, rowIndex, , , styleIndex)

        openXMLCommon.CreateMergedCells(strSheetName, 5, rowIndex, 8, rowIndex)
        openXMLCommon.CreateMergedCells(strSheetName, 13, rowIndex, 14, rowIndex) : rowIndex += 1

        styleIndex = ExcelStyle.StyleIndex.Bold
        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Medium, BorderStyleValues.Medium, _
                                    BorderStyleValues.Medium, BorderStyleValues.Thin)
        styleIndex = openXMLCommon.GenerateFontStyleByStyleID(styleIndex, 13, "Arial", True, , , )

        openXMLCommon.CreateMergedCells(strSheetName, 1, rowIndex, 2, rowIndex, , styleIndex)
        openXMLCommon.CreateCell(strSheetName, "Care Label ", 1, rowIndex, , , styleIndex)
        openXMLCommon.CreateBlankCell(strSheetName, 3, rowIndex, 4, rowIndex, , styleIndex)
        openXMLCommon.CreateMergedCells(strSheetName, 5, rowIndex, 8, rowIndex, , styleIndex)
        openXMLCommon.CreateMergedCells(strSheetName, 9, rowIndex, 10, rowIndex, , styleIndex)
        openXMLCommon.CreateCell(strSheetName, "Front/Back ", 9, rowIndex, , , styleIndex)
        openXMLCommon.CreateMergedCells(strSheetName, 11, rowIndex, 12, rowIndex, , styleIndex)
        openXMLCommon.CreateMergedCells(strSheetName, 13, rowIndex, 14, rowIndex, , styleIndex) : rowIndex += 1

        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Medium, BorderStyleValues.Medium, _
                                   BorderStyleValues.Thin, BorderStyleValues.Thin)

        openXMLCommon.CreateMergedCells(strSheetName, 1, rowIndex, 2, rowIndex, , styleIndex)
        openXMLCommon.CreateCell(strSheetName, "Barcode-Sticker/Hangtag/Barbell ", 1, rowIndex, , , styleIndex)
        openXMLCommon.CreateBlankCell(strSheetName, 3, rowIndex, 4, rowIndex, , styleIndex)
        openXMLCommon.CreateMergedCells(strSheetName, 5, rowIndex, 8, rowIndex)
        openXMLCommon.CreateMergedCells(strSheetName, 9, rowIndex, 10, rowIndex, , styleIndex)
        openXMLCommon.CreateCell(strSheetName, "Set ", 9, rowIndex, , , styleIndex)
        openXMLCommon.CreateMergedCells(strSheetName, 11, rowIndex, 12, rowIndex)
        openXMLCommon.CreateMergedCells(strSheetName, 13, rowIndex, 14, rowIndex) : rowIndex += 1

        openXMLCommon.CreateMergedCells(strSheetName, 1, rowIndex, 2, rowIndex, , styleIndex)
        openXMLCommon.CreateCell(strSheetName, "Hang Tag/Header Card/Belly Band/Price Ticket ", 1, rowIndex, , , styleIndex)
        openXMLCommon.CreateBlankCell(strSheetName, 3, rowIndex, 4, rowIndex, , styleIndex)
        openXMLCommon.CreateMergedCells(strSheetName, 5, rowIndex, 8, rowIndex)
        openXMLCommon.CreateMergedCells(strSheetName, 9, rowIndex, 10, rowIndex, , styleIndex)
        openXMLCommon.CreateCell(strSheetName, "Carton Measurement ", 9, rowIndex, , , styleIndex)
        openXMLCommon.CreateMergedCells(strSheetName, 11, rowIndex, 12, rowIndex)
        openXMLCommon.CreateMergedCells(strSheetName, 13, rowIndex, 14, rowIndex) : rowIndex += 1

        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Medium, BorderStyleValues.Medium, _
                           BorderStyleValues.Thin, BorderStyleValues.Thin)
        openXMLCommon.CreateMergedCells(strSheetName, 1, rowIndex, 2, rowIndex, , styleIndex)
        openXMLCommon.CreateCell(strSheetName, "Story Card ", 1, rowIndex, , , styleIndex)
        openXMLCommon.CreateBlankCell(strSheetName, 3, rowIndex, 4, rowIndex, , styleIndex)
        openXMLCommon.CreateMergedCells(strSheetName, 5, rowIndex, 8, rowIndex)

        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Medium, BorderStyleValues.Thin, _
                                   BorderStyleValues.Medium, BorderStyleValues.Medium)
        openXMLCommon.CreateMergedCells(strSheetName, 9, rowIndex, 10, rowIndex, , styleIndex)
        openXMLCommon.CreateCell(strSheetName, "Test Details ", 9, rowIndex, , , styleIndex)

        styleIndex = openXMLCommon.GenerateFontStyleByStyleID(styleIndex, 12, "Arial", True, , , )
        styleIndex = openXMLCommon.GenerateAlignmentStyleByStyleID(styleIndex, , , True)
        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Thin, BorderStyleValues.Thin, _
                           BorderStyleValues.Medium, BorderStyleValues.Medium)
        openXMLCommon.CreateCell(strSheetName, "Pass ", 11, rowIndex, , , styleIndex)
        openXMLCommon.CreateCell(strSheetName, "Fail ", 12, rowIndex, , , styleIndex)
        openXMLCommon.CreateCell(strSheetName, "Ref/Comments ", 13, rowIndex, 30, , styleIndex)
        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Thin, BorderStyleValues.Medium, _
                   BorderStyleValues.Medium, BorderStyleValues.Medium)
        openXMLCommon.CreateCell(strSheetName, "Dated ", 14, rowIndex, , , styleIndex) : rowIndex += 1

        styleIndex = ExcelStyle.StyleIndex.Bold
        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Medium, BorderStyleValues.Medium, _
                                    BorderStyleValues.Thin, BorderStyleValues.Thin)
        styleIndex = openXMLCommon.GenerateFontStyleByStyleID(styleIndex, 13, "Arial", True, , , )

        openXMLCommon.CreateMergedCells(strSheetName, 1, rowIndex, 2, rowIndex, , styleIndex)
        openXMLCommon.CreateCell(strSheetName, "Poly Bag Warning instruction ", 1, rowIndex, , , styleIndex)
        openXMLCommon.CreateBlankCell(strSheetName, 3, rowIndex, 4, rowIndex, , styleIndex)
        openXMLCommon.CreateMergedCells(strSheetName, 5, rowIndex, 8, rowIndex)
        openXMLCommon.CreateCell(strSheetName, "Drop Test ", 9, rowIndex, , , styleIndex)
        openXMLCommon.CreateMergedCells(strSheetName, 9, rowIndex, 10, rowIndex) : rowIndex += 1

        openXMLCommon.CreateMergedCells(strSheetName, 1, rowIndex, 2, rowIndex, , styleIndex)
        openXMLCommon.CreateCell(strSheetName, "Inner Pack ", 1, rowIndex, , , styleIndex)
        openXMLCommon.CreateBlankCell(strSheetName, 3, rowIndex, 4, rowIndex, , styleIndex)
        openXMLCommon.CreateMergedCells(strSheetName, 5, rowIndex, 8, rowIndex)
        openXMLCommon.CreateCell(strSheetName, "Lab Test ", 9, rowIndex, , , styleIndex)
        openXMLCommon.CreateMergedCells(strSheetName, 9, rowIndex, 10, rowIndex) : rowIndex += 1

        openXMLCommon.CreateMergedCells(strSheetName, 1, rowIndex, 2, rowIndex, , styleIndex)
        openXMLCommon.CreateCell(strSheetName, "Packaging ", 1, rowIndex, , , styleIndex)
        openXMLCommon.CreateBlankCell(strSheetName, 3, rowIndex, 4, rowIndex, , styleIndex)
        openXMLCommon.CreateMergedCells(strSheetName, 5, rowIndex, 8, rowIndex)
        openXMLCommon.CreateCell(strSheetName, "CF to Rubbing-Dry/Wet ", 9, rowIndex, , , styleIndex)
        openXMLCommon.CreateMergedCells(strSheetName, 9, rowIndex, 10, rowIndex) : rowIndex += 1

        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Medium, BorderStyleValues.Medium, _
                                   BorderStyleValues.Thin, BorderStyleValues.Medium)
        openXMLCommon.CreateMergedCells(strSheetName, 1, rowIndex, 2, rowIndex, , styleIndex)
        openXMLCommon.CreateCell(strSheetName, "Other Labels ", 1, rowIndex, , , styleIndex)
        openXMLCommon.CreateBlankCell(strSheetName, 3, rowIndex, 4, rowIndex, , styleIndex)
        openXMLCommon.CreateMergedCells(strSheetName, 5, rowIndex, 8, rowIndex, , styleIndex)

        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Medium, BorderStyleValues.Thin, _
                           BorderStyleValues.Thin, BorderStyleValues.Medium)
        openXMLCommon.CreateMergedCells(strSheetName, 9, rowIndex, 10, rowIndex, , styleIndex)
        openXMLCommon.CreateCell(strSheetName, "Other test ", 9, rowIndex, , , styleIndex)

        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Thin, BorderStyleValues.Thin, _
                   BorderStyleValues.Thin, BorderStyleValues.Medium)
        openXMLCommon.CreateBlankCell(strSheetName, 11, rowIndex, 13, rowIndex, , styleIndex)

        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Thin, BorderStyleValues.Medium, _
                   BorderStyleValues.Thin, BorderStyleValues.Medium)
        openXMLCommon.CreateBlankCell(strSheetName, 14, rowIndex, 14, rowIndex, , styleIndex) : rowIndex += 1

        styleIndex = ExcelStyle.StyleIndex.BoldAllCenter
        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Medium, BorderStyleValues.Medium, _
                                    BorderStyleValues.Medium, BorderStyleValues.Medium)
        styleIndex = openXMLCommon.GenerateFontStyleByStyleID(styleIndex, 13, "Arial", True, , , )
        styleIndex = openXMLCommon.GenerateAlignmentStyleByStyleID(styleIndex, , , True)

        'openXMLCommon.CreateCell(strSheetName, "Accepted ", 3, 66, , , styleIndex)
        'openXMLCommon.CreateCell(strSheetName, "Not Accept ", 4, 66, 30, , styleIndex)
        'openXMLCommon.SetRowHeight("Report", 66, 20)

        'openXMLCommon.CreateCell(strSheetName, "Comments ", 5, 66, , , styleIndex)
        'openXMLCommon.CreateCell(strSheetName, "Shipping Mark ", 9, 66, , , styleIndex)
        'openXMLCommon.CreateMergedCells(strSheetName, 9, 66, 10, 66)

        'openXMLCommon.CreateCell(strSheetName, "Correct ", 11, 66, , , styleIndex)
        'openXMLCommon.CreateMergedCells(strSheetName, 11, 66, 12, 66)

        'openXMLCommon.CreateCell(strSheetName, "Incorrect ", 13, 66, , , styleIndex)
        'openXMLCommon.CreateMergedCells(strSheetName, 13, 66, 14, 66)

        'For i = 65 To 74
        '    openXMLCommon.CreateMergedCells(strSheetName, 5, i, 8, i)
        'Next

        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Medium)
        openXMLCommon.CreateCell(strSheetName, "", 1, rowIndex, , , styleIndex)
        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, , BorderStyleValues.Medium)
        openXMLCommon.CreateCell(strSheetName, "", 14, rowIndex, , , styleIndex) : rowIndex += 1

        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Medium)
        openXMLCommon.CreateCell(strSheetName, " ", 1, rowIndex, , , styleIndex)
        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, , BorderStyleValues.Medium)
        openXMLCommon.CreateCell(strSheetName, " ", 14, rowIndex, , , styleIndex) : rowIndex += 1

        '' --------------------------------------------------------------------
        Return rowIndex
    End Function

    Private Sub Format_BlankInspection_WS1_Footer(ByVal intStartRow As Integer)
        Dim j, intTotalRow As Integer
        intTotalRow = rowIndex + 9 : styleIndex = ExcelStyle.StyleIndex.Default

        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Medium, BorderStyleValues.Thin, _
                                                    BorderStyleValues.Thin, BorderStyleValues.Thin)
        styleIndex = openXMLCommon.GenerateFontStyleByStyleID(styleIndex, 12, "Arial", True, , , )

        For j = intStartRow + 1 To intTotalRow
            openXMLCommon.CreateMergedCells(strSheetName, 1, j, 14, j, , styleIndex)
        Next
        ''openXMLCommon.CreateBlankCell(strSheetName, 1, rowIndex, 14, intTotalRow, , styleIndex)
        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Medium, BorderStyleValues.Thin, _
                                            BorderStyleValues.Medium, BorderStyleValues.Thin)
        openXMLCommon.CreateMergedCells(strSheetName, 1, rowIndex, 14, rowIndex, , styleIndex)
        openXMLCommon.CreateCell(strSheetName, "Remarks ", 1, rowIndex, , , styleIndex) : rowIndex += 1

        'If ds.Tables(2).Rows.Count < 1 Then Return intTotalRow
        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Medium, BorderStyleValues.Thin, _
                                            BorderStyleValues.Thin, BorderStyleValues.Thin)
        If intTotalRow < ds.Tables(2).Rows.Count - 1 Then intTotalRow = ds.Tables(2).Rows.Count
        For j = 0 To ds.Tables(2).Rows.Count - 1
            openXMLCommon.CreateCell(strSheetName, ds.Tables(2).Rows(j).Item("Comments"), 1, rowIndex, , , styleIndex)
            rowIndex += 1
        Next
        If rowIndex < intTotalRow + 1 Then rowIndex = intTotalRow + 1
    End Sub

    Private Sub Format_BlankInspection_WS2_Header()

        Dim PicName, strQry, strPoNo, strfieldvalue As String
        colIndex = 1 : rowIndex = 1 : styleIndex = ExcelStyle.StyleIndex.BoldAllCenter

        '-------------- Data Query ----------------------------------------------
        strQry = "Select logoimage as CompanyLogo from CompanyProfile"
        ds2 = CommonFxn.GetData(strQry)
        '-------------------------------------------------------------------------
        'PicName = ds2.Tables(0).Rows(0).Item("CompanyLogo")
        'Dim pic As String = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationPath) _
        '                    & "sysImages\HomeImages\" & PicName
        '------------------------Insert Logo------------------------------------
        'ws2.Activate()
        'ws2.Range("F2", "M2").Select()
        'If CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~51~24") < 1 Or CommonFxn.DateCheck.DateToString(ds.Tables(0).Rows(0).Item("VendorAcceptanceOn"), intDtFormat) = "" Then
        '    ExcelObj.ActiveSheet.PageSetup.LeftHeader = "DRAFT"
        'End If

        'ExcelObj.ActiveSheet.Pictures.Insert(pic).Select()
        'ExcelObj.Selection.ShapeRange.ScaleWidth(0.72, 0, 0)
        'ExcelObj.Selection.ShapeRange.ScaleHeight(0.19, 0, 0)
        '---------------------------------------------------------------- 

        openXMLCommon.CreateCell(strSheetName, "", 1, 1, , , styleIndex, , , True, True)
        openXMLCommon.CreateCell(strSheetName, strCompanyImage, 1, 1, 120, "I", styleIndex, , , True, True)
        openXMLCommon.CreateMergedCells(strSheetName, 1, 1, 2, 3)

        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Medium, , BorderStyleValues.Medium)
        openXMLCommon.CreateCell(strSheetName, "", 1, 1, , , styleIndex)

        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, , , BorderStyleValues.Medium)
        openXMLCommon.CreateBlankCell(strSheetName, 2, 1, 16, 1, , styleIndex)
        openXMLCommon.CreateMergedCells(strSheetName, 6, 1, 13, 1)

        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, , BorderStyleValues.Medium, BorderStyleValues.Medium)
        openXMLCommon.CreateCell(strSheetName, "", 17, 1, , , styleIndex)

        styleIndex = ExcelStyle.StyleIndex.BoldAllCenter
        styleIndex = openXMLCommon.GenerateFontStyleByStyleID(styleIndex, 16, "Arial", True, , , )

        openXMLCommon.CreateCell(strSheetName, "Inspection Report (" & " " & ds.Tables(0).Rows(0).Item("Activity") & " ) ", 6, 2, , , styleIndex)
        openXMLCommon.CreateBlankCell(strSheetName, 7, 2, 13, 2, , styleIndex)
        openXMLCommon.CreateMergedCells(strSheetName, 6, 2, 13, 2)

        openXMLCommon.CreateBlankCell(strSheetName, 14, 2, 16, 2, , styleIndex)

        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, , BorderStyleValues.Medium)
        openXMLCommon.CreateCell(strSheetName, "", 17, 2, , , styleIndex)

        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(ExcelStyle.StyleIndex.Default, BorderStyleValues.Medium, , , BorderStyleValues.Medium)
        openXMLCommon.CreateCell(strSheetName, "", 1, 3, , , styleIndex)

        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(ExcelStyle.StyleIndex.Default, , , , BorderStyleValues.Medium)

        openXMLCommon.CreateBlankCell(strSheetName, 2, 3, 16, 3, , styleIndex)

        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(ExcelStyle.StyleIndex.Default, , BorderStyleValues.Medium, , BorderStyleValues.Medium)
        openXMLCommon.CreateCell(strSheetName, "", 17, 3, , , styleIndex)

        styleIndex = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.Bold, 12, "Arial", True, , , )
        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Medium)

        openXMLCommon.CreateCell(strSheetName, "Client Name:" & " " & ds.Tables(0).Rows(0).Item("Customer"), 1, 4, , , styleIndex)
        openXMLCommon.CreateBlankCell(strSheetName, 2, 4, 6, 4, , styleIndex)
        openXMLCommon.CreateMergedCells(strSheetName, 1, 4, 6, 4)

        strPoNo = ""
        If ds1.Tables(0).Rows.Count > 0 Then
            For i = 0 To ds1.Tables(0).Rows.Count - 1
                strfieldvalue = ds1.Tables(0).Rows(i).Item("BuyerPONo")
                strPoNo &= strfieldvalue & ", "
            Next
        End If
        openXMLCommon.CreateCell(strSheetName, "P.O.No.:" & " " & strPoNo, 1, 5, , , styleIndex)
        openXMLCommon.CreateBlankCell(strSheetName, 2, 5, 6, 5, , styleIndex)
        openXMLCommon.CreateMergedCells(strSheetName, 1, 5, 6, 5)

        openXMLCommon.CreateCell(strSheetName, "AQL:" & " " & ds.Tables(0).Rows(0).Item("InspAbbrv"), 1, 6, , , styleIndex)
        openXMLCommon.CreateBlankCell(strSheetName, 2, 6, 5, 6, , styleIndex)
        openXMLCommon.CreateMergedCells(strSheetName, 1, 6, 5, 6)

        styleIndex = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.BoldAllCenter, 16, "Arial", True, , , )

        openXMLCommon.CreateCell(strSheetName, "Measurement Chart", 8, 4, , , styleIndex)
        openXMLCommon.CreateBlankCell(strSheetName, 9, 4, 11, 4, , styleIndex)
        openXMLCommon.CreateMergedCells(strSheetName, 8, 4, 11, 4)

        styleIndex = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.Bold, 12, "Arial", True, , , )
        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, , BorderStyleValues.Medium)
        openXMLCommon.CreateCell(strSheetName, "Inspection Report No.:" & " " & FrontObject.removeZeros(strParamInfo, 3), 13, 4, , , styleIndex)
        openXMLCommon.CreateBlankCell(strSheetName, 14, 4, 17, 4, , styleIndex)
        openXMLCommon.CreateMergedCells(strSheetName, 13, 4, 17, 4)

        openXMLCommon.CreateCell(strSheetName, "Date:" & " " & ds.Tables(0).Rows(0).Item("InspectionDt"), 13, 5, , , styleIndex)
        openXMLCommon.CreateBlankCell(strSheetName, 14, 5, 17, 5, , styleIndex)
        openXMLCommon.CreateMergedCells(strSheetName, 13, 5, 17, 5)

        openXMLCommon.CreateBlankCell(strSheetName, 17, 6, 17, 6, , styleIndex)

        '------------------ Calling Report Footer Function -----------------------------
        Format_BlankInspection_WS2_Footer()

    End Sub

    Private Function Format_BlankInspection_WS2_Detail() As String

        Dim i, intTotalRow As Integer
        Dim strSheet2RowCount As Integer
        Dim strfieldvalue As String

        intTotalRow = 55 : styleIndex = ExcelStyle.StyleIndex.BoldAllCenter
        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Medium, , _
                                            BorderStyleValues.Medium, BorderStyleValues.Medium)
        styleIndex = openXMLCommon.GenerateFontStyleByStyleID(styleIndex, 12, "Arial", True, , , )
        '=======================================================================
        colIndex = 1 : rowIndex = 7
        openXMLCommon.CreateBlankCell(strSheetName, 1, rowIndex, 1, rowIndex, , styleIndex)

        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, , , _
                                    BorderStyleValues.Medium, BorderStyleValues.Medium)
        openXMLCommon.CreateBlankCell(strSheetName, 2, rowIndex, 3, rowIndex, , styleIndex)

        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, , BorderStyleValues.Medium, _
                                    BorderStyleValues.Medium, BorderStyleValues.Medium)
        openXMLCommon.CreateCell(strSheetName, "Sizes", 4, rowIndex, , , styleIndex)

        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Thin, BorderStyleValues.Thin, _
                                    BorderStyleValues.Medium, BorderStyleValues.Medium)
        openXMLCommon.CreateBlankCell(strSheetName, 5, rowIndex, 16, rowIndex, , styleIndex)

        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Thin, BorderStyleValues.Medium, _
                            BorderStyleValues.Medium, BorderStyleValues.Medium)
        openXMLCommon.CreateBlankCell(strSheetName, 17, rowIndex, 17, rowIndex, , styleIndex)

        colIndex = 1 : rowIndex += 1
        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Medium, BorderStyleValues.Thin, _
                    BorderStyleValues.Medium, BorderStyleValues.Medium)
        openXMLCommon.CreateCell(strSheetName, "Measurement points", colIndex, rowIndex, , , styleIndex) : colIndex += 1

        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Thin, BorderStyleValues.Thin, _
                    BorderStyleValues.Medium, BorderStyleValues.Medium)
        openXMLCommon.CreateCell(strSheetName, "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
        openXMLCommon.CreateCell(strSheetName, "Tol.", colIndex, rowIndex, , , styleIndex) : colIndex += 1

        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Thin, BorderStyleValues.Medium, _
                    BorderStyleValues.Medium, BorderStyleValues.Medium)
        openXMLCommon.CreateCell(strSheetName, "Spec", colIndex, rowIndex, , , styleIndex) : colIndex += 1

        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Thin, BorderStyleValues.Thin, _
                    BorderStyleValues.Medium, BorderStyleValues.Medium)
        For i = 1 To 13
            If i = 13 Then styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Thin, BorderStyleValues.Medium, _
                    BorderStyleValues.Medium, BorderStyleValues.Medium)
            openXMLCommon.CreateCell(strSheetName, i, colIndex, rowIndex, , , styleIndex) : colIndex += 1
        Next
        '---------Setting Default Row No. To String Variable-----------
        rowIndex += 1 : colIndex = 1
        styleIndex = ExcelStyle.StyleIndex.Default
        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Medium, BorderStyleValues.Medium, _
                                            BorderStyleValues.Medium, BorderStyleValues.Medium)
        styleIndex = openXMLCommon.GenerateFontStyleByStyleID(styleIndex, 12, "Arial", True, , , )
        '--------------------------------------------------------------
        If intTotalRow < ds.Tables(1).Rows.Count + rowIndex Then intTotalRow = ds.Tables(1).Rows.Count + rowIndex

        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Medium, BorderStyleValues.Thin, _
                                    BorderStyleValues.Thin, BorderStyleValues.Thin)
        openXMLCommon.CreateBlankCell(strSheetName, 1, 9, 1, intTotalRow, , styleIndex)

        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Thin, BorderStyleValues.Thin, _
                            BorderStyleValues.Thin, BorderStyleValues.Thin)
        openXMLCommon.CreateBlankCell(strSheetName, 2, 9, 3, intTotalRow, , styleIndex)

        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Thin, BorderStyleValues.Medium, _
                    BorderStyleValues.Thin, BorderStyleValues.Thin)
        openXMLCommon.CreateBlankCell(strSheetName, 4, 9, 4, intTotalRow, , styleIndex)

        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Thin, BorderStyleValues.Thin, _
                    BorderStyleValues.Thin, BorderStyleValues.Thin)
        openXMLCommon.CreateBlankCell(strSheetName, 5, 9, 16, intTotalRow, , styleIndex)

        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Thin, BorderStyleValues.Medium, _
                            BorderStyleValues.Thin, BorderStyleValues.Thin)
        openXMLCommon.CreateBlankCell(strSheetName, 17, 9, 17, intTotalRow, , styleIndex)

        If ds.Tables(1).Rows.Count <> 0 Then
            styleIndex = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.DefaultRightAlign, 14, "Arial", True)
            styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Medium, BorderStyleValues.Thin, _
                            BorderStyleValues.Thin, BorderStyleValues.Thin)
            For i = 0 To ds.Tables(1).Rows.Count - 1
                strfieldvalue = IIf(ds.Tables(1).Rows(i).Item("CustomerItemRef") = "", _
                                        FrontObject.removeZeros(ds.Tables(1).Rows(i).Item("ItemNo"), 2), _
                                        ds.Tables(1).Rows(i).Item("CustomerItemRef"))
                openXMLCommon.CreateCell(strSheetName, strfieldvalue, 1, rowIndex, , , styleIndex)
                rowIndex += 1
            Next
        End If
        If rowIndex < intTotalRow + 1 Then rowIndex = intTotalRow + 1
    End Function

    Private Sub Format_BlankInspection_WS2_Footer()

        Dim j, intTotalRow As Integer

        '- Calling Report Details Function & Getting Footer Start Cell No For Worksheet-2 --------
        Format_BlankInspection_WS2_Detail()
        '------------------------------------------------------------------------------

        styleIndex = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.Default, 14, "Arial", True, , UnderlineValues.Single)
        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Medium, , _
                            BorderStyleValues.Medium, BorderStyleValues.Medium)

        openXMLCommon.CreateCell(strSheetName, "Comments:", 1, rowIndex, , , styleIndex)

        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, , BorderStyleValues.Thin, _
                    BorderStyleValues.Medium, BorderStyleValues.Medium)
        openXMLCommon.CreateBlankCell(strSheetName, 2, rowIndex, 2, rowIndex, , styleIndex)

        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Thin, BorderStyleValues.Thin, _
            BorderStyleValues.Medium, BorderStyleValues.Medium)
        openXMLCommon.CreateBlankCell(strSheetName, 3, rowIndex, 3, rowIndex, , styleIndex)

        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Thin, BorderStyleValues.Medium, _
            BorderStyleValues.Medium, BorderStyleValues.Medium)
        openXMLCommon.CreateBlankCell(strSheetName, 4, rowIndex, 4, rowIndex, , styleIndex)

        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Thin, BorderStyleValues.Thin, _
            BorderStyleValues.Medium, BorderStyleValues.Medium)
        openXMLCommon.CreateBlankCell(strSheetName, 5, rowIndex, 16, rowIndex, , styleIndex)

        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Thin, BorderStyleValues.Medium, _
                    BorderStyleValues.Medium, BorderStyleValues.Medium)
        openXMLCommon.CreateBlankCell(strSheetName, 17, rowIndex, 17, rowIndex, , styleIndex)

        intTotalRow = rowIndex + 24 : rowIndex += 1
        If intTotalRow < ds.Tables(2).Rows.Count + rowIndex Then intTotalRow = ds.Tables(2).Rows.Count + rowIndex

        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Medium, BorderStyleValues.Medium, _
            BorderStyleValues.Thin, BorderStyleValues.Thin)

        openXMLCommon.CreateBlankCell(strSheetName, 1, rowIndex, 17, intTotalRow, , styleIndex)
        For j = rowIndex To intTotalRow
            openXMLCommon.CreateMergedCells(strSheetName, 1, j, 17, j)
        Next
        rowIndex += 2
        styleIndex = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.BoldAllCenter, 10, "Arial", True, , , )
        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Medium, BorderStyleValues.Medium, _
            BorderStyleValues.Thin, BorderStyleValues.Thin)

        If ds.Tables(2).Rows.Count <> 0 Then
            If ds.Tables(2).Rows.Count > 0 Then
                For j = 0 To ds.Tables(2).Rows.Count - 1
                    openXMLCommon.CreateCell(strSheetName, ds.Tables(2).Rows(j).Item("Comments"), 1, rowIndex, , , styleIndex)
                    rowIndex += 1
                Next
            End If
        End If
        If rowIndex < intTotalRow + 1 Then rowIndex = intTotalRow + 1
        styleIndex = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.Bold, 12, "Arial", True)
        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Medium, , BorderStyleValues.Thin, BorderStyleValues.Medium)

        If ds.Tables(1).Rows.Count <> 0 Then
            openXMLCommon.CreateMergedCells(strSheetName, 1, rowIndex, 5, rowIndex, , styleIndex)
            openXMLCommon.CreateCell(strSheetName, "QR's Name:" & " " & ds.Tables(0).Rows(0).Item("Inspector"), 1, rowIndex, , , styleIndex)

        Else
            openXMLCommon.CreateMergedCells(strSheetName, 1, rowIndex, 5, rowIndex, , styleIndex)
            openXMLCommon.CreateCell(strSheetName, "QR's Name:" & " ", 1, rowIndex, , , styleIndex)
        End If


        If ds.Tables(0).Rows.Count <> 0 Then
            styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, , , BorderStyleValues.Thin, BorderStyleValues.Medium)
            openXMLCommon.CreateMergedCells(strSheetName, 6, rowIndex, 11, rowIndex, , styleIndex)
            openXMLCommon.CreateCell(strSheetName, "Merchant's Name:" & " " & ds.Tables(1).Rows(0).Item("MR"), 6, rowIndex, , , styleIndex)

            styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, , BorderStyleValues.Medium, BorderStyleValues.Thin, BorderStyleValues.Medium)
            openXMLCommon.CreateMergedCells(strSheetName, 12, rowIndex, 17, rowIndex, , styleIndex)
            openXMLCommon.CreateCell(strSheetName, "Vendor's Repersentative Name:" & " " & ds.Tables(0).Rows(0).Item("Vendor"), 12, rowIndex, , , styleIndex)

        Else
            styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, , , BorderStyleValues.Thin, BorderStyleValues.Medium)
            openXMLCommon.CreateMergedCells(strSheetName, 6, rowIndex, 11, rowIndex, , styleIndex)
            openXMLCommon.CreateCell(strSheetName, "Merchant's Name:" & " ", 6, rowIndex, , , styleIndex)

            styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, , BorderStyleValues.Medium, BorderStyleValues.Thin, BorderStyleValues.Medium)
            openXMLCommon.CreateMergedCells(strSheetName, 12, rowIndex, 17, rowIndex, , styleIndex)
            openXMLCommon.CreateCell(strSheetName, "Vendor's Repersentative Name:" & " ", 12, rowIndex, , , styleIndex)
        End If
    End Sub

    Private Sub LoadDetail_BlankInspection()
        ' =================== Load Data ===========================================================================
        Dim i As Integer
        Dim strBpoString As String

        strBpoString = ""
        i = 0

        strQuery = " SELECT DISTINCT ISNULL(PO.BuyerPONo,'') + (CASE ISNULL(PO.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(PO.RevisionNumber,'') END) As BuyerPONo " & _
            " From QRPOItemDtl QRP " & _
            " Inner Join POItemDtl Dtl on Dtl.pRowID = QRP.POItemDtlRowID   " & _
            " Inner Join POItemHdr Hdr on Hdr.pRowID = Dtl.PoitemhdrID   " & _
            " Inner Join POHdr PO on PO.pRowID = Hdr.POID    " & _
            " Where QRP.QRHdrID = '" & Trim(strParamInfo) & "' "

        ds1 = CommonFxn.GetData(strQuery)

        ' -- Load QR Header ------------------------------------------
        strQuery = " Select QRHdr.pRowID, QRHdr.InspectionDt, '" & CommonFxn.SystemValues.Item("CompanyName") & "' as CompanyName, " & _
            " ISNULL(QRHdr.CustomerID,'') As CustomerID, ISNULL(Cust.DisplayName,'') as Customer,  " & _
            " ISNULL(QRHdr.VendorID,'') As VendorID, ISNULL(Ven.DisplayName,'') as Vendor,  " & _
            " InspLvl.InspAbbrv, QllvlMJ.QualityLevel as QualityLevelMJ, QllvlMI.QualityLevel as QualityLevelMI, " & _
            " ISNULL(QRHdr.InspectorID, '') as InspectorID, ISNULL(sdQR.UserName,'') as Inspector, " & _
            " ISNULL(gActivity.MainDescr,'') As Activity, " & _
            " ISNULL(QRHdr.Status, '') as Status, ISNULL(sysStatus.MainDescr,'') As StatusDescr,  ISNULL(QRHdr.VendorContact,'') As VendorContact, ISNULL(QRHdr.VendorAcceptanceOn,'') As  VendorAcceptanceOn" & _
            " From QRFeedbackhdr QRHdr " & _
            " Inner Join AssoHeader Cust On Cust.pRowID = QRHdr.CustomerID " & _
            " Inner Join AssoHeader Ven On Ven.pRowID = QRHdr.VendorID " & _
            " Inner Join InsplvlHdr InspLvl On InspLvl.pRowID = QRHdr.InspectionLevel " & _
            " Inner Join QualityLevel QllvlMJ On QllvlMJ.pRowID = QRHdr.QLMajor " & _
            " Inner Join QualityLevel QllvlMI On QllvlMI.pRowID = QRHdr.QLMinor " & _
            " Left join SubTeamDetail sdQR ON sdQR.pRowID = QRHdr.InspectorID " & _
            " Left Join GenMst gActivity On gActivity.pGenRowID = QRHdr.ActivityId " & _
            " Left Join sysdata22 sysStatus On sysStatus.GenID = '36' And CONVERT(INT, sysStatus.MainID) = CONVERT(INT, QRHdr.Status) " & _
            " Where QRHdr.pRowID = '" & Trim(strParamInfo) & "' "
        '' ----------------------------------------------------------------

        ' '' Load Invoice Item Details
        strQuery &= "       " & Chr(253) & "            " & _
           " Select ISNULL(genShipVia.MainDescr,'') As ShipVia, ISNULL(DtlItm.ItemNo,'') As ItemNo, Hdr.DeliveryDt, " & _
           " /* MainDescr = (Case When LTrim(RTrim(ISNULL(DtlItm.ItemDescr,''))) <> '' Then LTrim(RTrim(ISNULL(DtlItm.ItemDescr,''))) " & _
           "                   Else LTrim(RTrim(ISNULL(gdProductCategory.MainDescr,''))) End) */  " & _
           " ISNULL(Hdr.CustomerItemDescr,'') As MainDescr, " & _
           " Dtl.OrderQty,   " & _
           " ISNULL((Select SUM(Case  " & _
           "                   When QRH.Status in ('00','10') Then QRPO.OrderQty   " & _
           "                   When QRH.Status in ('40','45','50') Then QRP.AcceptedQty  " & _
           "                   Else QRP.AvailableQty   " & _
           "               End) As EarlierInspected   " & _
           "       From QRPOItemDtl QRP   " & _
           "       Inner Join QRFeedbackhdr QRH on QRH.pRowID = QRP.QRHdrID And QRH.ActivityID = QRHdr.ActivityID  " & _
           "                  And QRH.Status in ('00','10','30','40','45','50')  " & _
           "       Inner Join POItemDtl QRPO on QRPO.pRowID = QRP.POItemDtlRowID " & _
           "       Where QRP.POItemDtlRowID = QRItem.POItemDtlRowID  " & _
           "           And QRP.QRHdrID <> QRItem.QRHdrID),0) as InspectedTillDate, QRItem.AvailableQty, " & _
           " QRItem.InspectedQty, QRItem.CriticalDefect, QRItem.MajorDefect, QRItem.MinorDefect, " & _
           " QRItem.pRowID, QRItem.POItemDtlRowID, QRItem.QRHdrId, QRItem.AllowedInspectionQty, " & _
           " QRItem.AcceptedQty, QRItem.FurtherInspectionReqd, QRItem.CartonsPacked, QRItem.AllowedCartonInspection,  " & _
           " QRItem.CartonsInspected,   " & _
           " ISNULL(PO.BuyerPONo,'') + (CASE ISNULL(PO.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(PO.RevisionNumber,'') END) As PONO,   " & _
           " ISNULL(PO.IIPONo,'') As IIPONo, ISNULL(PO.DeptID,'') As DeptID, " & _
           " ISNULL(genDept.MainDescr, genDept.SubDescr) As Buyer_Dept, " & _
           " ISNULL(Hdr.ShipModeID, '') As ShipModeID, ISNULL(genMode.MainDescr, genMode.SubDescr) As Ship_Mode, " & _
           " ISNULL(Hdr.CustomerItemRef,'') As CustomerItemRef, ISNULL(Hdr.VendorItemRef,'') As VendorItemRef,  " & _
           " CustomerItemNo = (Case When ISNULL(Hdr.CustomerItemRef,'') <> '' Then ISNULL(Hdr.CustomerItemRef,'') Else ISNULL(DtlItm.ItemNo,'') End), " & _
           " ISNULL(GenMst.MainDescr,'') As ColorDescr, ISNULL(Dtl.ColorID,''), ISNULL(genClr.MainDescr,'') As ColorDescrDtl, " & _
           " ISNULL(gdProduct.MainDescr,'') As Product, QRItem.CartonsPacked , QRItem.CartonsInspected,ISNULL(umMR.UserName,'') as MR, " & _
           " ISNULL(gdProductCategory.MainDescr,'') As ProdCatg, Dtl.PoitemhdrID  " & _
           " From QRPOItemDtl QRItem " & _
           " Inner Join QRFeedbackhdr QRHdr on QRHdr.pRowID = QRItem.QRHdrID " & _
           " Inner Join POItemDtl Dtl on Dtl.pRowID = QRItem.POItemDtlRowID " & _
           " Inner Join POItemHdr Hdr on Hdr.pRowID = Dtl.PoitemhdrID " & _
           " Inner Join POHdr PO on PO.pRowID = Hdr.POID  " & _
           " Left Join SubTeamHeader umMR on umMR.pRowID = PO.MRTeam " & _
           " Left Join ItemMst DtlItm On DtlItm.pRowID = Dtl.ItemID " & _
           " Left join gdProduct gdProduct On gdProduct.pGenRowID = DtlItm.ProdID " & _
           " Left join gdProductCategory On gdProductCategory.pGenRowID = DtlItm.CatgID " & _
           " Left join GenMst On GenMst.pGenRowID = Hdr.ColorID And GenMst.GenID = '010' " & _
           " Left join GenMst genDept On genDept.pGenRowID = Po.DeptID And genDept.GenID = '315' " & _
           " Left join GenMst genMode On genMode.pGenRowID = Hdr.shipmodeid And genMode.GenID = '175' " & _
           " Left join GenMst genClr On genClr.pGenRowID = Dtl.ColorID And genClr.GenID = '010' " & _
           " Left Join Genmst genShipVia on genShipVia.pGenRowID=hdr.ShipModeID and genShipVia.genid='175' " & _
           " Where QRItem.QRHdrID = '" & Trim(strParamInfo) & "' " & _
           " Order by ISNULL(Hdr.CustomerItemRef,''), ISNULL(DtlItm.ItemNo,''), ISNULL(PO.BuyerPONo,''), ISNULL(PO.IIPONo,''), QRItem.pRowID"
        ' ----------------------------------------------------------------
        ' -- Load Comments--------------------------------------------------
        strQuery &= "               " & Chr(253) & "                " & _
                       " Select pRowID, QRHdrID, Comments From QRFeedbackComments " & _
                       " Where QRHdrID = '" & Trim(strParamInfo) & "' Order by pRowID "
        ' ------------------------------------------------------------------
        ds = CommonFxn.GetData(strQuery)
    End Sub
#End Region

End Class
