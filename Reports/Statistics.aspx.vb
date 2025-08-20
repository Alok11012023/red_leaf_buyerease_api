Namespace BuyerEaseBH

    Partial Class Statistics
        Inherits System.Web.UI.Page

#Region " Initialization "
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass
        Public ds As DataSet
        Public dtStatTree, dtTnA, dtData As DataTable

        Public strRepId, strStatisticsID, strCommunityID, strOptionID, strSetTextValue, strSearchID, strSearchText As String
        Public strSelectionCriteria, arrCriteriaValue(), strMoreCriteria, strMoreCriteriaDs, arrMoreCriteria(), arrMoreCriteriaDs() As String
        Public strStatsticsDescr, strColumnCaption, arrCriteriaPosition(19), strDownloadFile As String
        Public intLevelID, intMaxDepth, intDtFormat, intCellData As Int16
        Public intReportMode As Integer
        Public fw As System.IO.StreamWriter


#Region " Web Form Designer Generated Code "

        'This call is required by the Web Form Designer.
        <System.Diagnostics.DebuggerStepThrough()> Private Sub InitializeComponent()

        End Sub

        Private Sub Page_Init(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Init
            'CODEGEN: This method call is required by the Web Form Designer
            'Do not modify it using the code editor.
            InitializeComponent()
        End Sub

#End Region

        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
            Dim strRedirectPath, strAttachment, strMailRowID As String

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strCommunityID = Trim(Request("CommunityID"))
            strStatisticsID = Trim(Request("StatisticsID"))
            strSelectionCriteria = Trim(Request("setDefValue"))
            intCellData = Val(Request("CellData"))

            strMoreCriteria = Trim(Request("MoreCriteria"))
            strMoreCriteriaDs = Trim(Request("MoreCriteriaDs"))
            intLevelID = Val(Request("LevelID"))

            strSetTextValue = Trim(Request("SetText"))
            strSearchID = Trim(Request("SearchID"))               ' Default text in HTC
            strSearchText = Trim(Request("SearchText"))               ' Default text in HTC

            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)

            arrCriteriaValue = strSelectionCriteria.Split("|")
            If arrCriteriaValue.Length < 200 Then ReDim Preserve arrCriteriaValue(199)

            arrMoreCriteria = strMoreCriteria.Split("|")
            If arrMoreCriteria.Length <= intLevelID Then ReDim Preserve arrMoreCriteria(intLevelID + 2)

            arrMoreCriteriaDs = strMoreCriteriaDs.Split("|")
            If arrMoreCriteriaDs.Length <= intLevelID Then ReDim Preserve arrMoreCriteriaDs(intLevelID + 2)

            ' If Trim(CommonFxn.User.CommunityID) <> "" Then strCommunityID = CommonFxn.User.CommunityID
            intReportMode = Val(Request("ReportMode"))      ' 0 - Display on Screen; 1 - Print; 6 - Donload CSV; 7 - Download HTML; 8 - Email

            Select Case strStatisticsID
                Case "PO"
                    intMaxDepth = 14
                    strStatsticsDescr = CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21-01") & " Statistics"
                    strRepId = "017"
                Case "SC"               '   "SC"
                    intMaxDepth = 11
                    strStatsticsDescr = "Style Statistics"
                Case "CS"               '   "CS"
                    intMaxDepth = 2
                    strStatsticsDescr = "Customer Statistics"
                    strRepId = "ASSO01"
                Case "VN"               '   "CS"
                    intMaxDepth = 2
                    strStatsticsDescr = "Vendor Statistics"
                    strRepId = "ASSO02"
                Case "LA"               '   "CS"
                    intMaxDepth = 2
                    strStatsticsDescr = "Liasion Agencies Statistics"
                    strRepId = "ASSO21"
                Case "YP"               '   "YP"
                    intMaxDepth = 2
                    strStatsticsDescr = "Yellow Pages Statistics"
                    strRepId = "ASSO81"
                Case "AB"               '   "AB"
                    intMaxDepth = 2
                    strStatsticsDescr = "Address Book Statistics"
                    strRepId = "ASSO82"
                Case "CO"               '   "CO"
                    intMaxDepth = 2
                    strStatsticsDescr = "Company Statistics"
                    strRepId = "ASSO91"
            End Select

            ' ----- Work on Report Mode - Download Files or Send Mail ----------------
            If intReportMode > 5 Then       ' 0 - Display on Screen; 1 - Print; 6 - Donload CSV; 7 - Download HTML; 8 - Email; 9 - Download Doc
                ' Make File
                strAttachment = MakeFile()

                If intReportMode = 8 Then       ' Email
                    strAttachment = IIf(strAttachment <> "", "temp\" & strAttachment, "")
                    ' --Insert EmailLog--------------------------------------------------
                    Dim MailObj As New SendingMails(CommonFxn)
                    strMailRowID = MailObj.DraftMail(strStatsticsDescr, strStatsticsDescr, strAttachment)
                    strRedirectPath = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Email/SendEmail.aspx?OptionId=" & strOptionID & "&pRowID=" & strMailRowID & "&Mode=1&Param="
                    '-----------------------------------------------------
                Else    ' Download html ,csv, doc
                    strRedirectPath = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Temp/" & strAttachment
                End If
                Response.Redirect(strRedirectPath)
            End If
            ' ------------------------------------------------------------------------
            Me.Title = strStatsticsDescr

        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
        'Private Sub btnDownLoad_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnDownLoad.ServerClick
        '    Dim strQry, strPath, strFile As String

        '    strQry = GetStyleStatisticsQuery(intLevelID, True)
        '    ds = CommonFxn.GetData(strQry)

        '    strPath = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationPath) & "Temp\"
        '    strFile = FrontObject.MakeHashFile(ds.Tables(0), strStatsticsDescr, strPath, , ".xls", True)

        '    strPath = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Temp/"
        '    strDownloadFile = strPath & strFile
        '    Response.Redirect(strPath & strFile)
        'End Sub
#End Region

#Region " Make File "
        Private Function MakeFile() As String
            Dim strPath, strFile As String
            strPath = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationPath) & "Temp\"
            strFile = strStatsticsDescr & "_" & Format(Now, "yyyyMMddhhmmss")
            If intReportMode = 6 Or intReportMode = 7 Then
                strFile &= IIf(intReportMode = 7, ".doc", ".xls")
                '' If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~01~11")) > 0 Then strFile &= "x"
            Else : strFile &= ".html"
            End If

            '  Open a File Stream
            fw = System.IO.File.CreateText(strPath & strFile)

            If intReportMode = 7 Or intReportMode = 8 Then
                PutValue(intReportMode, "<html><title>" & strStatsticsDescr & "</title><HEAD>")
                WriteStyles()
                PutValue(intReportMode, "</head><body style='margin-left:0;margin-right:0;margin-top:0;margin-bottom:0'>")
            End If

            FormatReport(intReportMode)

            If intReportMode = 7 Or intReportMode = 8 Then PutValue(intReportMode, "</body></html>")

            fw.Close()
            Return strFile
        End Function
        Private Sub WriteStyles()

            fw.WriteLine("<style>")

            fw.WriteLine("BODY {")
            fw.WriteLine("BACKGROUND-COLOR: white;")
            fw.WriteLine("FONT-FAMILY: Verdana, Helvetica, sans-serif;")
            fw.WriteLine("FONT-SIZE: 11px;")
            fw.WriteLine("FONT-WEIGHT: normal;")
            fw.WriteLine("LETTER-SPACING: normal;")
            fw.WriteLine("TEXT-TRANSFORM: none;")
            fw.WriteLine("WORD-SPACING) : normal;")
            fw.WriteLine("}")

            fw.WriteLine("TD {")
            fw.WriteLine("font-size: x-small; ")
            fw.WriteLine("font-family: Verdana, Arial; ")
            fw.WriteLine("text-decoration: none; ")
            fw.WriteLine("}")

            fw.WriteLine(" .GroupHead {")
            fw.WriteLine("background-color:#26966c;")
            fw.WriteLine("color:white;")
            fw.WriteLine("font-family: Verdana, Arial, Helvetica, sans-serif;")
            fw.WriteLine("font-size: 11px;")
            fw.WriteLine("font-weight: bold;")
            fw.WriteLine("}")

            fw.WriteLine(".questions {")
            fw.WriteLine("color:#333333;")
            fw.WriteLine("text-decoration:none;")
            fw.WriteLine("font-size:11px;")
            fw.WriteLine("}")

            fw.WriteLine(" .silver {")
            fw.WriteLine("background-color:#e2e2e2;")
            fw.WriteLine("}")

            fw.WriteLine(" .Bold {")
            fw.WriteLine("font-weight:bold;")
            fw.WriteLine("}")
            '    XXSmall
            fw.WriteLine(".XXSmall {")
            fw.WriteLine("font-size:xx-small;")
            fw.WriteLine("}")

            fw.WriteLine(".BorderLeftWhite {")
            fw.WriteLine("border-left: white 1px solid;")
            fw.WriteLine("}")

            fw.WriteLine(".BorderLeft {")
            fw.WriteLine("border-left: #e2e2e2 1px solid;")
            fw.WriteLine("}")

            fw.WriteLine(".BorderRightWhite {")
            fw.WriteLine("border-right: white 1px solid;")
            fw.WriteLine("}")

            fw.WriteLine(".BorderRight {")
            fw.WriteLine("border-right: #e2e2e2 1px solid;")
            fw.WriteLine("}")

            fw.WriteLine(".BorderTop {")
            fw.WriteLine("border-Top: #e2e2e2 1px solid;")
            fw.WriteLine("}")

            fw.WriteLine(".BorderBottom {")
            fw.WriteLine("border-Bottom: #e2e2e2 1px solid;")
            fw.WriteLine("}")

            fw.WriteLine("</style>")

        End Sub
#End Region

#Region "Format Report"
        Dim intRecordPointer As Integer
        Public Sub FormatReport(Optional ByVal intReportMode As Integer = 0)
            Dim strSelValue, strHedVal As String

            strSelValue = ""
            strHedVal = ""
            If Trim(Replace(strSetTextValue, "|", "")) <> "" Then
                strSelValue &= "Selection Criteria: " & Replace(Replace(Replace(Replace(Trim(strSetTextValue), "|", ","), ",,", ","), ",,", ","), ",,", ",")
            End If
            Select Case strStatisticsID

                Case "SC"
                    strHedVal = "Style Count"
                Case "PO"
                    strHedVal = IIf(intCellData = 1, "Order Value", IIf(intCellData = 2, "Order Quantities", "Order Value"))
                Case "CS"
                    strHedVal = "Customer Count"
                Case "VN"
                    strHedVal = "Vendor Count"
                Case "LA"
                    strHedVal = "Liasion Agency Count"
                Case "YP"               '   "YP"
                    strHedVal = "Vendor Count"
                Case "AB"               '   "AB"
                    strHedVal = "Address Book Count"
                Case "CO"
                    strHedVal = "Company Count"
            End Select

            strSelValue &= " Showing: " & strHedVal
            strSelValue &= " As on " & Format(Now, "MMM/dd/yyyy hh:mm tt") & " "

            If intReportMode <> 6 Then      ' Not CSV
                PutValue(intReportMode, "<TABLE cellSpacing='0' cellPadding='1' border='0' width='100%'>")
                PutValue(intReportMode, "<TR class='GroupHead' height='22'>")
                PutValue(intReportMode, "<TD valign='bottom' align='left' nowrap>&nbsp;" & strStatsticsDescr & "&nbsp;&nbsp;")
                '---------------------Adding selection combo
                If strStatisticsID = "PO" And intCellData > 0 And intReportMode = 0 Then
                    Response.Write("<SELECT NAME='CellData' onChange='changeVal(this.value)'>")
                    Response.Write("<option value='1' " & IIf(intCellData = 1, "Selected", "") & ">Order Value</option>")
                    Response.Write("<Option value='2' " & IIf(intCellData = 2, "Selected", "") & ">Order Quantities</option>")
                    Response.Write("</SELECT>")
                End If

                '------------------------------------------------
                PutValue(intReportMode, "&nbsp;</TD>")
                PutValue(intReportMode, "<TD valign='bottom' align='right' nowrap>")
                PutValue(intReportMode, "&nbsp;</TD>")

                PutValue(intReportMode, "</TR>")
                PutValue(intReportMode, "<TR>")
                PutValue(intReportMode, "<TD valign='bottom' align='Left'>")
                PutValue(intReportMode, "<span class='questions'>" & strSelValue & "&nbsp;</span></TD>")

                PutValue(intReportMode, "<td align=right nowrap>&nbsp;")
                If intReportMode = 0 Then
                    'Response.Write("<input id='btnFilter' class='InputButtonBorder XXSmall' style='WIDTH: 60px; HEIGHT: 20px' type='button' value='Filter' name='btnFilter' onclick='Criteria()' />")
                    Response.Write("<INPUT id='btnShuffle' class='InputButtonBorder XXSmall' style='WIDTH: 70px; HEIGHT: 20px' type='button' value='Shuffle' name='btnShuffle' onclick='ShuffleMe()'>")

                    Response.Write("<input id='btnPrint' class='InputButtonBorder XXSmall' style='WIDTH: 60px; HEIGHT: 20px; margin-left:4px' type='button' value='Print' name='btnPrint' onclick='PrintMe()' />")
                    Response.Write("<input id='btnDownLoad' class='InputButtonBorder XXSmall' style='WIDTH: 60px; HEIGHT: 20px; margin-left:1px' type='button' value='Excel' name='btnDownLoad' onclick='DownloadEmailMe(6)' />")
                    Response.Write("<input id='btnDownLoadDoc' class='InputButtonBorder XXSmall' style='WIDTH: 60px; HEIGHT: 20px; margin-left:1px' type='button' value='Word' name='btnDownLoadDoc' onclick='DownloadEmailMe(7)' />")
                    Response.Write("<input id='btnEmail' class='InputButtonBorder XXSmall' style='WIDTH: 60px; HEIGHT: 20px; margin-left:1px' type='button' value='Email' name='btnEmail' onclick='DownloadEmailMe(8)' />")

                    Response.Write("<input id='btnClose' class='InputButtonBorder XXSmall' style='WIDTH: 60px; HEIGHT: 20px; margin-left:4px' type='button' value='Exit' name='btnClose' onclick='CloseMe()' />")
                End If
                PutValue(intReportMode, "</td>")
                PutValue(intReportMode, "</TR>")

                PutValue(intReportMode, "</TABLE>")
            End If

            DisplayStatistics(intReportMode)
        End Sub
        Private Sub PutValue(ByVal intReportMode As Integer, ByVal strString As String)
            If intReportMode = 0 Then
                Response.Write(strString)
            Else
                fw.WriteLine(strString)
            End If
        End Sub
        Public Function PutALevel(ByVal intLvlID As Int16) As Double()
            Dim intColLoop, intRowTotal, intCellValue As Integer
            Dim strLevelID, strLevelDs, strKey, strKeyValue, strKeyDescr, strTemp As String
            Dim strClass, strAnchorString1, strAnchorString2, strColumnData As String
            Dim dblSubTotal(), dblChildTotal() As Double
            ReDim dblSubTotal(dtTnA.Rows.Count + 2), dblChildTotal(dtTnA.Rows.Count + 2)

            If intLvlID > intLevelID Then Return dblSubTotal

            strLevelID = Trim(dtData.Rows(intRecordPointer).Item("LevelID" & intLvlID))
            ' strLevelDs = Trim(dtData.Rows(intRecordPointer).Item("LevelDs" & intLvlID))
            strLevelDs = IIf(Trim(dtData.Rows(intRecordPointer).Item("LevelDs" & intLvlID)) = "", "Not Specified", Trim(dtData.Rows(intRecordPointer).Item("LevelDs" & intLvlID)))

            strKeyValue = "" : strKeyDescr = ""
            For intColLoop = 0 To intLvlID
                strKeyValue &= IIf(Trim(strKeyValue) = "", "", "|") & IIf(Trim(dtData.Rows(intRecordPointer).Item("LevelID" & intColLoop)) = "", "NULL", Trim(dtData.Rows(intRecordPointer).Item("LevelID" & intColLoop)))
                'strKeyDescr &= IIf(Trim(strKeyDescr) = "", "", "|") & Trim(dtData.Rows(intRecordPointer).Item("LevelDs" & intColLoop))
                strKeyDescr &= IIf(Trim(strKeyDescr) = "", "", "|") & IIf(Trim(dtData.Rows(intRecordPointer).Item("LevelDs" & intColLoop)) = "", "NULL", Trim(dtData.Rows(intRecordPointer).Item("LevelDs" & intColLoop)))
            Next
            strColumnData = GetStyleListingCriteria(strKeyValue.Split("|"), strKeyDescr.Split("|"), intLvlID)
            strAnchorString1 = "'javascript:DrillDown(" & Chr(34) & strKeyValue & Chr(34) & ", " & Chr(34) & strKeyDescr & Chr(34) & ", " & Chr(34) & strColumnData & Chr(34) & ", " & IIf(intLevelID = intMaxDepth - 1, 1, 0) & ")'"
            strAnchorString2 = "'javascript:DrillDown(" & Chr(34) & strKeyValue & Chr(34) & ", " & Chr(34) & strKeyDescr & Chr(34) & ", " & Chr(34) & strColumnData & Chr(34) & ", 1)'"
            'If Trim(strLevelID) = "" Then Exit Function
            If intLvlID = intLevelID Then
                strClass = "questions white"
            Else
                '  strClass = "bg" & (intLvlID + 1) & " AncHomePage"
                strClass = "bg" & (intLvlID + 1) & " questions"
            End If
            strTemp = ""

            If intReportMode <> 6 Then
                strTemp &= "<tr>" _
                & "<td class='" & strClass & " XXSmall BorderLeft BorderBottom BorderRight' align=right valign=top>&nbsp;</td>" _
                & "<td class='" & strClass & " BorderBottom BorderRight' align=left valign=top>" _
                & Replace(Space(intLvlID * 3), " ", "&nbsp;") _
                & IIf(intReportMode > 0, "", "<A class='" & strClass & "' href=" & Replace(Replace(strAnchorString1, "##ColumnID##", ""), "##ColumnDs##", "") & ">") & strLevelDs & "</a>" _
                & "&nbsp;</td>"
            Else
                strTemp &= strLevelDs & vbTab
            End If

            If intLvlID < intLevelID Then
                If intReportMode <> 6 Then
                    strTemp &= Replace(Space(dtTnA.Rows.Count + 2), " ", "<td class='" & strClass & " BorderBottom BorderRight' align=right valign=top>&nbsp;</TD>")
                End If
            Else
                If intReportMode <> 6 Then
                    strTemp &= "<td class='" & strClass & " BorderBottom BorderRight ' align=right valign=top>"

                    If (Format(dtData.Rows(intRecordPointer).Item("Total"), "##,##0")) <> "0" And intReportMode = 0 Then
                        strTemp &= "<A class='" & strClass & "' href=" & Replace(Replace(strAnchorString2, "##ColumnID##", ""), "##ColumnDs##", "") & ">" & Format(dtData.Rows(intRecordPointer).Item("Total"), "##,##0") & "&nbsp;</TD>"
                    Else
                        strTemp &= "" & dtData.Rows(intRecordPointer).Item("Total") & "&nbsp;</TD>"
                    End If
                Else
                    strTemp &= "" & dtData.Rows(intRecordPointer).Item("Total") & vbTab
                End If

                dblSubTotal(0) += dtData.Rows(intRecordPointer).Item("Total")

                intRowTotal = 0
                For intColLoop = 0 To dtTnA.Rows.Count - 1
                    intCellValue = dtData.Rows(intRecordPointer).Item("s" & dtTnA.Rows(intColLoop).Item("pRowID"))
                    intRowTotal += intCellValue

                    dblSubTotal(intColLoop + 1) += intCellValue
                    If intReportMode <> 6 Then

                        strTemp &= "<td class='" & strClass & " BorderBottom BorderRight' align=right valign=top>"
                        If (Format(intCellValue, "##,##0")) <> "0" And intReportMode = 0 Then
                            strTemp &= "<A class='" & strClass & "' href=" & Replace(Replace(strAnchorString2, "##ColumnID##", dtTnA.Rows(intColLoop).Item("pRowID")), "##ColumnDs##", dtTnA.Rows(intColLoop).Item("ColumnName")) & ">" & Format(intCellValue, "##,##0") & "&nbsp;</TD>"
                        Else
                            strTemp &= " " & Format(intCellValue, "##,##0") & "&nbsp;</TD>"
                        End If
                    Else 'For XLS
                        strTemp &= Format(intCellValue, "##,##0") & vbTab

                    End If
                Next
                If intReportMode <> 6 Then

                    strTemp &= "<td class='" & strClass & " BorderBottom BorderRight ' align=right valign=top>"
                    If (Format(dtData.Rows(intRecordPointer).Item("Total") - intRowTotal, "##,##0")) <> "0" And intReportMode = 0 Then
                        strTemp &= "<A class='" & strClass & "' href=" & Replace(Replace(strAnchorString2, "##ColumnID##", "null"), "##ColumnDs##", "Not Specified") & ">" & Format(dtData.Rows(intRecordPointer).Item("Total") - intRowTotal, "##,##0") & "&nbsp;</TD>"
                    Else
                        strTemp &= "" & Format(dtData.Rows(intRecordPointer).Item("Total") - intRowTotal, "##,##0") & "&nbsp;</TD>"
                    End If
                Else
                    strTemp &= Format(dtData.Rows(intRecordPointer).Item("Total") - intRowTotal, "##,##0") & vbTab

                End If
                dblSubTotal(dtTnA.Rows.Count + 1) += dtData.Rows(intRecordPointer).Item("Total") - intRowTotal
                intRecordPointer += 1
            End If
            If intReportMode <> 6 Then
                strTemp &= "</tr>"
            End If

            PutValue(intReportMode, strTemp)

            If intLvlID < intLevelID Then
                strClass = "bg" & (intLvlID + 1) & " questions"

                ' -- Put Child Trees ----------------------------------------------------
                While intRecordPointer < dtData.Rows.Count ' Main Loop
                    strKey = ""
                    For intColLoop = 0 To intLvlID
                        strKey &= IIf(Trim(strKey) = "", "", "|") & IIf(Trim(dtData.Rows(intRecordPointer).Item("LevelID" & intColLoop)) = "", "NULL", Trim(dtData.Rows(intRecordPointer).Item("LevelID" & intColLoop)))
                    Next

                    If strKey <> strKeyValue Then Exit While
                    dblChildTotal = PutALevel(intLvlID + 1)
                    For intColLoop = 0 To UBound(dblSubTotal) - 1
                        dblSubTotal(intColLoop) += dblChildTotal(intColLoop)
                    Next
                    dblSubTotal(intColLoop) += 1
                End While
                '-----------------------------------------------------------------------

                '-- Put Sub Total ------------------------------------------------------
                If dblSubTotal(dtTnA.Rows.Count + 2) > 1 Then
                    strTemp = ""
                    If intReportMode <> 6 Then
                        strTemp &= "<tr>" _
                        & "<td class='" & strClass & " XXSmall BorderLeft BorderBottom BorderRight' align=right valign=top>&nbsp;</td>" _
                        & "<td class='" & strClass & " BorderBottom BorderRight' align=left valign=top>" _
                        & Replace(Space(intLvlID * 3), " ", "&nbsp;") _
                        & IIf(intReportMode = 0, "<A class='" & strClass & "' href=" & Replace(Replace(strAnchorString1, "##ColumnID##", ""), "##ColumnDs##", "") & ">Sub Total - " & strLevelDs & "</a>", "Sub Total - " & strLevelDs) _
                        & "&nbsp;</td>" _
                        & "<td class='" & strClass & " BorderBottom BorderRight ' align=right valign=top>" _
                        & IIf(Format(dblSubTotal(0), "##,##0") <> "0" And intReportMode = 0, "<A class='" & strClass & "' href=" & Replace(Replace(strAnchorString2, "##ColumnID##", ""), "##ColumnDs##", "") & ">" & Format(dblSubTotal(0), "##,##0") & "&nbsp;</TD>", "" & Format(dblSubTotal(0), "##,##0") & "&nbsp;</TD>")

                    Else
                        strTemp &= "Sub Total - " & strLevelDs & vbTab _
                        & Format(dblSubTotal(0), "##,##0") & vbTab
                    End If

                    intRowTotal = 0
                    For intColLoop = 0 To dtTnA.Rows.Count - 1
                        intCellValue = dblSubTotal(intColLoop + 1)
                        If intReportMode <> 6 Then
                            strTemp &= "<td class='" & strClass & " BorderBottom BorderRight' align=right valign=top>"
                            strTemp &= IIf(Format(intCellValue, "##,##0") <> "0" And intReportMode = 0, "<A class='" & strClass & "' href=" & Replace(Replace(strAnchorString2, "##ColumnID##", dtTnA.Rows(intColLoop).Item("pRowID")), "##ColumnDs##", dtTnA.Rows(intColLoop).Item("ColumnName")) & ">" & Format(intCellValue, "##,##0") & "&nbsp;</TD>", "" & Format(intCellValue, "##,##0") & "&nbsp;</TD>")
                        Else
                            strTemp &= Format(intCellValue, "##,##0") & vbTab
                        End If
                    Next

                    If intReportMode <> 6 Then
                        strTemp &= "<td class='" & strClass & " BorderBottom BorderRight ' align=right valign=top>"
                        strTemp &= IIf(Format(dblSubTotal(dtTnA.Rows.Count + 1), "##,##0") <> "0" And intReportMode = 0, "<A class='" & strClass & "' href=" & Replace(Replace(strAnchorString2, "##ColumnID##", "null"), "##ColumnDs##", "") & ">" & Format(dblSubTotal(dtTnA.Rows.Count + 1), "##,##0") & "&nbsp;</TD>", "" & Format(dblSubTotal(dtTnA.Rows.Count + 1), "##,##0") & "&nbsp;</TD>")
                    Else
                        strTemp &= Format(dblSubTotal(dtTnA.Rows.Count + 1), "##,##0")
                    End If
                    PutValue(intReportMode, strTemp)
                End If
                '-----------------------------------------------------------------------
            End If
            Return dblSubTotal
        End Function
        Public Sub DisplayStatistics(ByVal intReportMode As Integer)
            Dim strQry, strColumnData, strAnchorString, strAnchorString2, strTemp, strValue As String
            Dim intColLoop As Int16
            Dim dblSubTotal(), dblChildTotal() As Double

            ' -- Get Data -------------------------------------------------------
            strQry = GetStyleStatisticsQuery(intLevelID)
            ds = CommonFxn.GetData(strQry)
            dtData = ds.Tables(0)
            ' -------------------------------------------------------------------

            ' -- Put Heading ----------------------------------------------------
            strTemp = ""
            For intColLoop = 0 To dtTnA.Rows.Count - 1
                If intReportMode = 6 Then 'For CSV
                    strTemp &= IIf(intColLoop > 0, vbTab, "") _
                        & Replace(Replace(dtTnA.Rows(intColLoop).Item("ColumnName"), "_", " "), vbTab, " ")
                Else
                    strTemp &= "<td align='center' valign='middle' class='Questions Bold XXSmall " & IIf(intColLoop > 0, "BorderLeftWhite", "BorderLeft") & " BorderTop BorderBottom " & IIf(intColLoop < dtTnA.Columns.Count - 1, "BorderRightWhite", "BorderRight") & "'>" _
                         & Replace(dtTnA.Rows(intColLoop).Item("ColumnName"), "_", " ") & "</td>"
                End If
            Next

            If intReportMode <> 6 Then
                strTemp = "<TABLE cellSpacing='0' cellPadding='1' border='0' width='100%'>" _
                    & "<tr class='silver' align=center valign=middle>" _
                    & "<td align='center' valign='middle' class='Questions Bold XXSmall BorderLeft BorderTop BorderBottom BorderRightWhite' align=center valign=middle>&nbsp;</td>" _
                    & "<td align='center' valign='middle' class='Questions Bold XXSmall BorderLeft BorderTop BorderBottom BorderRightWhite' align=center valign=middle>" & strColumnCaption & "</td>" _
                    & "<td align='center' valign='middle' class='Questions Bold XXSmall BorderLeft BorderTop BorderBottom BorderRightWhite' align=center valign=middle>Total</td>" _
                    & strTemp _
                    & "<td align='center' valign='middle' class='Questions Bold XXSmall BorderLeft BorderTop BorderBottom BorderLeftWhite' align=center valign=middle>Not Specified</td>" _
                    & "</tr>"
            Else
                strTemp = strColumnCaption & vbTab _
                    & "Total" & vbTab _
                    & strTemp & vbTab _
                    & "Not Specified"
            End If

            PutValue(intReportMode, strTemp)
            ' -------------------------------------------------------------------

            ' -- Put Data -------------------------------------------------------
            intRecordPointer = 0
            ReDim dblSubTotal(dtTnA.Rows.Count + 2), dblChildTotal(dtTnA.Rows.Count + 2)
            While intRecordPointer < dtData.Rows.Count ' Main Loop
                dblChildTotal = PutALevel(0)
                For intColLoop = 0 To UBound(dblSubTotal) - 1
                    dblSubTotal(intColLoop) += dblChildTotal(intColLoop)
                Next
                dblSubTotal(intColLoop) += 1
            End While
            ' -------------------------------------------------------------------
            ' -- Put Totals -----------------------------------------------------

            strTemp = ""
            strColumnData = GetStyleListingCriteria(arrMoreCriteria, arrMoreCriteriaDs, 0)
            For intColLoop = 0 To dtTnA.Rows.Count - 1

                If intReportMode = 6 Then       'For CSV
                    strTemp &= Format(dblSubTotal(intColLoop + 1), "##,##0") & vbTab
                Else
                    strTemp &= "<td class='silver BorderRightWhite BorderBottom' align=right valign=top>"
                    strAnchorString = "'javascript:DrillDown(" & Chr(34) & strMoreCriteria & Chr(34) & ", " & Chr(34) & strMoreCriteriaDs & Chr(34) & ", " & Chr(34) & Replace(Replace(strColumnData, "##ColumnID##", dtTnA.Rows(intColLoop).Item("pRowID")), "##ColumnDs##", dtTnA.Rows(intColLoop).Item("ColumnName")) & Chr(34) & ", 1)'"
                    If Format(dblSubTotal(intColLoop + 1), "##,##0") <> "0" And intReportMode = 0 Then
                        strTemp &= "<A class='Questions' href=" & strAnchorString & ">" & Format(dblSubTotal(intColLoop + 1), "##,##0") & "&nbsp;</TD>"
                    Else
                        strTemp &= Format(dblSubTotal(intColLoop + 1), "##,##0") & "&nbsp;</TD>"
                    End If
                End If
            Next

            strAnchorString = "<A class='Questions' href= 'javascript:DrillDown(" & Chr(34) & strMoreCriteria & Chr(34) & ", " & Chr(34) & strMoreCriteriaDs & Chr(34) & ", " & Chr(34) & Replace(Replace(strColumnData, "##ColumnID##", ""), "##ColumnDs##", "") & Chr(34) & ", " & IIf(intLevelID = intMaxDepth - 1, 1, 0) & ")'>"
            strAnchorString2 = "<A class='Questions' href='javascript:DrillDown(" & Chr(34) & strMoreCriteria & Chr(34) & ", " & Chr(34) & strMoreCriteriaDs & Chr(34) & ", " & Chr(34) & Replace(Replace(strColumnData, "##ColumnID##", ""), "##ColumnDs##", "") & Chr(34) & ", 1)'>"

            If intReportMode <> 6 Then
                strTemp = "<tr>" _
                    & "<td class='silver BorderRightWhite BorderBottom' align=right valign=top>&nbsp;</td>" _
                    & "<td class='silver BorderRightWhite BorderBottom' align=left valign=top>" _
                    & IIf(intReportMode > 0, "", strAnchorString) & "Grand Total</a>&nbsp;</td> " _
                    & "<td class='silver BorderRightWhite BorderBottom' align=right valign=top>" _
                    & IIf(intReportMode > 0, "", strAnchorString2) & Format(dblSubTotal(0), "##,##0") & "&nbsp;</TD>" _
                    & strTemp

                strAnchorString = "<A class='Questions' href='javascript:DrillDown(" & Chr(34) & strMoreCriteria & Chr(34) & ", " & Chr(34) & strMoreCriteriaDs & Chr(34) & ", " & Chr(34) & Replace(Replace(strColumnData, "##ColumnID##", "null"), "##ColumnDs##", "Not Specified") & Chr(34) & ", 1)')>"
                strTemp &= "<td class='silver BorderRight BorderBottom' align=right valign=top>"
                If (Format(dblSubTotal(dtTnA.Rows.Count + 1), "##,##0")) <> "0" And intReportMode = 0 Then
                    strTemp &= strAnchorString & Format(dblSubTotal(dtTnA.Rows.Count + 1), "##,##0") & "</a>&nbsp;</TD>"
                Else
                    strTemp &= Format(dblSubTotal(dtTnA.Rows.Count + 1), "##,##0") & "&nbsp;</TD>"
                End If

                strTemp &= "</tr>" _
                    & "</TABLE>"

            Else
                strTemp = "Grand Total" & vbTab _
                    & Format(dblSubTotal(0), "##,##0") & vbTab _
                    & strTemp _
                    & Format(dblSubTotal(dtTnA.Rows.Count + 1), "##,##0")
            End If

            PutValue(intReportMode, strTemp)

        End Sub
#End Region

#Region " Style & PO Statistics & Associate Statistics "
        Public Function GetStyleListingCriteria(ByVal arrRowData() As String, ByVal arrRowDescr() As String, ByVal int0LvlID As Int16) As String
            Dim intLoop, intPosition As Int16
            Dim strSelectionCriteria, strSelectionDescr As String

            strSelectionCriteria = "" : strSelectionDescr = ""
            If arrCriteriaPosition.Length > arrRowData.Length Then ReDim Preserve arrRowData(arrCriteriaPosition.Length - 1)
            If arrCriteriaPosition.Length > arrMoreCriteria.Length Then ReDim Preserve arrMoreCriteria(arrCriteriaPosition.Length - 1)
            If arrCriteriaPosition.Length > arrMoreCriteriaDs.Length Then ReDim Preserve arrMoreCriteriaDs(arrCriteriaPosition.Length - 1)
            For intPosition = 0 To 199
                intLoop = Array.IndexOf(arrCriteriaPosition, Format(intPosition, "0"))
                If intLoop = 0 Then
                    strSelectionCriteria &= "##ColumnID##"
                    If intPosition > 80 Then strSelectionDescr &= "##ColumnDs##"
                ElseIf intLoop > 0 Then
                    intLoop -= 1
                    If Trim(arrRowData(intLoop)) <> "" Then
                        strSelectionCriteria &= arrRowData(intLoop)
                        If intPosition > 80 Then strSelectionDescr &= arrRowDescr(intLoop)
                    Else
                        strSelectionCriteria &= arrMoreCriteria(intLoop)
                        If intPosition > 80 Then strSelectionDescr &= arrMoreCriteriaDs(intLoop)
                    End If
                End If
                strSelectionCriteria &= "|"
                If intPosition > 80 Then strSelectionDescr &= "|"
            Next
            Return strSelectionCriteria & Chr(34) & ", " & Chr(34) & strSelectionDescr
        End Function
        Public Function GetStyleStatisticsQuery(ByVal intLevelID As Int16, Optional ByVal blnColumnHeading As Boolean = False) As String
            Dim intLoop As Integer
            Dim strQry, strView, strValue As String
            Dim strStatusFields, strSelectString, strJoinString, strGroupByID, strOrderByID, strMasterInTranxID, strWhereCondition As String

            strView = " Select tbl.StatID, tbl.MainID, tbl.LevelDescr, ISNULL(us.SeqNo,9999) As SeqNo, " & _
                " tbl.SelectDescr, tbl.SelectID, tbl.JoinTable, tbl.JoinON, " & _
                " tbl.MasterRowID, tbl.WhereCondition, tbl.OrderBy, tbl.CriteraPosition, " & _
                " IsColumn = (Case ISNULL(us.pUserID,'') When '' Then tbl.IsColumn Else (Case us.SeqNo When 0 Then 1 Else 0 End) End) " & _
                " From sysStatDrill tbl " & _
                " Left Join userStatDrill us on us.StatID = tbl.StatID and us.MainID = tbl.MainID and us.pUserID = '" & CommonFxn.User.ID & "' " & _
                " Where tbl.StatID = '" & strStatisticsID & "' "

            ' --- Load SYS Drill Configuration ------------------------------------
            strQry = "Select sys.StatID, sys.MainID, sys.LevelDescr, " & _
                " sys.SelectDescr, sys.SelectID, sys.JoinTable, sys.JoinON, " & _
                " sys.WhereCondition, sys.OrderBy, sys.CriteraPosition " & _
                " From (" & strView & ") sys " & _
                " Where sys.StatID = '" & strStatisticsID & "' And sys.IsColumn = 0 " & _
                " Order By sys.IsColumn Desc, sys.SeqNo Asc, sys.MainID Asc "

            strQry &= "      " & Chr(253) & "        " & _
                " Select sys.StatID, sys.MainID, sys.LevelDescr, " & _
                " sys.SelectDescr, sys.SelectID, sys.JoinTable, sys.JoinON, " & _
                " sys.MasterRowID, sys.WhereCondition, sys.OrderBy, sys.CriteraPosition " & _
                " From (" & strView & ") sys " & _
                " Where sys.StatID = '" & strStatisticsID & "' " & _
                "       And sys.IsColumn = 1 " & _
                " Order By sys.SeqNo Asc, sys.MainID "
            ' ---------------------------------------------------------------------
            ds = CommonFxn.GetData(strQry)
            dtStatTree = ds.Tables(0)

            ReDim arrCriteriaPosition(19)
            If ds.Tables(1).Rows.Count > 0 Then
                strWhereCondition = ds.Tables(1).Rows(0).Item("WhereCondition")
                strMasterInTranxID = ds.Tables(1).Rows(0).Item("SelectID")
                strWhereCondition = Replace(strWhereCondition, "##CommunityID##", "'" & strCommunityID & "'")
                strQry = " Select DISTINCT " & ds.Tables(1).Rows(0).Item("MasterRowID") & " as pRowID, " & _
                    " " & ds.Tables(1).Rows(0).Item("SelectDescr") & " As ColumnName " & _
                    " From " & ds.Tables(1).Rows(0).Item("JoinTable") & " " & _
                    " Where 1=1 And " & strWhereCondition & " "
                If Trim(ds.Tables(1).Rows(0).Item("OrderBy")) <> "" Then
                    strQry &= " Order by " & ds.Tables(1).Rows(0).Item("OrderBy") & " "
                Else
                    strQry &= " Order by ColumnName "
                End If
                arrCriteriaPosition(0) = ds.Tables(1).Rows(0).Item("CriteraPosition")

            Else
                strQry = " Select Space(10) as pRowID, '' As ColumnName Where 1=2 "
                strMasterInTranxID = ""
            End If
            ds = CommonFxn.GetData(strQry)
            dtTnA = ds.Tables(0)

            ' -- Build Query Components --------------------------------------------
            strWhereCondition = "" : strSelectString = "" : strGroupByID = "" : strOrderByID = "" : strJoinString = ""
            For intLoop = 0 To 14
                If intLoop < dtStatTree.Rows.Count And intLoop <= intLevelID Then
                    If blnColumnHeading Then
                        strSelectString &= " " & dtStatTree.Rows(intLoop).Item("SelectDescr") & " As '" & Trim(dtStatTree.Rows(intLoop).Item("LevelDescr")) & "', "
                    Else
                        strSelectString &= " " & dtStatTree.Rows(intLoop).Item("SelectDescr") & " As LevelDs" & intLoop & ", " & _
                            " " & dtStatTree.Rows(intLoop).Item("SelectID") & " As LevelID" & intLoop & ", "
                    End If

                    strGroupByID &= " " & dtStatTree.Rows(intLoop).Item("SelectDescr") & ", " & _
                        " " & dtStatTree.Rows(intLoop).Item("SelectID") & ", "
                    If blnColumnHeading Then
                        strOrderByID &= " '" & Trim(dtStatTree.Rows(intLoop).Item("LevelDescr")) & "', "
                    Else
                        strOrderByID &= " LevelDs" & intLoop & ", "
                    End If

                    If Trim(arrMoreCriteria(intLoop)) <> "" Then
                        strWhereCondition &= " And " & dtStatTree.Rows(intLoop).Item("SelectID") & " = '" & Replace(Trim(arrMoreCriteria(intLoop)), "NULL", "") & "' "
                    End If
                    If Trim(dtStatTree.Rows(intLoop).Item("JoinON")) <> "" Then
                        strJoinString &= " Left Join " & dtStatTree.Rows(intLoop).Item("JoinTable") & " " & _
                              " on " & dtStatTree.Rows(intLoop).Item("JoinON") & " "
                    End If

                    strColumnCaption &= IIf(Trim(strColumnCaption) = "", "", ", ") & Trim(dtStatTree.Rows(intLoop).Item("LevelDescr"))

                    arrCriteriaPosition(intLoop + 1) = dtStatTree.Rows(intLoop).Item("CriteraPosition")
                ElseIf Not blnColumnHeading Then
                    strSelectString &= " '' As LevelDs" & intLoop & ", " & _
                        " '' As LevelID" & intLoop & ", "
                End If
            Next
            ' ----------------------------------------------------------------------

            ' -- Build Status Count Columns ----------------------------------------
            strStatusFields = "" '(PODtl.Price,0)*ISNULL(PODtl.Qty,0)
            For intLoop = 0 To dtTnA.Rows.Count - 1
                If strStatisticsID = "PO" Then
                    strStatusFields &= "SUM((Case " & strMasterInTranxID & " When '" & dtTnA.Rows(intLoop).Item("pRowID") & "' " & _
                    " Then " & IIf(intCellData = 1, "(ISNULL(PODtl.Price,0)*ISNULL(PODtl.Qty,0))", IIf(intCellData = 2, "(ISNULL(PODtl.Qty,0))", "(ISNULL(PODtl.Price,0)*ISNULL(PODtl.Qty,0))")) & " Else 0 End))"
                Else
                    strStatusFields &= "SUM((Case " & strMasterInTranxID & " When '" & dtTnA.Rows(intLoop).Item("pRowID") & "' Then 1 Else 0 End))"
                End If
                If blnColumnHeading Then
                    strStatusFields &= " As '" & dtTnA.Rows(intLoop).Item("ColumnName") & "', "
                Else
                    strStatusFields &= " As s" & dtTnA.Rows(intLoop).Item("pRowID") & ", "
                End If
            Next
            ' ----------------------------------------------------------------------
            strQry = ""
            Select Case strStatisticsID
                Case "PO"
                    strQry = "Select " & strSelectString & strStatusFields & " " & _
                        " Sum(" & IIf(intCellData = 1, "(ISNULL(PODtl.Price,0)*ISNULL(PODtl.Qty,0))", IIf(intCellData = 2, "ISNULL(PODtl.Qty,0)", "(ISNULL(PODtl.Price, 0) * ISNULL(PODtl.Qty, 0))")) & ") as Total " & _
                        " From POHdr " & _
                        " Inner Join POItemHdr PODtl on PODtl.POID = POHdr.pRowID " & _
                        " Left Join ItemMst itm on itm.pRowID = PODtl.ItemID " & _
                        " Left Join AssoAddress CustAddress on CustAddress.AssoID = POHdr.CustomerID AND " & _
                        " CustAddress.AddrType = '01' " & _
                        " Left Join AssoAddress VendorAddress on VendorAddress.AssoID = POHdr.CustomerID AND " & _
                        " VendorAddress.AddrType = '01' " & _
                        "  " & strJoinString & " " & _
                        " Where POHdr.Status <> '50' And PODtl.Status <> 50 And Convert(int, POHdr.POType) < 50 "

                    strQry &= " And " & POFxn.GetUserInPOTeamCount() & " > 0 "

                Case "SC"
                    strQry = "Select " & strSelectString & strStatusFields & " Count(*) as Total " & _
                        " From StyleMaster sm " & _
                        " Inner Join StyleColor sCol on sCol.StyleHdrID = sm.pRowID " & _
                        "  " & strJoinString & " " & _
                        " Where sm.CommunityID = '" & strCommunityID & "' "

                Case "CS", "VN", "LA", "YP", "AB", "CO"
                    strValue = IIf(strStatisticsID = "CO", "91", IIf(strStatisticsID = "AB", "82", IIf(strStatisticsID = "YP", "81", IIf(strStatisticsID = "LA", "21", IIf(strStatisticsID = "VN", "02", "01")))))
                    strQry = "Select " & strSelectString & strStatusFields & " Count(*) as Total " & _
                        " From AssoHeader AssH " & _
                        " Left Outer Join AssoAddress Address on Address.AssoId = AssH.pRowID  and address.addrtype='01' " & _
                        "  " & strJoinString & " Where  AssH.AssociateTypeID='" & strValue & "' "
                    If CommonFxn.User.ContactType > 0 Then
                        strQry &= " And AssH.AssociateTypeID = '" & IIf(CommonFxn.User.ContactType = 2, "02", "01") & "' " & _
                            " And AssH.pRowID = '" & CommonFxn.User.ContactID & "' "
                    End If
            End Select

            If strGroupByID.LastIndexOf(",") <> -1 Then
                strGroupByID = strGroupByID.Substring(0, strGroupByID.LastIndexOf(","))
            End If
            If strOrderByID.LastIndexOf(",") <> -1 Then
                strOrderByID = strOrderByID.Substring(0, strOrderByID.LastIndexOf(","))
            End If
            'check for blank String strGroupByID, strOrderByID ''NT
            strQry &= "           " & strWhereCondition & "           " & _
               "" & IIf(Trim(strGroupByID) = "", "", " Group By " & strGroupByID & "") & "" & _
               "" & IIf(Trim(strOrderByID) = "", "", " Order By " & strOrderByID & "") & ""

            GetStyleStatisticsQuery = strQry
        End Function
        Public Function OldGetStyleStatisticsQuery(ByVal intLevelID As Int16) As String
            Dim intLoop As Integer
            Dim strQry As String
            Dim strStatusFields, strSelectString, strJoinString, strGroupByID, strOrderByID, strMasterInTranxID, strWhereCondition As String

            ' --- Load SYS Drill Configuration ------------------------------------
            strQry = "Select sys.StatID, sys.MainID, sys.LevelDescr, " & _
                " sys.SelectDescr, sys.SelectID, sys.JoinTable, sys.JoinON, " & _
                " sys.WhereCondition, sys.OrderBy, sys.CriteraPosition " & _
                " From sysStatDrill sys " & _
                " Where sys.StatID = '" & strStatisticsID & "' And IsColumn = 0 " & _
                "      /* And Convert(int,sys.MainID) <= " & (intLevelID + 1) & "*/ " & _
                " Order By sys.MainID "

            strQry &= "      " & Chr(253) & "        " & _
                " Select sys.StatID, sys.MainID, sys.LevelDescr, " & _
                " sys.SelectDescr, sys.SelectID, sys.JoinTable, sys.JoinON, " & _
                " sys.MasterRowID, sys.WhereCondition, sys.OrderBy, sys.CriteraPosition " & _
                " From sysStatDrill sys " & _
                " Where sys.StatID = '" & strStatisticsID & "' " & _
                "       And IsColumn = 1 " & _
                " Order By sys.MainID "
            ' ---------------------------------------------------------------------
            ds = CommonFxn.GetData(strQry)
            dtStatTree = ds.Tables(0)

            ReDim arrCriteriaPosition(19)
            If ds.Tables(1).Rows.Count > 0 Then
                strWhereCondition = ds.Tables(1).Rows(0).Item("WhereCondition")
                strMasterInTranxID = ds.Tables(1).Rows(0).Item("SelectID")
                strWhereCondition = Replace(strWhereCondition, "##CommunityID##", "'" & strCommunityID & "'")
                strQry = " Select " & ds.Tables(1).Rows(0).Item("MasterRowID") & " as pRowID, " & _
                    " " & ds.Tables(1).Rows(0).Item("SelectDescr") & " As ColumnName " & _
                    " From " & ds.Tables(1).Rows(0).Item("JoinTable") & " " & _
                    " Where 1=1 And " & strWhereCondition & " "
                If Trim(ds.Tables(1).Rows(0).Item("OrderBy")) <> "" Then
                    strQry &= " Order by " & ds.Tables(1).Rows(0).Item("OrderBy") & " "
                Else
                    strQry &= " Order by ColumnName "
                End If
                arrCriteriaPosition(0) = ds.Tables(1).Rows(0).Item("CriteraPosition")
            Else
                strQry = " Select Space(10) as pRowID, '' As ColumnName Where 1=2 "
                strMasterInTranxID = ""
            End If
            ds = CommonFxn.GetData(strQry)
            dtTnA = ds.Tables(0)

            ' -- Build Query Components --------------------------------------------
            strWhereCondition = "" : strSelectString = "" : strGroupByID = "" : strOrderByID = "" : strJoinString = ""
            For intLoop = 0 To 14
                If intLoop < dtStatTree.Rows.Count And intLoop <= intLevelID Then
                    strSelectString &= " " & dtStatTree.Rows(intLoop).Item("SelectDescr") & " As LevelDs" & intLoop & ", " & _
                        " " & dtStatTree.Rows(intLoop).Item("SelectID") & " As LevelID" & intLoop & ", "
                    strGroupByID &= " " & dtStatTree.Rows(intLoop).Item("SelectDescr") & ", " & _
                        " " & dtStatTree.Rows(intLoop).Item("SelectID") & ", "
                    strOrderByID &= " LevelDs" & intLoop & ", "

                    If Trim(arrMoreCriteria(intLoop)) <> "" Then
                        strWhereCondition &= " And " & dtStatTree.Rows(intLoop).Item("SelectID") & " = '" & Replace(Trim(arrMoreCriteria(intLoop)), "NULL", "") & "' "
                    End If
                    If Trim(dtStatTree.Rows(intLoop).Item("JoinON")) <> "" Then
                        strJoinString &= " Left Join " & dtStatTree.Rows(intLoop).Item("JoinTable") & " " & _
                            " on " & dtStatTree.Rows(intLoop).Item("JoinON") & " "
                    End If

                    strColumnCaption &= IIf(Trim(strColumnCaption) = "", "", ", ") & Trim(dtStatTree.Rows(intLoop).Item("LevelDescr"))

                    arrCriteriaPosition(intLoop + 1) = dtStatTree.Rows(intLoop).Item("CriteraPosition")
                Else
                    strSelectString &= " '' As LevelDs" & intLoop & ", " & _
                        " '' As LevelID" & intLoop & ", "
                End If
            Next
            ' ----------------------------------------------------------------------

            ' -- Build Status Count Columns ----------------------------------------
            strStatusFields = "Count(*) as Total, "
            For intLoop = 0 To dtTnA.Rows.Count - 1
                strStatusFields &= "SUM((Case " & strMasterInTranxID & " When '" & dtTnA.Rows(intLoop).Item("pRowID") & "' " & _
                    " Then 1 Else 0 End)) As s" & dtTnA.Rows(intLoop).Item("pRowID") & ", "
            Next
            ' ----------------------------------------------------------------------

            strQry = "Select " & strSelectString & strStatusFields & " sm.CommunityID " & _
                " From StyleMaster sm " & _
                " Inner Join StyleColor sCol on sCol.StyleHdrID = sm.pRowID " & _
                "  " & strJoinString & " " & _
                " Where sm.CommunityID = '" & strCommunityID & "' " & _
                "           " & strWhereCondition & "           " & _
                " Group By " & strGroupByID & " sm.CommunityID " & _
                " Order By " & strOrderByID & " sm.CommunityID "

            OldGetStyleStatisticsQuery = strQry
        End Function
#End Region
#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('STATISTICS', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region
    End Class

End Namespace
